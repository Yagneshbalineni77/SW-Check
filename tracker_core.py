"""Cutlist import, sticker (QR) parsing and part scans. Standard library only."""
import html
import posixpath
import re
import sqlite3
import zipfile
from datetime import datetime

# Scan points, in the order work moves through the shop.
STATIONS = ["Beam saw", "QC", "Sub assembly", "Packing"]

# Cutlist material types that do not get a wood shop sticker.
NOT_WOOD = re.compile(r"^(hardware|foam|glass)", re.I)

SCHEMA = """
CREATE TABLE IF NOT EXISTS parts(
  sku_key TEXT, part TEXT, sku TEXT, name TEXT, length TEXT, width TEXT, thick TEXT,
  qty INTEGER, kind TEXT, route TEXT, tracked INTEGER, PRIMARY KEY(sku_key, part));
CREATE TABLE IF NOT EXISTS scans(
  id INTEGER PRIMARY KEY, ts TEXT, station INTEGER, operator TEXT, sku_key TEXT, sku TEXT,
  part TEXT, job TEXT, finish TEXT, name TEXT, piece INTEGER, pieces INTEGER, size TEXT,
  route TEXT, raw TEXT, warnings TEXT, voided INTEGER DEFAULT 0);
"""
# kind: part (a sticker), board (a beam saw board label), job (a JO at packing).
# sticker: the printed sticker (stickers table) the scan was matched to, when the batch's sticker sheet is loaded.
NEW_SCAN_COLUMNS = {"kind": "TEXT DEFAULT 'part'", "batch": "TEXT", "grp": "TEXT", "board": "TEXT", "sticker": "INTEGER"}
# The same sticker text can be printed twice by mistake: those are two pieces, so the printed sticker is part of the key.
INDEXES = """
DROP INDEX IF EXISTS one_scan;
CREATE UNIQUE INDEX IF NOT EXISTS one_part_scan
  ON scans(sku_key, job, part, piece, station, ifnull(sticker, 0)) WHERE voided = 0 AND kind = 'part';
CREATE INDEX IF NOT EXISTS scans_by_sticker ON scans(sticker);
CREATE UNIQUE INDEX IF NOT EXISTS one_board_scan
  ON scans(batch, board, station) WHERE voided = 0 AND kind = 'board';
CREATE UNIQUE INDEX IF NOT EXISTS one_job_scan
  ON scans(batch, job, station) WHERE voided = 0 AND kind = 'job';
CREATE INDEX IF NOT EXISTS scans_by_group ON scans(batch, grp);
"""


def connect(path):
    db = sqlite3.connect(path, timeout=10)
    db.row_factory = sqlite3.Row
    db.executescript(SCHEMA)
    have = {r["name"] for r in db.execute("PRAGMA table_info(scans)")}
    for col, decl in NEW_SCAN_COLUMNS.items():  # databases made by the first version
        if col not in have:
            db.execute(f"ALTER TABLE scans ADD COLUMN {col} {decl}")
    db.executescript(INDEXES)
    return db


def now():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def sku_key(text):
    """Match SKU names despite case, spaces, punctuation and tripled letters (Mirrror/Mirror).

    Double letters must stay: "Queen NS" and "Queen S" are different products.
    """
    return re.sub(r"([a-z])\1{2,}", r"\1\1", re.sub(r"[^a-z0-9]", "", text.lower()))


def related(a, b):
    """True when one product key is the other plus extra words, e.g. "...Bed_R1" and "...Bed_R1-Sheesham Wood".

    "...R1" and "...R11" are not related: they are different revisions.
    """
    short, long_ = sorted((a, b), key=len)
    return (long_.startswith(short) and len(long_) > len(short)
            and not (short[-1:].isdigit() and long_[len(short)].isdigit()))


def resolve_product(db, sku, parts):
    """The cutlist product a name on a list or sticker means.

    Lists and stickers sometimes add or drop words ("-Sheesham Wood", "Sheesham Veneer"). Of the
    cutlist products whose name is this name plus or minus extra words, pick the one that has the
    most of these part codes. Returns (key, found).
    """
    key = sku_key(sku)
    best, best_score = key, -1
    for (cand,) in db.execute("SELECT DISTINCT sku_key FROM parts"):
        if cand != key and not related(cand, key):
            continue
        have = {r[0] for r in db.execute("SELECT part FROM parts WHERE sku_key=?", (cand,))}
        score = (len(have & parts), cand == key)
        if best_score == -1 or score > best_score:
            best, best_score = cand, score
    return best, best_score != -1 and best_score[0] > 0


# ---------------------------------------------------------------- JO numbers

JO_TEXT = r"\d+\s*-\s*\d+(?:\s*(?:&|,|and|to)\s*\d+)*"


def parse_jo(text):
    """'496-10' -> ('496', [10]); '496-10 & 11' -> ('496', [10, 11]); '496-30 To 32' -> ('496', [30, 31, 32])."""
    m = re.fullmatch(r"\s*(\d+)\s*-\s*(\d+(?:\s*(?:&|,|and|to)\s*\d+)*)\s*", text or "", re.I)
    if not m:
        return None
    jos, last, span = set(), None, False
    for tok in re.findall(r"\d+|to", m.group(2), re.I):
        if tok.lower() == "to":
            span = True
            continue
        n = int(tok)
        if span and last is not None:
            if not 0 < n - last <= 200:
                return None
            jos.update(range(last, n + 1))
        jos.add(n)
        last, span = n, False
    return str(int(m.group(1))), sorted(jos)


def job_key(batch, jos):
    return f"{batch}-{','.join(str(j) for j in jos)}"


# ---------------------------------------------------------------- QR text

QR = re.compile(
    r"^(?P<sku>.+?)\s+(?P<part>\S*-\S+?)\s*:\s*\|?\s*"
    r"\((?P<piece>\d+)/(?P<pieces>\d+)\)\s*(?P<job>" + JO_TEXT + r")\s+(?P<rest>.+?)\s*(?:\||\s)\s*"
    r"(?P<size>[\d.]+\s*\*\s*[\d.]+\s*\*\s*[\d.]+)\s*(?:\|?\s*(?P<route>.*))?$", re.S | re.I)


def parse_qr(raw):
    m = QR.match(" ".join(raw.split()))
    if not m:
        return None
    d = m.groupdict()
    d["piece"], d["pieces"] = int(d["piece"]), int(d["pieces"])
    if not 1 <= d["piece"] <= d["pieces"]:
        return None
    first, _, others = d.pop("rest").partition(" ")
    # The finish code (HB, CB...) is printed before the part name.
    d["finish"], d["name"] = (first, others) if re.fullmatch(r"[A-Z]{2}", first) and others else ("", f"{first} {others}".strip())
    d["part"] = d["part"].upper()
    d["size"] = re.sub(r"\s", "", d["size"])
    d["route"] = (d["route"] or "").strip(" |")
    d["sku_key"] = sku_key(d["sku"])
    jo = parse_jo(d["job"])
    if not jo:
        return None
    batch, jos = jo
    d["batch"], d["jos"], d["job_key"] = batch, jos, job_key(batch, jos)
    return d


# ---------------------------------------------------------------- reading xlsx files

def _sheets(z):
    rels = {}
    for r in re.findall(r"<Relationship [^>]*>", z.read("xl/_rels/workbook.xml.rels").decode("utf-8")):
        rels[re.search(r'Id="([^"]+)"', r).group(1)] = re.search(r'Target="([^"]+)"', r).group(1)
    out = {}
    for t in re.findall(r"<sheet [^>]*>", z.read("xl/workbook.xml").decode("utf-8")):
        name = html.unescape(re.search(r'name="([^"]*)"', t).group(1)).strip()
        target = rels[re.search(r'r:id="([^"]+)"', t).group(1)]
        out[name] = target.lstrip("/") if target.startswith("/") else posixpath.join("xl", target)
    return out


def sheet_names(path):
    """path may be a file name or an open binary file."""
    with zipfile.ZipFile(path) as z:
        return list(_sheets(z))


def _tidy(text, keep_lines):
    if keep_lines:
        return "\n".join(" ".join(line.split()) for line in text.splitlines() if line.strip())
    return " ".join(text.split())


def read_rows(path, sheet, keep_lines=False):
    """Yield (row number, {column letter: text}). Much faster than openpyxl on the big cutlist."""
    with zipfile.ZipFile(path) as z:
        members = _sheets(z)
        if sheet not in members:
            raise ValueError(f'The workbook has no tab called "{sheet}".')
        strings = []
        if "xl/sharedStrings.xml" in z.namelist():
            strings = [html.unescape("".join(re.findall(r"<t[^>]*>(.*?)</t>", m.group(1) or "", re.S)))
                       for m in re.finditer(r"<si>(.*?)</si>|<si/>", z.read("xl/sharedStrings.xml").decode("utf-8"), re.S)]
        body = z.read(members[sheet]).decode("utf-8")
    cell = re.compile(r'<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
    for row in re.finditer(r'<row [^>]*?r="(\d+)"[^>]*>(.*?)</row>', body, re.S):
        out = {}
        for c in cell.finditer(row.group(2)):
            inner = c.group(3) or ""
            if 't="inlineStr"' in c.group(2):
                text = html.unescape("".join(re.findall(r"<t[^>]*>(.*?)</t>", inner, re.S)))
            else:
                v = re.search(r"<v>(.*?)</v>", inner, re.S)
                if not v:
                    continue
                text = strings[int(v.group(1))] if 't="s"' in c.group(2) else html.unescape(v.group(1))
            if text.strip():
                out[c.group(1)] = _tidy(text, keep_lines)
        yield int(row.group(1)), out


def read_sheet(path, sheet):
    for _, row in read_rows(path, sheet):
        yield row


# ---------------------------------------------------------------- cutlist import

HEADERS = {
    "sku": "sku name", "name": "component name", "full": "component name with parent",
    "length": "input length(mm)", "width": "input width(mm)", "thick": "input thickness(mm)",
    "qty": "qty per sku", "m1": "machine sequence m1", "m2": "machine sequence m2",
    "m3": "machine sequence m3", "shop": "wood shop",
}


def clean_number(text):
    text = str(text).strip()
    return re.sub(r"\.0+$", "", text) if re.fullmatch(r"-?\d+(\.\d+)?", text) else text


def import_cutlist(db, xlsx, sheet="Ideal format"):
    rows = read_sheet(xlsx, sheet)
    header = {}
    for col, text in next(rows).items():
        header.setdefault(text.lower().strip(), col)  # first one wins: some headers repeat
    cols = {}
    for field, title in HEADERS.items():
        if title not in header:
            raise ValueError(f'Column "{title}" was not found in the "{sheet}" tab.')
        cols[field] = header[title]
    kind_col = next((c for t, c in header.items() if t.startswith("board/wood to component")), None)
    if not kind_col:
        raise ValueError('Column "Board/Wood to Component/..." was not found.')

    parts, stats = {}, {"parts": 0, "bad_rows": 0, "repeated": 0}
    for r in rows:
        d = {f: r.get(c, "") for f, c in cols.items()}
        if not d["full"] or not d["length"]:
            continue
        qty = re.fullmatch(r"(\d+)(\.0+)?", d["qty"])
        if d["full"].startswith("#") or not d["sku"] or not qty or int(qty.group(1)) == 0:
            stats["bad_rows"] += 1
            continue
        kind = r.get(kind_col, "")
        part = d["full"].split()[-1].upper()
        key = (sku_key(d["sku"]), part)
        if key in parts:
            stats["repeated"] += 1
            continue
        route = " ".join(x for x in (d["m1"], d["m2"], d["m3"]) if x and not x.startswith("#"))
        tracked = int(d["shop"] == "WS" and bool(kind) and not NOT_WOOD.match(kind))
        parts[key] = (*key, d["sku"], d["name"], *(clean_number(d[x]) for x in ("length", "width", "thick")),
                      int(qty.group(1)), kind, route, tracked)
    if not parts:
        raise ValueError("No parts were found, so the existing cutlist was left as it is.")
    with db:  # replaces the cutlist only; scans are never touched
        db.execute("DELETE FROM parts")
        db.executemany("INSERT INTO parts VALUES(?,?,?,?,?,?,?,?,?,?,?)", parts.values())
    stats["parts"] = len(parts)
    stats["products"] = len({k[0] for k in parts})
    stats["products_nothing_tracked"] = stats["products"] - len({p[0] for p in parts.values() if p[10]})
    return stats


# ---------------------------------------------------------------- part scans

def same_size(a, b):
    try:
        return [float(x) for x in a.split("*")] == [float(x) for x in b.split("*")]
    except ValueError:
        return False


def unit_pieces(db, skey, job):
    """Every piece this unit needs, with the furthest station each has reached (-1 = never scanned)."""
    pieces = {}
    for p in db.execute("SELECT * FROM parts WHERE sku_key=? AND tracked=1", (skey,)):
        for i in range(1, p["qty"] + 1):
            pieces[p["part"], i] = dict(part=p["part"], name=p["name"], piece=i, pieces=p["qty"], at=-1, ts="",
                                        size=f'{p["length"]}*{p["width"]}*{p["thick"]}', route=p["route"])
    for s in db.execute("SELECT * FROM scans WHERE kind='part' AND sku_key=? AND job=? AND voided=0 ORDER BY id", (skey, job)):
        # A scanned piece always counts, even if the cutlist does not list it.
        p = pieces.setdefault((s["part"], s["piece"]), dict(part=s["part"], piece=s["piece"], at=-1, ts=""))
        p.update(name=s["name"], pieces=s["pieces"], size=s["size"], route=s["route"])
        if s["station"] >= p["at"]:
            p.update(at=s["station"], ts=s["ts"])
    return sorted(pieces.values(), key=lambda p: (part_order(p["part"]), p["piece"]))


def part_order(part):
    return [(0, int(x), "") if x.isdigit() else (1, 0, x) for x in re.findall(r"\d+|\D+", part)]


def summary(pieces):
    return {"total": len(pieces), "reached": [sum(p["at"] >= n for p in pieces) for n in range(len(STATIONS))]}


def record_scan(db, raw, station, operator="", check_earlier=True, sticker=None):
    """Save one sticker scan. check_earlier=False lets the batch layer do its own earlier-station check.

    sticker: id of the printed sticker this scan is, when the batch's sticker sheet is loaded.
    """
    if not 0 <= station < len(STATIONS):
        raise ValueError("Unknown station.")
    q = parse_qr(raw)
    if not q:
        return {"level": "error", "title": "NOT SAVED: sticker not recognised",
                "messages": ["Scan it again. If it keeps failing, reprint the sticker."], "raw": raw[:300]}
    warnings = []
    q["sku_key"], found = resolve_product(db, q["sku"], {q["part"]})
    known = db.execute("SELECT * FROM parts WHERE sku_key=? AND part=?", (q["sku_key"], q["part"])).fetchone()
    if not known:
        warnings.append("This part is not in the cutlist.")
    else:
        size = f'{known["length"]}*{known["width"]}*{known["thick"]}'
        if not same_size(size, q["size"]):
            warnings.append(f'Sticker size {q["size"]} is different from cutlist size {size}.')
        if known["qty"] != q["pieces"] and len(q["jos"]) == 1:
            warnings.append(f'Sticker says {q["pieces"]} pieces, cutlist says {known["qty"]}.')
    where = (q["sku_key"], q["job_key"], q["part"], q["piece"], sticker or 0)
    done = {r["station"]: r["ts"] for r in db.execute(
        "SELECT station, ts FROM scans WHERE kind='part' AND sku_key=? AND job=? AND part=? AND piece=?"
        " AND ifnull(sticker, 0)=? AND voided=0", where)}
    if check_earlier:
        skipped = [STATIONS[n] for n in range(station) if n not in done]
        if skipped:
            warnings.append("No earlier scan at: " + ", ".join(skipped) + ".")

    scan_id = None
    if station not in done:
        try:
            with db:
                scan_id = db.execute(
                    "INSERT INTO scans(ts,station,operator,sku_key,sku,part,job,finish,name,piece,pieces,size,route,raw,"
                    "warnings,kind,batch,sticker) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,'part',?,?)",
                    (now(), station, operator.strip()[:60], q["sku_key"], q["sku"], q["part"], q["job_key"], q["finish"],
                     q["name"], q["piece"], q["pieces"], q["size"], q["route"], raw, " ".join(warnings), q["batch"],
                     sticker)).lastrowid
        except sqlite3.IntegrityError:  # the same sticker was scanned on two devices at once
            done[station] = "just now"

    pieces = unit_pieces(db, q["sku_key"], q["job_key"])
    totals = summary(pieces)
    if scan_id is None:
        level, title = "warn", f"ALREADY SCANNED at {STATIONS[station]}"
        warnings = [f"First scan: {done[station]}. Nothing was changed."]
    elif station == len(STATIONS) - 1 and totals["reached"][station] == totals["total"] and known:
        level, title = ("warn" if warnings else "ok"), "SAVED: all pieces of this unit are packed"
    else:
        level, title = ("warn", "SAVED, but check this") if warnings else ("ok", f"SAVED: {STATIONS[station]}")
    return {"level": level, "title": title, "messages": warnings, "scan_id": scan_id, "station": station, "piece": q,
            "totals": totals, "missing": [p for p in pieces if p["at"] < station]}


def undo_scan(db, scan_id):
    with db:  # kept in the table, marked as voided, so there is a history
        return db.execute("UPDATE scans SET voided=1 WHERE id=? AND voided=0", (scan_id,)).rowcount == 1


def list_units(db):
    """Units scanned by sticker that do not belong to an imported batch."""
    units = []
    for u in db.execute("SELECT sku_key, job, MAX(sku) sku, MAX(finish) finish, MAX(ts) last FROM scans"
                        " WHERE voided=0 AND kind='part' AND grp IS NULL GROUP BY sku_key, job ORDER BY last DESC"):
        units.append({**dict(u), **summary(unit_pieces(db, u["sku_key"], u["job"]))})
    return units
