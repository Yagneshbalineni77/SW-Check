"""Batch lists and the stickers printed for them.

Two kinds of file are read by import_batch:
  "Batch 496 S.xlsx"     Beam Saw tab + HF tab with its Lapping section.
  "SW Auto Expander"     Input Sheet (same columns as Beam Saw), a JO list tab (Job Order, SKU Code, SKU Description)
                         and the Print sheet: one row per printed sticker. With it every sticker is tallied one by one.

scan          handles every scan: a board label at the beam saw, a part sticker anywhere, a JO at packing,
              a material code from a daily list.
group_progress / batch_overview / sticker_rows / list_batches  answer "what is done, what is pending".
"""
import difflib
import re
import sqlite3
from collections import Counter, defaultdict

import daily
import tracker_core as core
from tracker_core import STATIONS

BEAM, QC, SUB, PACK = range(4)

SCHEMA = """
CREATE TABLE IF NOT EXISTS batches(batch TEXT PRIMARY KEY, title TEXT, source TEXT, imported TEXT);
CREATE TABLE IF NOT EXISTS jo_groups(batch TEXT, grp TEXT, label TEXT, sku_key TEXT, sku TEXT, jos TEXT,
  units INTEGER, PRIMARY KEY(batch, grp));
CREATE TABLE IF NOT EXISTS jobs(batch TEXT, jo INTEGER, grp TEXT, PRIMARY KEY(batch, jo));
CREATE TABLE IF NOT EXISTS boards(batch TEXT, board TEXT, grp_no TEXT, material TEXT, length TEXT, thick TEXT,
  width TEXT, pieces TEXT, used TEXT, PRIMARY KEY(batch, board));
CREATE TABLE IF NOT EXISTS cut_lines(id INTEGER PRIMARY KEY, batch TEXT, row_no INTEGER, board TEXT, grp TEXT,
  sku_key TEXT, part TEXT, matched INTEGER, full_name TEXT, name TEXT, length TEXT, width TEXT, thick TEXT,
  qty INTEGER, makes INTEGER, kind TEXT, route TEXT);
CREATE TABLE IF NOT EXISTS laps(id INTEGER PRIMARY KEY, batch TEXT, row_no INTEGER, lno TEXT, jo_text TEXT,
  grp TEXT, sku_key TEXT, part TEXT, full_name TEXT, strips TEXT, final TEXT);
CREATE TABLE IF NOT EXISTS issues(id INTEGER PRIMARY KEY, batch TEXT, level TEXT, code TEXT, tab TEXT,
  row_no INTEGER, message TEXT);
CREATE INDEX IF NOT EXISTS cut_lines_by_group ON cut_lines(batch, grp);
CREATE TABLE IF NOT EXISTS stickers(id INTEGER PRIMARY KEY, batch TEXT, row_no INTEGER, board TEXT, raw TEXT,
  raw_key TEXT, copy INTEGER, sku_key TEXT, sku TEXT, part TEXT, name TEXT, finish TEXT, job TEXT, jo INTEGER,
  grp TEXT, piece INTEGER, pieces INTEGER, size TEXT, route TEXT);
CREATE INDEX IF NOT EXISTS stickers_by_text ON stickers(batch, raw_key);
CREATE INDEX IF NOT EXISTS stickers_by_job ON stickers(batch, jo);
CREATE TABLE IF NOT EXISTS job_orders(batch TEXT, jo INTEGER, code TEXT, sku_code TEXT, description TEXT,
  qty TEXT, row_no INTEGER, PRIMARY KEY(batch, jo));
"""

LEVELS = {"error": 0, "warn": 1, "info": 2}
BOARD_LABEL = re.compile(r"(\d+)\s*[-/ ]\s*B\s*(\d+)", re.I)
MATERIAL_CODE = re.compile(r"\d{8,12}")
SA = re.compile(r"(?<![A-Z])S\.?\s?A(?![A-Z])", re.I)


def connect(path):
    db = core.connect(path)
    db.executescript(SCHEMA)
    db.executescript(daily.SCHEMA)
    if "pack" not in {r["name"] for r in db.execute("PRAGMA table_info(jo_groups)")}:
        # "Dining Chair Pack of 2": one JO is 2 chairs, so it needs the cutlist quantity twice.
        db.execute("ALTER TABLE jo_groups ADD COLUMN pack INTEGER DEFAULT 1")
    return db


def raw_key(text):
    """Sticker text without spacing or separators, so " | " and line breaks read the same."""
    return re.sub(r"[\s|]+", " ", str(text or "")).strip().lower()


def group_by(items, key):
    out = defaultdict(list)
    for x in items:
        out[key(x)].append(x)
    return out


def row_ranges(rows):
    """[140, 141, 142, 150] -> "140-142, 150"."""
    nums, out = sorted(set(rows)), []
    for n in nums:
        if out and n == out[-1][1] + 1:
            out[-1][1] = n
        else:
            out.append([n, n])
    return ", ".join(str(a) if a == b else f"{a}-{b}" for a, b in out)


def num(text):
    try:
        return float(str(text).strip())
    except ValueError:
        return None


def whole(x):
    return int(x) if x is not None and float(x).is_integer() else None


# ---------------------------------------------------------------- import

def find_tab(names, *wanted):
    for w in wanted:
        for n in names:
            if re.sub(r"\W", "", n.lower()) == w:
                return n
    return None


def header_map(rows, must):
    """Find the header row (it has "Board No") and map lower-case titles to column letters."""
    for i, (_, r) in enumerate(rows[:15]):
        titles = {}
        for col in sorted(r, key=lambda c: (len(c), c)):
            titles.setdefault(r[col].lower().strip(), col)
        if all(m in titles for m in must):
            return i, titles
    raise ValueError("Header row not found. It needs these columns: " + ", ".join(must))


def classify_size(line, cut, board_width):
    """How the list size relates to the cutlist size. Returns (kind, makes, level, message)."""
    L, W, T = (num(line[k]) for k in ("length", "width", "thick"))
    cL, cW, cT = (num(cut[k]) for k in ("length", "width", "thick"))
    qty = line["qty"]
    if "BAND" in line["route"].upper():
        return "board", 0, "info", (f"Goes to the band saw as a blank ({L:g}x{W:g}x{T:g}); parts are cut from it there, "
                                    "so they are counted after the band saw, not here.")
    if None in (L, W, T, cL, cW, cT) or (L, W, T) == (cL, cW, cT):
        return "part", qty, None, None
    if sorted((L, W, T)) == sorted((cL, cW, cT)):
        return "part", qty, "info", "Length and width are swapped compared with the cutlist (same part)."
    if (L, T) == (cL, cT) and cW:
        n = round(W / cW)
        if n >= 2 and 0 <= W - n * cW <= 8 * n:
            return "bucket", qty * n, "info", (f"Cut {W:g} wide = {n} parts of {cW:g} side by side (same length, "
                                               "split later). Not an error.")
    if board_width and W == board_width and W > cW:
        return "board", 0, "info", (f"Whole board {L:g}x{W:g}x{T:g} goes on to the next machine; the cutlist part is "
                                    f"{cL:g}x{cW:g}x{cT:g}. Parts are counted after that machine, not here.")
    if all(abs(a - b) <= 5 for a, b in ((L, cL), (W, cW), (T, cT))):
        return "part", qty, "info", (f"Cut a little bigger than the cutlist ({L:g}x{W:g}x{T:g} vs "
                                     f"{cL:g}x{cW:g}x{cT:g}): trimming allowance?")
    return "part", qty, "warn", f"Size {L:g}x{W:g}x{T:g} is different from the cutlist {cL:g}x{cW:g}x{cT:g}."


def import_batch(db, xlsx, source=""):
    """Read a batch file and store it. Scans are never deleted; re-importing a batch replaces only its list."""
    names = core.sheet_names(xlsx)
    beam_tab = find_tab(names, "beamsaw", "beamsawlist", "inputsheet")
    if not beam_tab:
        raise ValueError('The file has no "Beam Saw" (or "Input Sheet") tab. Tabs found: ' + ", ".join(names))
    hf_tab = find_tab(names, "hf", "hflist")
    if not db.execute("SELECT 1 FROM parts LIMIT 1").fetchone():
        raise ValueError("Load the cutlist first: the batch list is checked against it.")

    rows = list(core.read_rows(xlsx, beam_tab))
    hi, cols = header_map(rows, ["board no", "jo", "component complete name", "l", "w", "t", "qty"])
    issues = []

    def issue(level, code, tab, row, msg):
        issues.append((level, code, tab, row, msg))

    title = next((t for _, r in rows[:hi] for t in r.values()), "")

    # 1. Read the lines.
    raw_lines = []
    for row_no, r in rows[hi + 1:]:
        g = lambda k: r.get(cols.get(k, ""), "")  # noqa: E731
        full, board = g("component complete name"), g("board no")
        if not full and not board:
            continue
        qty = whole(num(g("qty")))
        jo = core.parse_jo(g("jo"))
        if not full or not board or not qty or not jo:
            issue("error", "bad_row", beam_tab, row_no, f'Row not understood (board "{board}", JO "{g("jo")}", '
                  f'qty "{g("qty")}"); it was left out.')
            continue
        # BW is a width in some lists and the first machine (Bacci, BAND SAW, DMS...) in others.
        bw = g("bw") if num(g("bw")) is None else ""
        route = " | ".join(x for x in (bw, g("p1"), g("p2"), g("p3"), g("p4")) if x)
        sku, _, part = full.rpartition(" ")
        raw_lines.append(dict(row=row_no, board=board.upper(), grp_no=g("group no"), jo_text=g("jo"), jo=jo,
                              full=full, sku=sku, part=part.upper(), name=g("component name"), length=core.clean_number(g("l")),
                              width=core.clean_number(g("w")), thick=core.clean_number(g("t")), qty=qty, route=route,
                              board_width=num(g("board width"))))
    if not raw_lines:
        raise ValueError(f'No cutting lines were found in the "{beam_tab}" tab.')

    m = re.search(r"batch\s*-?\s*(\d+)", title, re.I)
    batch = str(int(m.group(1))) if m else Counter(x["jo"][0] for x in raw_lines).most_common(1)[0][0]
    for x in raw_lines:
        if x["jo"][0] != batch:
            issue("warn", "other_batch", beam_tab, x["row"], f'JO {x["jo_text"]} is not from batch {batch}.')
    print_tab = find_tab(names, "printsheet", "stickers", "stickersheet")
    jo_tab, job_orders = read_job_orders(xlsx, names, batch, {beam_tab, hf_tab, print_tab})

    # 2. Match names to the cutlist. Decide per list name, so all its parts land on the same product.
    by_name = defaultdict(set)
    for x in raw_lines:
        by_name[core.sku_key(x["sku"])].add(x["part"])
    product = {}
    for x in raw_lines:
        k = core.sku_key(x["sku"])
        if k not in product:
            product[k] = core.resolve_product(db, x["sku"], by_name[k])[0]
            if product[k] != k and db.execute("SELECT 1 FROM parts WHERE sku_key=?", (product[k],)).fetchone():
                cut_name = db.execute("SELECT sku FROM parts WHERE sku_key=?", (product[k],)).fetchone()[0]
                issue("info", "name_alias", beam_tab, x["row"],
                      f'"{x["sku"]}" on this list is taken to be "{cut_name}" in the cutlist (name differs).')
    cutlist = {}
    for x in raw_lines:
        k = product[core.sku_key(x["sku"])]
        cut = db.execute("SELECT * FROM parts WHERE sku_key=? AND part=?", (k, x["part"])).fetchone()
        if not cut:  # this one part may still be under a sister product name
            k2, found = core.resolve_product(db, x["sku"], {x["part"]})
            if found:
                k, cut = k2, db.execute("SELECT * FROM parts WHERE sku_key=? AND part=?", (k2, x["part"])).fetchone()
        x["sku_key"], x["matched"] = k, int(cut is not None)
        if cut:
            cutlist[k, x["part"]] = cut
            kind, makes, level, msg = classify_size(x, cut, x["board_width"])
            x["kind"], x["makes"] = kind, makes
            if level:
                issue(level, "size", beam_tab, x["row"], f'{x["board"]} {x["full"]}: {msg}')
        else:
            x["kind"], x["makes"] = "part", x["qty"]
            issue("error", "not_in_cutlist", beam_tab, x["row"],
                  f'{x["board"]} {x["full"]}: this part is not in the cutlist (old cutlist, or wrong name?).')
        if not x["route"]:
            issue("warn", "no_route", beam_tab, x["row"], f'{x["board"]} {x["full"]}: no machine route (P1-P4 empty). '
                  "Where does it go after the beam saw?")
        elif not SA.search(x["route"]):
            issue("info", "route_no_sa", beam_tab, x["row"], f'{x["board"]} {x["full"]}: route "{x["route"]}" '
                  "does not end at sub assembly (SA).")

    # 3. JO groups: "496-10 & 11" is one group of 2 units of the same product.
    groups, jo_group = {}, {}
    for x in raw_lines:
        b, jos = x["jo"]
        gkey = core.job_key(b, jos)
        x["grp"] = gkey
        g = groups.setdefault(gkey, dict(label=x["jo_text"], jos=jos, products=Counter(), rows=[]))
        g["products"][x["sku_key"]] += 1
        g["rows"].append(x["row"])
        for j in jos:
            if jo_group.setdefault(j, gkey) != gkey:
                issue("warn", "jo_two_groups", beam_tab, x["row"],
                      f'JO {b}-{j} is in two groups: "{groups[jo_group[j]]["label"]}" and "{x["jo_text"]}".')
    group_rows = []
    for gkey, g in groups.items():
        main, _ = g["products"].most_common(1)[0]
        if len(g["products"]) > 1:
            others = [k for k in g["products"] if k != main]
            issue("error", "jo_two_products", beam_tab, g["rows"][0],
                  f'JO {g["label"]} has lines for more than one product: {", ".join(sorted([main, *others]))}.')
        sku = (db.execute("SELECT sku FROM parts WHERE sku_key=?", (main,)).fetchone()
               or [next(x["sku"] for x in raw_lines if x["sku_key"] == main)])[0]
        packs = {pack_of(job_orders[j]["description"]) if j in job_orders else 1 for j in g["jos"]}
        g["sku_key"], g["sku"], g["pack"] = main, sku, max(packs)
        g["mult"] = len(g["jos"]) * g["pack"]
        if len(packs) > 1:
            issue("warn", "pack_mixed", jo_tab, None, f'JO {g["label"]}: the JO list has different pack sizes for these JOs.')
        group_rows.append((batch, gkey, g["label"], main, sku, ",".join(map(str, g["jos"])), len(g["jos"]), g["pack"]))
    product_groups = defaultdict(list)
    for gkey, g in groups.items():
        product_groups[g["sku_key"]].append(gkey)
    numbers = sorted(jo_group)
    gaps = [n for n in range(numbers[0], numbers[-1] + 1) if n not in jo_group] if numbers else []
    if gaps:
        issue("info", "jo_gap", beam_tab, None, "No lines on this list for JO " + ", ".join(f"{batch}-{n}" for n in gaps)
              + ". Cut in another batch, or missing?")

    # Same row typed more than once?
    seen = Counter((x["board"], x["jo_text"], x["full"], x["length"], x["width"], x["thick"], x["qty"]) for x in raw_lines)
    for key, n in seen.items():
        if n > 1:
            first = next(x for x in raw_lines if (x["board"], x["jo_text"], x["full"], x["length"], x["width"],
                                                  x["thick"], x["qty"]) == key)
            issue("warn", "repeated_row", beam_tab, first["row"], f'{key[0]} {key[2]} (qty {key[6]}) is on the list '
                  f"{n} times. Intended, or copied by mistake?")

    # A wide "bucket" piece can hold sister parts of the same size (HB divider RH + LH): share the extra out.
    for gkey, g in groups.items():
        units = g["mult"]
        on_list = {x["part"] for x in raw_lines if x["grp"] == gkey}
        for x in [x for x in raw_lines if x["grp"] == gkey and x["kind"] == "bucket"]:
            cut = cutlist[x["sku_key"], x["part"]]
            made = sum(y["makes"] for y in raw_lines if y["grp"] == gkey and y["part"] == x["part"] and y["sku_key"] == x["sku_key"])
            extra = made - cut["qty"] * units
            for sis in db.execute("SELECT * FROM parts WHERE sku_key=? AND length=? AND width=? AND thick=? AND part<>?"
                                  " ORDER BY part", (x["sku_key"], cut["length"], cut["width"], cut["thick"], x["part"])):
                if extra <= 0:
                    break
                if sis["part"] in on_list:
                    continue
                share = min(extra, sis["qty"] * units)
                extra -= share
                x["makes"] -= share
                cutlist[x["sku_key"], sis["part"]] = sis
                raw_lines.append({**x, "part": sis["part"], "name": sis["name"], "qty": 0, "makes": share,
                                  "full": f'{x["sku"]} {sis["part"]}'})
                on_list.add(sis["part"])
                issue("info", "bucket_share", beam_tab, x["row"], f'{x["board"]} {x["full"]}: the wide piece also gives '
                      f'{share} x {sis["part"]} {sis["name"]} (same size), so that part is counted as cut here too.')

    # 4. HF tab: boards and the Lapping section.
    boards, laps = {}, []
    if hf_tab:
        hf = list(core.read_rows(xlsx, hf_tab, keep_lines=True))
        try:
            hhi, hcols = header_map(hf, ["board no", "raw material"])
        except ValueError:
            hhi, hcols = None, {}
            issue("warn", "hf_header", hf_tab, None, "HF tab header not found, so board details were not read.")
        lap_start = next((n for n, r in hf if any(v.strip().lower() == "lapping" for v in r.values())), None)
        if hhi is not None:
            for row_no, r in hf[hhi + 1:]:
                if lap_start and row_no >= lap_start:
                    break
                g = lambda k: r.get(hcols.get(k, ""), "")  # noqa: E731
                b = g("board no").upper()
                if b:
                    boards[b] = (batch, b, g("group no"), g("raw material"), core.clean_number(g("l")),
                                 core.clean_number(g("thickness")), core.clean_number(g("total width")),
                                 core.clean_number(g("number of pieces")), core.clean_number(g("utilization %")))
        if lap_start:
            for row_no, r in hf:
                if row_no <= lap_start or not re.fullmatch(r"L\d+", r.get("A", ""), re.I):
                    continue
                jo = core.parse_jo(r.get("B", ""))
                names_ = [n for n in r.get("F", "").split("\n") if n.strip()]
                strips, final = r.get("I", ""), r.get("J", "")
                if not jo or not names_:
                    issue("warn", "lap_row", hf_tab, row_no, f'Lapping row {r.get("A")} not understood '
                          f'(JO "{r.get("B", "")}", name "{r.get("F", "")}").')
                    continue
                for full in names_:
                    sku, _, part = full.rpartition(" ")
                    k, found = core.resolve_product(db, sku, {part.upper()})
                    gk = None
                    if not found:
                        issue("warn", "lap_not_in_cutlist", hf_tab, row_no, f'Lapping {r["A"]}: "{full}" is not in the cutlist.')
                    mine = product_groups.get(k, [])
                    if not mine:
                        issue("warn", "lap_no_group", hf_tab, row_no, f'Lapping {r["A"]}: "{full}" is not in the Beam Saw tab, '
                              "so its JO cannot be checked.")
                    else:
                        overlap = [g for g in mine if set(groups[g]["jos"]) & set(jo[1])]
                        gk = (overlap or mine)[0]
                        if not overlap:
                            said = ", ".join(
                                f"{jo[0]}-{j} is {groups[jo_group[j]]['sku']}" if j in jo_group else f"{jo[0]}-{j} is not in the Beam Saw tab"
                                for j in jo[1])
                            issue("error", "lap_jo_mismatch", hf_tab, row_no,
                                  f'Lapping {r["A"]} says JO {r.get("B")} for "{full}". But in the Beam Saw tab {said}; '
                                  f'this product is JO {" / ".join(groups[g]["label"] for g in mine)}. Which is right?')
                    laps.append((batch, row_no, r["A"], r.get("B", ""), gk, k, part.upper(), full, strips, final))
    for x in raw_lines:
        if boards and x["board"] not in boards:
            issue("warn", "board_not_in_hf", beam_tab, x["row"], f'Board {x["board"]} is not in the HF tab.')
    on_board = Counter()
    for x in raw_lines:
        on_board[x["board"]] += x["qty"]
    for b, rec in boards.items():
        if num(rec[7]) is not None and num(rec[7]) != on_board.get(b, 0):
            issue("warn", "board_pieces", hf_tab, None,
                  f"Board {b}: HF says {rec[7]} pieces, the Beam Saw tab has {on_board.get(b, 0)}.")
    for x in raw_lines:  # boards only in the Beam Saw tab still need a row so they can be scanned
        boards.setdefault(x["board"], (batch, x["board"], x["grp_no"], "", "", x["thick"],
                                       core.clean_number(x["board_width"] or ""), "", ""))

    # 5. Quantities per group against the cutlist, and parts that come from somewhere else.
    lapped = {(lp[4], lp[6]) for lp in laps}
    for gkey, g in groups.items():
        made, band = Counter(), set()
        for x in raw_lines:
            if x["grp"] == gkey and x["sku_key"] == g["sku_key"]:
                made[x["part"]] += x["makes"]
                if x["kind"] == "board":
                    band.add(x["part"])
        units = g["mult"]
        said = f'{len(g["jos"])} JO{"s" * (len(g["jos"]) > 1)}' + (f' x pack of {g["pack"]}' if g["pack"] > 1 else "")
        for part, n in made.items():
            cut = cutlist.get((g["sku_key"], part))
            if cut and part not in band and n != cut["qty"] * units:
                issue("warn", "qty", beam_tab, g["rows"][0],
                      f'JO {g["label"]} ({said}) {g["sku"]} {part} {cut["name"]}: the list '
                      f'makes {n}, the cutlist needs {cut["qty"]} x {units} = {cut["qty"] * units}.')
        elsewhere = [r["name"] for r in db.execute(
            "SELECT part, name FROM parts WHERE sku_key=? AND tracked=1 ORDER BY part", (g["sku_key"],))
            if r["part"] not in made and (gkey, r["part"]) not in lapped]
        if elsewhere:
            shown = ", ".join(sorted(set(elsewhere))[:8]) + (", ..." if len(set(elsewhere)) > 8 else "")
            issue("info", "parts_elsewhere", beam_tab, g["rows"][0],
                  f'JO {g["label"]} {g["sku"]}: {len(elsewhere)} cutlist parts are not on this list or in lapping '
                  f"({shown}). Where are they cut?")

    # 6. Sticker sheet (one row per printed sticker) and the JO list, when the file has them.
    stickers = read_stickers(db, xlsx, print_tab, batch, raw_lines, groups, jo_group, issue)
    check_job_orders(jo_tab, job_orders, batch, groups, jo_group, stickers, issue)

    # 7. Save. Scans stay; part scans already made for these JOs are linked to their group and sticker.
    with db:
        for t in ("jo_groups", "jobs", "boards", "cut_lines", "laps", "issues", "job_orders"):
            db.execute(f"DELETE FROM {t} WHERE batch=?", (batch,))
        if print_tab:  # a plain beam saw list for the same batch leaves its stickers alone
            save_stickers(db, batch, stickers)
        db.executemany("INSERT INTO job_orders VALUES(?,?,?,?,?,?,?)",
                       [(batch, jo, r["code"], r["sku_code"], r["description"], r["qty"], r["row"]) for jo, r in job_orders.items()])
        db.execute("INSERT OR REPLACE INTO batches VALUES(?,?,?,?)", (batch, title, source, core.now()))
        db.executemany("INSERT INTO jo_groups(batch, grp, label, sku_key, sku, jos, units, pack) VALUES(?,?,?,?,?,?,?,?)",
                       group_rows)
        db.executemany("INSERT INTO jobs VALUES(?,?,?)", [(batch, j, g) for j, g in jo_group.items()])
        db.executemany("INSERT INTO boards VALUES(?,?,?,?,?,?,?,?,?)", boards.values())
        db.executemany(
            "INSERT INTO cut_lines(batch,row_no,board,grp,sku_key,part,matched,full_name,name,length,width,thick,qty,"
            "makes,kind,route) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            [(batch, x["row"], x["board"], x["grp"], x["sku_key"], x["part"], x["matched"], x["full"], x["name"],
              x["length"], x["width"], x["thick"], x["qty"], x["makes"], x["kind"], x["route"]) for x in raw_lines])
        db.executemany("INSERT INTO laps(batch,row_no,lno,jo_text,grp,sku_key,part,full_name,strips,final)"
                       " VALUES(?,?,?,?,?,?,?,?,?,?)", laps)
        db.executemany("INSERT INTO issues(batch,level,code,tab,row_no,message) VALUES(?,?,?,?,?,?)",
                       [(batch, *i) for i in issues])
        relink_scans(db, batch)
    count = Counter(i[0] for i in issues)
    return {"batch": batch, "title": title, "lines": sum(x["qty"] > 0 for x in raw_lines), "boards": len(boards), "jo_groups": len(groups),
            "jos": len(jo_group), "lapping_rows": len({lp[1] for lp in laps}), "stickers": len(stickers),
            "job_list": len(job_orders), "errors": count["error"], "warnings": count["warn"], "notes": count["info"]}


def read_stickers(db, xlsx, tab, batch, raw_lines, groups, jo_group, issue):
    """The Print sheet: column A is the board, one column holds the sticker (QR) text."""
    if not tab:
        return []
    out, copies, resolved = [], Counter(), {}
    for row_no, r in core.read_rows(xlsx, tab):
        texts = [r[c] for c in sorted(r, key=lambda c: (len(c), c), reverse=True)]  # the QR text is the right-most column
        found = next(((t, q) for t in texts for q in [core.parse_qr(t)] if q), None)
        if not found:
            if any(re.search(r"\(\s*\d+\s*/\s*\d+\s*\)", t) for t in texts):
                issue("error", "sticker_unreadable", tab, row_no, f'Sticker text not understood: "{texts[0][:120]}". '
                      "A scanner will not recognise this sticker.")
            continue
        raw, q = found
        key = raw_key(raw)
        copies[key] += 1
        if q["sku_key"] not in resolved:
            resolved[q["sku_key"]] = core.resolve_product(db, q["sku"], {q["part"]})[0]
        board = re.fullmatch(r"B\s*0*(\d+)", r.get("A", ""), re.I)
        gs = {jo_group.get(j) for j in q["jos"]} if q["batch"] == batch else {None}
        out.append(dict(row=row_no, board=f"B{board.group(1)}" if board else "", raw=raw, raw_key=key, copy=copies[key],
                        sku_key=resolved[q["sku_key"]], sku=q["sku"], part=q["part"], name=q["name"], finish=q["finish"],
                        job=q["job_key"], jo=q["jos"][0] if len(q["jos"]) == 1 else None,
                        grp=gs.pop() if len(gs) == 1 else None, piece=q["piece"], pieces=q["pieces"], size=q["size"],
                        route=q["route"]))
    if not out:
        issue("warn", "no_stickers", tab, None, f'No sticker text was found in the "{tab}" tab.')
        return out

    for (sk, part), rs in group_by(out, lambda s: (s["sku_key"], s["part"])).items():
        if not db.execute("SELECT 1 FROM parts WHERE sku_key=? AND part=?", (sk, part)).fetchone():
            issue("error", "sticker_not_in_cutlist", tab, rs[0]["row"],
                  f'"{rs[0]["sku"]} {part}" ({len(rs)} stickers, rows {row_ranges(s["row"] for s in rs)}) is not in the cutlist.')
    for job, rs in group_by(out, lambda s: s["job"]).items():
        if not job.startswith(batch + "-"):
            issue("warn", "sticker_other_batch", tab, rs[0]["row"], f"{len(rs)} stickers are for JO {job}, not batch {batch}.")
        elif rs[0]["grp"] is None:
            issue("warn", "sticker_jo_not_on_list", tab, rs[0]["row"],
                  f"{len(rs)} stickers are for JO {job}, which is not on the cutting list.")
        else:
            g = groups[rs[0]["grp"]]
            wrong = sorted({s["sku"] for s in rs if s["sku_key"] != g["sku_key"]})
            if wrong:
                issue("error", "sticker_wrong_product", tab, rs[0]["row"],
                      f'Stickers for JO {job} say {", ".join(wrong)}, but on the cutting list JO {g["label"]} is {g["sku"]}.')

    # Piece numbers: for one JO and part, N stickers should be numbered 1/N to N/N.
    for (job, sk, part), rs in group_by(out, lambda s: (s["job"], s["sku_key"], s["part"])).items():
        n, nums, tops = len(rs), Counter(s["piece"] for s in rs), {s["pieces"] for s in rs}
        if tops == {n} and set(nums) == set(range(1, n + 1)):
            continue
        twice = sorted(k for k, v in nums.items() if v > 1)
        shown = ", ".join(f'{s["piece"]}/{s["pieces"]}' for s in rs)
        head = f'JO {job} {rs[0]["sku"]} part {part} {rs[0]["name"]}: {n} stickers numbered {shown} (rows {row_ranges(s["row"] for s in rs)}).'
        if twice:
            issue("error", "sticker_numbers", tab, rs[0]["row"], f'{head} Number{"s" * (len(twice) > 1)} '
                  f'{", ".join(map(str, twice))} {"are" if len(twice) > 1 else "is"} printed twice, so two pieces carry the same '
                  f"number. They should be 1/{n} to {n}/{n}. The tracker counts both, but reprint them so people are not confused.")
        else:
            issue("warn", "sticker_numbers", tab, rs[0]["row"], f"{head} Expected 1/{n} to {n}/{n}.")

    # Stickers printed against pieces on the cutting list, per JO group and part.
    listed = Counter()
    for x in raw_lines:
        if x["qty"]:
            listed[x["grp"], x["sku_key"], x["part"]] += x["qty"]
    printed = Counter((s["grp"], s["sku_key"], s["part"]) for s in out if s["grp"])
    for k in sorted(set(listed) | set(printed), key=lambda k: (core.part_order(k[0]), core.part_order(k[2]))):
        if listed[k] != printed[k]:
            g = groups[k[0]]
            name = next((x["name"] for x in raw_lines if (x["grp"], x["sku_key"], x["part"]) == k), "") or \
                next((s["name"] for s in out if (s["grp"], s["sku_key"], s["part"]) == k), "")
            if not printed[k]:
                msg = f"{listed[k]} pieces on the cutting list, but no sticker was printed."
            elif not listed[k]:
                msg = f"{printed[k]} stickers printed, but this part is not on the cutting list."
            else:
                msg = f"{listed[k]} pieces on the cutting list, {printed[k]} stickers printed."
            issue("warn", "sticker_count", tab, None, f'JO {g["label"]} part {k[2]} {name}: {msg}')
    return out


def read_job_orders(xlsx, names, batch, skip):
    """The JO list tab (Batch, Job Order "HSRSW-B503-01", SKU Code, Batch Qty, SKU Description)."""
    for tab in names:
        if tab in skip or "expand" in tab.lower():
            continue
        rows = list(core.read_rows(xlsx, tab))
        try:
            hi, cols = header_map(rows, ["job order", "sku description"])
        except ValueError:
            continue
        out = {}
        for row_no, r in rows[hi + 1:]:
            g = lambda k: r.get(cols.get(k, ""), "")  # noqa: E731
            m = re.search(r"(\d+)\s*-\s*(\d+)\s*$", g("job order"))
            if m and str(int(m.group(1))) == batch:
                out[int(m.group(2))] = dict(row=row_no, code=g("job order"), sku_code=g("sku code"),
                                            description=g("sku description"), qty=core.clean_number(g("batch qty")))
        return tab, out
    return None, {}


def pack_of(description):
    m = re.search(r"pack\s*of\s*(\d+)", description or "", re.I)
    return int(m.group(1)) if m and 0 < int(m.group(1)) <= 20 else 1


def first_word(text):
    return (re.findall(r"[a-z]+", text.lower()) or [""])[0]


def check_job_orders(tab, job_orders, batch, groups, jo_group, stickers, issue):
    if not job_orders:
        return
    missing = [jo for jo in sorted(job_orders) if jo not in jo_group]
    if missing:
        issue("info", "jo_list_not_cut", tab, None, f"{len(missing)} JOs in the JO list are not on this cutting list: "
              + "; ".join(f'{batch}-{jo} {job_orders[jo]["description"]}' for jo in missing) + ". Cut on another list?")
    extra = [jo for jo in sorted(jo_group) if jo not in job_orders]
    if extra:
        issue("warn", "jo_not_in_jo_list", tab, None, "On the cutting list but not in the JO list: "
              + ", ".join(f"{batch}-{jo}" for jo in extra) + ".")
    by_jo = group_by(stickers, lambda s: s["jo"])
    for jo, rec in sorted(job_orders.items()):
        if jo not in jo_group:
            continue
        g = groups[jo_group[jo]]
        a, b = first_word(rec["description"]), first_word(g["sku"])
        if a and b and difflib.SequenceMatcher(None, a, b).ratio() < 0.75:
            issue("warn", "jo_product", tab, rec["row"], f'JO {batch}-{jo} is "{rec["description"]}" in the JO list, '
                  f'but the cutting list has {g["sku"]} for JO {g["label"]}.')
        fin = re.search(r"-\s*([A-Z]{2})\s*$", rec["description"])
        bad = sorted({s["finish"] for s in by_jo.get(jo, []) if fin and s["finish"] and s["finish"] != fin.group(1)})
        if bad:
            issue("warn", "jo_finish", tab, rec["row"], f'JO {batch}-{jo} is "{rec["description"]}" (finish {fin.group(1)}), '
                  f'but its stickers say {", ".join(bad)}.')


def save_stickers(db, batch, stickers):
    """Keep the id of every sticker that is still there, so scans stay linked to it after a re-import."""
    have = {(r["raw_key"], r["copy"]): r["id"] for r in db.execute("SELECT id, raw_key, copy FROM stickers WHERE batch=?", (batch,))}
    keep = set()
    cols = ("row_no", "board", "raw", "raw_key", "copy", "sku_key", "sku", "part", "name", "finish", "job", "jo", "grp",
            "piece", "pieces", "size", "route")
    for s in stickers:
        vals = [s["row"], *(s[c] for c in cols[1:])]
        sid = have.get((s["raw_key"], s["copy"]))
        if sid:
            keep.add(sid)
            db.execute(f"UPDATE stickers SET {', '.join(c + '=?' for c in cols)} WHERE id=?", (*vals, sid))
        else:
            db.execute(f"INSERT INTO stickers(batch, {', '.join(cols)}) VALUES(?{', ?' * len(cols)})", (batch, *vals))
    gone = [i for i in have.values() if i not in keep]
    for i in range(0, len(gone), 500):
        chunk = gone[i:i + 500]
        db.execute(f"DELETE FROM stickers WHERE id IN ({','.join('?' * len(chunk))})", chunk)


def relink_scans(db, batch):
    jo_group = dict(db.execute("SELECT jo, grp FROM jobs WHERE batch=?", (batch,)).fetchall())
    for s in db.execute("SELECT id, job FROM scans WHERE kind='part' AND batch=?", (batch,)).fetchall():
        jo = core.parse_jo(s["job"])
        gs = {jo_group.get(j) for j in jo[1]} if jo else {None}
        db.execute("UPDATE scans SET grp=? WHERE id=?", (gs.pop() if len(gs) == 1 else None, s["id"]))
    # Stickers scanned before the sticker sheet was loaded.
    used = {(r[0], r[1]) for r in db.execute(
        "SELECT sticker, station FROM scans WHERE voided=0 AND kind='part' AND sticker IS NOT NULL AND batch=?", (batch,))}
    by_text = defaultdict(list)
    for s in db.execute("SELECT id, raw_key FROM stickers WHERE batch=? ORDER BY copy", (batch,)):
        by_text[s["raw_key"]].append(s["id"])
    for s in db.execute("SELECT id, raw, station FROM scans WHERE kind='part' AND voided=0 AND sticker IS NULL AND batch=?"
                        " ORDER BY id", (batch,)).fetchall():
        sid = next((i for i in by_text.get(raw_key(s["raw"]), []) if (i, s["station"]) not in used), None)
        if sid:
            db.execute("UPDATE scans SET sticker=? WHERE id=?", (sid, s["id"]))
            used.add((sid, s["station"]))


# ---------------------------------------------------------------- progress

def group_progress(db, batch, grp):
    g = db.execute("SELECT * FROM jo_groups WHERE batch=? AND grp=?", (batch, grp)).fetchone()
    if not g:
        return None
    units = g["units"]
    pack = g["pack"] or 1
    parts = {}

    def entry(part, name="", size=""):
        return parts.setdefault(part, dict(part=part, name=name, size=size, need=0, on_list=0, source="",
                                           boards=[], counts=[0] * len(STATIONS)))
    for c in db.execute("SELECT * FROM parts WHERE sku_key=?", (g["sku_key"],)):
        e = entry(c["part"], c["name"], f'{c["length"]}x{c["width"]}x{c["thick"]}')
        e["need"] = c["qty"] * units * pack
        e["tracked"] = c["tracked"]
    cut_boards = {r[0] for r in db.execute(
        "SELECT board FROM scans WHERE kind='board' AND voided=0 AND batch=? AND station=?", (batch, BEAM))}
    board_cut = Counter()
    for x in db.execute("SELECT * FROM cut_lines WHERE batch=? AND grp=? ORDER BY row_no", (batch, grp)):
        e = entry(x["part"], x["name"], f'{x["length"]}x{x["width"]}x{x["thick"]}')
        e.setdefault("tracked", 1)
        e["on_list"] += x["makes"]
        e["boards"].append(x["board"])
        e["source"] = "Band saw (whole board)" if x["kind"] == "board" else "Beam saw"
        if not e["need"]:
            e["need"] = x["makes"]
        if x["board"] in cut_boards:
            board_cut[x["part"]] += x["makes"]
    for lp in db.execute("SELECT * FROM laps WHERE batch=? AND grp=?", (batch, grp)):
        e = entry(lp["part"], lp["full_name"])
        e["source"] = e["source"] or f'Lapping {lp["lno"]}'
    for s in db.execute("SELECT part, station, COUNT(*) n FROM scans WHERE kind='part' AND voided=0 AND batch=? AND grp=?"
                        " GROUP BY part, station", (batch, grp)):
        entry(s["part"]).setdefault("tracked", 1)
        parts[s["part"]]["counts"][s["station"]] = s["n"]
    for e in parts.values():
        e["counts"][BEAM] = max(e["counts"][BEAM], board_cut[e["part"]])
        e["source"] = e["source"] or "Not on this list"
    rows = sorted((e for e in parts.values() if e.get("tracked") or e["on_list"] or any(e["counts"])),
                  key=lambda e: core.part_order(e["part"]))
    packed = [r["job"] for r in db.execute("SELECT job FROM scans WHERE kind='job' AND voided=0 AND batch=? AND grp=?"
                                           " AND station=? ORDER BY job", (batch, grp, PACK))]
    need = sum(e["need"] for e in rows)
    beam_need = sum(e["need"] for e in rows if e["source"] == "Beam saw")
    reached = [sum(min(e["counts"][s], e["need"]) for e in rows) for s in range(len(STATIONS))]
    cut = sum(min(e["counts"][BEAM], e["need"]) for e in rows if e["source"] == "Beam saw")
    if packed and len(packed) >= units:
        status = "Packed"
    elif packed:
        status = f"Packing ({len(packed)} of {units})"
    elif reached[SUB] and reached[SUB] >= need:
        status = "All parts at sub assembly"
    elif reached[SUB]:
        status = "Sub assembly (parts missing)"
    elif reached[QC]:
        status = "QC"
    elif beam_need and cut >= beam_need:
        status = "Cut, in machines"
    elif cut:
        status = "Cutting"
    else:
        status = "Not started"
    return {"batch": batch, "grp": grp, "label": g["label"], "sku": g["sku"], "sku_key": g["sku_key"], "units": units, "pack": pack,
            "jos": [f"{batch}-{j}" for j in g["jos"].split(",")], "parts": rows, "need": need, "beam_need": beam_need,
            "cut": cut, "reached": reached, "packed": packed, "status": status,
            "stickers": tally(sticker_rows(db, batch, grp=grp))}


def sticker_rows(db, batch, grp=None, jo=None, via_job=True):
    """Every printed sticker with the stations it has passed.

    A sticker counts as cut when its board label was scanned, and as packed when its JO was scanned at packing
    (via_job=False: only when the sticker itself was scanned at packing, for the scan-to-pack checklist).
    """
    sql, args = "SELECT * FROM stickers WHERE batch=?", [batch]
    if grp is not None:
        sql, args = sql + " AND grp=?", args + [grp]
    if jo is not None:
        sql, args = sql + " AND jo=?", args + [jo]
    rows = db.execute(sql + " ORDER BY id", args).fetchall()
    if not rows:
        return []
    seen = defaultdict(dict)
    for s in db.execute("SELECT sticker, station, ts, operator FROM scans WHERE voided=0 AND kind='part' AND batch=?"
                        " AND sticker IS NOT NULL ORDER BY id", (batch,)):
        seen[s["sticker"]].setdefault(s["station"], (s["ts"], s["operator"] or ""))
    boards = {r["board"]: (r["ts"], "board label") for r in db.execute(
        "SELECT board, MIN(ts) ts FROM scans WHERE kind='board' AND voided=0 AND batch=? AND station=? GROUP BY board",
        (batch, BEAM))}
    packed = {}
    for r in db.execute("SELECT job, ts FROM scans WHERE kind='job' AND voided=0 AND batch=? AND station=?", (batch, PACK)):
        jo_ = core.parse_jo(r["job"])
        if jo_:
            packed[jo_[1][0]] = (r["ts"], "JO scan")
    out = []
    for r in rows:
        st = dict(seen.get(r["id"], {}))
        if BEAM not in st and r["board"] in boards:
            st[BEAM] = boards[r["board"]]
        if via_job and PACK not in st and r["jo"] in packed:
            st[PACK] = packed[r["jo"]]
        at = max(st) if st else -1
        out.append(dict(id=r["id"], row=r["row_no"], board=r["board"], job=r["job"], jo=r["jo"], grp=r["grp"], sku=r["sku"],
                        part=r["part"], name=r["name"], finish=r["finish"], piece=r["piece"], pieces=r["pieces"],
                        size=r["size"], route=r["route"], copy=r["copy"],
                        done=[s in st for s in range(len(STATIONS))], at=at,
                        last=st[at][0] if st else "", by=st[at][1] if st else ""))
    return out


def tally(rows):
    return {"total": len(rows), "done": [sum(r["done"][s] for r in rows) for s in range(len(STATIONS))]}


def sticker_overview(db, batch):
    """Sticker tally per JO, with the JO list description."""
    rows = sticker_rows(db, batch)
    desc = {r["jo"]: r["description"] for r in db.execute("SELECT jo, description FROM job_orders WHERE batch=?", (batch,))}
    jobs = []
    for job, rs in group_by(rows, lambda r: r["job"]).items():
        jobs.append({"job": job, "grp": rs[0]["grp"], "sku": rs[0]["sku"], "finish": rs[0]["finish"],
                     "description": desc.get(rs[0]["jo"], ""), **tally(rs)})
    jobs.sort(key=lambda j: core.part_order(j["job"]))
    return {"total": tally(rows), "jobs": jobs}


def short(p):
    """A group's summary without the part list."""
    return {k: v for k, v in p.items() if k != "parts"}


def batch_overview(db, batch):
    b = db.execute("SELECT * FROM batches WHERE batch=?", (batch,)).fetchone()
    if not b:
        return None
    cut = {r["board"]: r for r in db.execute(
        "SELECT board, ts, id, operator FROM scans WHERE kind='board' AND voided=0 AND batch=? AND station=?", (batch, BEAM))}
    printed = dict(db.execute("SELECT board, COUNT(*) FROM stickers WHERE batch=? GROUP BY board", (batch,)).fetchall())
    boards = []
    for r in db.execute("SELECT * FROM boards WHERE batch=?", (batch,)):
        lines = [dict(x) for x in db.execute(
            "SELECT row_no, grp, part, name, full_name, length, width, thick, qty, kind, route, matched FROM cut_lines"
            " WHERE batch=? AND board=? ORDER BY row_no", (batch, r["board"]))]
        c = cut.get(r["board"])
        boards.append({**dict(r), "lines": lines, "cut": c["ts"] if c else "", "cut_scan": c["id"] if c else None,
                       "cut_by": (c["operator"] or "") if c else "", "stickers": printed.get(r["board"], 0)})
    boards.sort(key=lambda x: core.part_order(x["board"]))
    groups = [short(group_progress(db, batch, g["grp"])) for g in db.execute(
        "SELECT grp FROM jo_groups WHERE batch=?", (batch,))]
    groups.sort(key=lambda x: core.part_order(x["grp"]))
    issues = [dict(r) for r in db.execute("SELECT level, code, tab, row_no, message FROM issues WHERE batch=? ORDER BY id",
                                          (batch,))]
    issues.sort(key=lambda i: LEVELS[i["level"]])
    return {**dict(b), "boards": boards, "groups": groups, "issues": issues, "stickers": sticker_overview(db, batch)}


def list_batches(db):
    out = []
    for b in db.execute("SELECT * FROM batches ORDER BY CAST(batch AS INTEGER) DESC"):
        n = lambda q: db.execute(q, (b["batch"],)).fetchone()[0]  # noqa: E731
        groups = [group_progress(db, b["batch"], g[0]) for g in db.execute(
            "SELECT grp FROM jo_groups WHERE batch=?", (b["batch"],))]
        out.append({**dict(b),
                    "boards": n("SELECT COUNT(*) FROM boards WHERE batch=?"),
                    "boards_cut": n("SELECT COUNT(DISTINCT board) FROM scans WHERE kind='board' AND voided=0 AND batch=?"),
                    "groups": len(groups), "groups_packed": sum(g["status"] == "Packed" for g in groups),
                    "stickers": n("SELECT COUNT(*) FROM stickers WHERE batch=?"),
                    "errors": n("SELECT COUNT(*) FROM issues WHERE level='error' AND batch=?"),
                    "warnings": n("SELECT COUNT(*) FROM issues WHERE level='warn' AND batch=?")})
    return out


# ---------------------------------------------------------------- scanning

def result(level, title, messages=(), **extra):
    return {"level": level, "title": title, "messages": list(messages), "scan_id": None, "lines": [],
            "list": [], "list_title": "", "list_kind": "parts", **extra}


def add_warnings(db, scan_id, msgs):
    if scan_id and msgs:
        db.execute("UPDATE scans SET warnings=trim(coalesce(warnings,'') || ' ' || ?) WHERE id=?", (" ".join(msgs), scan_id))
        db.commit()


def missing_at(progress, station):
    return [dict(part=e["part"], name=e["name"], size=e["size"], have=e["counts"][station], need=e["need"],
                 source=e["source"]) for e in progress["parts"] if e["counts"][station] < e["need"]]


def group_line(p, station):
    return (f'{p["sku"]} · JO {p["label"]} ({p["units"]} unit{"s" * (p["units"] > 1)}'
            f'{" x pack of " + str(p["pack"]) if p.get("pack", 1) > 1 else ""}): '
            f'{p["reached"][station]} of {p["need"]} parts at {STATIONS[station]} · {p["status"]}')


def scan(db, raw, station, operator="", open_job=None, force=False):
    """open_job: the JO whose box is open at packing (scan-to-pack). force: pack a JO without its checklist."""
    if not 0 <= station < len(STATIONS):
        raise ValueError("Unknown station.")
    text = " ".join(str(raw).split())
    if not text:
        raise ValueError("Empty scan.")
    m = BOARD_LABEL.fullmatch(text)
    if m:
        return scan_board(db, str(int(m.group(1))), f"B{int(m.group(2))}", station, operator)
    jo = core.parse_jo(text)
    if jo:
        if station == PACK and len(jo[1]) == 1 and not force and db.execute(
                "SELECT 1 FROM stickers WHERE batch=? AND jo=? LIMIT 1", (jo[0], jo[1][0])).fetchone():
            return open_box(db, jo[0], jo[1][0])
        out = scan_job(db, jo, station, operator)
        out["open_job"] = None  # a packed JO closes its box
        return out
    if MATERIAL_CODE.fullmatch(text):
        return result(**daily.scan_code(db, text, operator))
    ob = core.parse_jo(open_job or "") if station == PACK else None
    if ob and len(ob[1]) == 1:
        return scan_into_box(db, text, ob[0], ob[1][0], operator)
    return scan_part(db, text, station, operator)


# ---------------------------------------------------------------- scan to pack

def box_state(db, batch, jo):
    """The packing checklist of one JO: every sticker, ticked when it was scanned at packing."""
    rows = sticker_rows(db, batch, jo=jo, via_job=False)
    items = [dict(sticker=f'{r["piece"]}/{r["pieces"]}', part=r["part"], name=r["name"], size=r["size"], board=r["board"],
                  ok=r["done"][PACK]) for r in rows]
    items.sort(key=lambda i: (i["ok"], core.part_order(i["part"])))  # still to scan first
    return {"job": f"{batch}-{jo}", "sku": rows[0]["sku"] if rows else "", "finish": rows[0]["finish"] if rows else "",
            "total": len(rows), "done": sum(i["ok"] for i in items), "items": items}


def open_box(db, batch, jo):
    box = box_state(db, batch, jo)
    key = box["job"]
    packed = db.execute("SELECT ts FROM scans WHERE kind='job' AND voided=0 AND batch=? AND job=? AND station=?",
                        (batch, key, PACK)).fetchone()
    msgs = [f"This JO was already packed at {packed[0]}."] if packed else []
    return result("warn" if packed else "ok", f"BOX OPEN: JO {key}", msgs,
                  lines=[f'{box["sku"]} · {box["finish"]}', f'Scan all {box["total"]} pieces. {box["done"]} scanned so far.'],
                  open_job=key, box=box)


def scan_into_box(db, text, batch, jo, operator):
    key = f"{batch}-{jo}"
    q = core.parse_qr(text)
    if q and not (q["batch"] == batch and jo in q["jos"]):
        out = result("error", f"WRONG BOX: this piece is for JO {q['job_key']}",
                     [f"You are packing JO {key}. Keep this piece aside; it was not counted."],
                     lines=[f'{q["name"]}, piece {q["piece"]} of {q["pieces"]}', f'{q["sku"]} · part {q["part"]} · {q["size"]}'])
    else:
        out = scan_part(db, text, PACK, operator)
    box = box_state(db, batch, jo)
    out.update(open_job=key, box=box, list=[], list_title="")
    if out.get("scan_id") and box["total"] and box["done"] >= box["total"]:
        g = db.execute("SELECT grp FROM jobs WHERE batch=? AND jo=?", (batch, jo)).fetchone()
        insert(db, station=PACK, operator=operator.strip()[:60], kind="job", batch=batch, grp=g[0] if g else None,
               job=key, raw=key, warnings="")
        out.update(level="ok" if out["level"] == "ok" else out["level"], open_job=None,
                   title=f'BOX COMPLETE: all {box["total"]} pieces of JO {key}. Pack it.' if box["total"] > 1
                   else f'BOX COMPLETE: the only piece of JO {key} is here. Pack it.')
    return out


def sticker_list(rows):
    """Rows for the 'still to do' table on the scan screen."""
    return [dict(sticker=f'{r["piece"]}/{r["pieces"]}', job=r["job"], part=r["part"], name=r["name"], size=r["size"],
                 board=r["board"], at=STATIONS[r["at"]] if r["at"] >= 0 else "Not scanned") for r in rows]


def pick_sticker(db, q, text, station):
    """The printed sticker this scan is. The same text printed twice is two pieces: take the first not yet scanned here."""
    rows = db.execute("SELECT * FROM stickers WHERE batch=? AND raw_key=? ORDER BY copy", (q["batch"], raw_key(text))).fetchall()
    if not rows:  # printed a little differently (a reprint): same JO, part and piece number
        rows = db.execute("SELECT * FROM stickers WHERE batch=? AND job=? AND part=? AND piece=? ORDER BY id",
                          (q["batch"], q["job_key"], q["part"], q["piece"])).fetchall()
    if not rows:
        return None, None
    done = {r[0] for r in db.execute(
        f"SELECT sticker FROM scans WHERE voided=0 AND kind='part' AND station=? AND sticker IN ({','.join('?' * len(rows))})",
        (station, *[r["id"] for r in rows]))}
    free = [r for r in rows if r["id"] not in done]
    pick = free[0] if free else rows[0]
    note = None
    if len(rows) > 1 and free and pick is not rows[0]:
        note = (f"This sticker was printed {len(rows)} times with the same text, so it was counted as the "
                f"{len(rows) - len(free) + 1}{'nd' if len(rows) - len(free) + 1 == 2 else 'th'} copy. "
                "If you scanned the same piece twice, press Undo.")
    return pick, note


def insert(db, **cols):
    cols.setdefault("ts", core.now())
    keys = ",".join(cols)
    try:
        with db:
            return db.execute(f"INSERT INTO scans({keys}) VALUES({','.join('?' * len(cols))})", list(cols.values())).lastrowid
    except sqlite3.IntegrityError:
        return None


def scan_board(db, batch, board, station, operator):
    if station != BEAM:
        return result("error", "NOT SAVED: board labels are scanned at the beam saw only",
                      [f"At {STATIONS[station]}, scan the part sticker (or the JO at packing)."])
    if not db.execute("SELECT 1 FROM boards WHERE batch=? AND board=?", (batch, board)).fetchone():
        return result("error", f"NOT SAVED: board {board} is not in batch {batch}",
                      ["Check the label, or import this batch's list first."])
    lines = db.execute("SELECT * FROM cut_lines WHERE batch=? AND board=? ORDER BY row_no", (batch, board)).fetchall()
    sid = insert(db, station=station, operator=operator.strip()[:60], kind="board", batch=batch, board=board,
                 raw=f"{batch}-{board}", warnings="")
    rows = [dict(part=x["part"], name=f'{x["full_name"].rpartition(" ")[0]}: {x["name"]}', size=f'{x["length"]}x{x["width"]}x{x["thick"]}',
                 have=x["makes"], need=x["makes"], source=f'JO {x["grp"]} → {x["route"] or "no route!"}') for x in lines]
    if sid is None:
        first = db.execute("SELECT ts FROM scans WHERE kind='board' AND voided=0 AND batch=? AND board=? AND station=?",
                           (batch, board, station)).fetchone()
        return result("warn", f"ALREADY SCANNED: board {board}", [f"First scan: {first[0] if first else 'just now'}. Nothing was changed."],
                      list=rows, list_title=f"On board {board}")
    msgs = [f'{x["full_name"]}: no machine route. Ask where it goes.' for x in lines if not x["route"]]
    msgs += [f'{x["full_name"]}: not in the cutlist.' for x in lines if not x["matched"]]
    parts = sum(x["makes"] for x in lines)
    printed = db.execute("SELECT COUNT(*) FROM stickers WHERE batch=? AND board=?", (batch, board)).fetchone()[0]
    return result("warn" if msgs else "ok", f"SAVED: board {board} cut", msgs, scan_id=sid, station=station,
                  lines=[f"Batch {batch} · {len(lines)} lines · {parts} parts"
                         + (f" · {printed} stickers to put on" if printed else "")], list=rows,
                  list_title=f"Cut from board {board} (send each to its first machine)")


def scan_job(db, jo, station, operator):
    batch, jos = jo
    if len(jos) != 1:
        return result("error", "NOT SAVED: scan one JO at a time", ["Scan the JO of the one bed or table being packed."])
    if station != PACK:
        return result("error", "NOT SAVED: a JO is scanned at packing only",
                      [f"At {STATIONS[station]}, scan the part sticker or board label."])
    row = db.execute("SELECT grp FROM jobs WHERE batch=? AND jo=?", (batch, jos[0])).fetchone()
    if not row:
        return result("error", f"NOT SAVED: JO {batch}-{jos[0]} is not in any imported batch list",
                      ["Check the number, or import the batch list first."])
    key = core.job_key(batch, jos)
    sid = insert(db, station=station, operator=operator.strip()[:60], kind="job", batch=batch, grp=row["grp"], job=key,
                 raw=key, warnings="")
    p = group_progress(db, batch, row["grp"])
    if sid is None:
        return result("warn", f"ALREADY SCANNED: JO {key} is already packed", ["Nothing was changed."],
                      lines=[group_line(p, SUB)])
    msgs, lst, lst_title, kind = [], [], "", "parts"
    st = sticker_rows(db, batch, jo=jos[0])
    lines = [group_line(p, SUB)]
    if st:  # this JO's own stickers: exactly which pieces never reached sub assembly
        missing = [r for r in st if not r["done"][SUB]]
        lines.insert(0, f"JO {key}: {len(st) - len(missing)} of {len(st)} stickers were scanned at sub assembly")
        if missing:
            msgs.append(f"{len(missing)} of {len(st)} pieces of this JO were not scanned at sub assembly. "
                        "Check nothing is missing from the box.")
            lst, lst_title, kind = sticker_list(missing), f"JO {key}: not scanned at sub assembly", "stickers"
    else:
        per_unit = p["need"] / p["units"] if p["units"] else 0
        if p["reached"][SUB] < round(per_unit * len(p["packed"])):
            msgs.append(f'Only {p["reached"][SUB]} of {p["need"]} parts of this group were scanned at sub assembly. '
                        "Check nothing is missing from the box.")
            lst, lst_title = missing_at(p, SUB), "Not yet scanned at sub assembly"
    if msgs:
        db.execute("UPDATE scans SET warnings=? WHERE id=?", (" ".join(msgs), sid))
        db.commit()
    return result("warn" if msgs else "ok", f"SAVED: JO {key} packed ({len(p['packed'])} of {p['units']} in this group)",
                  msgs, scan_id=sid, station=station, lines=lines, list=lst, list_title=lst_title, list_kind=kind)


def scan_part(db, text, station, operator):
    q = core.parse_qr(text)
    grp, sticker, note = None, None, None
    if q:
        gs = {r[0] for r in db.execute(
            f"SELECT grp FROM jobs WHERE batch=? AND jo IN ({','.join('?' * len(q['jos']))})", (q["batch"], *q["jos"]))}
        grp = gs.pop() if len(gs) == 1 else None
        sticker, note = pick_sticker(db, q, text, station)
    r = core.record_scan(db, text, station, operator, check_earlier=grp is None and sticker is None,
                         sticker=sticker["id"] if sticker else None)
    base = {k: r.get(k) for k in ("level", "title", "messages", "scan_id", "raw")}
    out = result(base["level"], base["title"], base["messages"], scan_id=base["scan_id"], station=station)
    if base.get("raw"):
        out["raw"] = base["raw"]
    if not q:
        return out
    p = r["piece"]
    out["lines"] = [f'{p["name"]}, piece {p["piece"]} of {p["pieces"]}',
                    f'{p["sku"]} · JO {p["job"]} {p["finish"]} · part {p["part"]} · {p["size"]}'
                    + (f' · route {p["route"]}' if p["route"] else "")]
    if sticker:
        return sticker_scan(db, out, r, sticker, note, station)
    if r["scan_id"] and db.execute("SELECT 1 FROM stickers WHERE batch=? LIMIT 1", (q["batch"],)).fetchone():
        msg = f"This sticker is not in the printed sticker sheet of batch {q['batch']}. Printed by hand?"
        out["messages"].append(msg)
        out["level"], out["title"] = "warn", "SAVED, but check this"
        add_warnings(db, r["scan_id"], [msg])
    if grp is None:
        imported = db.execute("SELECT 1 FROM batches WHERE batch=?", (q["batch"],)).fetchone()
        if imported and r["scan_id"]:
            out["messages"].append(f'JO {p["job"]} is not in the batch {q["batch"]} list.')
        by_part = defaultdict(lambda: dict(have=0, need=0))
        for piece in r["missing"]:
            e = by_part[piece["part"]]
            e.update(part=piece["part"], name=piece.get("name", ""), size=piece.get("size", ""), source="")
            e["need"] += 1
        out["list"] = list(by_part.values())
        out["list_title"] = f"Still to reach {STATIONS[station]} for this unit"
        out["lines"].append(f'This unit: {r["totals"]["reached"][station]} of {r["totals"]["total"]} pieces at {STATIONS[station]}')
        return out

    db.execute("UPDATE scans SET grp=? WHERE kind='part' AND batch=? AND job=? AND grp IS NULL", (grp, q["batch"], q["job_key"]))
    db.commit()
    prog = group_progress(db, q["batch"], grp)
    if r["scan_id"]:
        extra = []
        if p["sku_key"] != prog["sku_key"]:
            extra.append(f'JO {prog["label"]} is {prog["sku"]} in the batch list, but this sticker is {p["sku"]}.')
        e = next((x for x in prog["parts"] if x["part"] == p["part"]), None)
        if e:
            if e["counts"][station] > e["need"]:
                extra.append(f'{e["counts"][station]} pieces of part {p["part"]} scanned here, only {e["need"]} needed. '
                             "Duplicate sticker?")
            earlier = [STATIONS[s] for s in range(station) if s_in_use(db, q["batch"], s)
                       and e["counts"][s] < e["counts"][station] and not (s == BEAM and e["source"] != "Beam saw")]
            if earlier:
                extra.append("Fewer of this part were scanned at: " + ", ".join(earlier) + ". A scan was missed?")
        if extra:
            out["messages"] += extra
            out["level"], out["title"] = "warn", "SAVED, but check this"
            db.execute("UPDATE scans SET warnings=trim(coalesce(warnings,'') || ' ' || ?) WHERE id=?", (" ".join(extra), r["scan_id"]))
            db.commit()
    out["lines"].append(group_line(prog, station))
    out["list"] = missing_at(prog, station)
    out["list_title"] = f"Still to reach {STATIONS[station]} for JO {prog['label']}"
    return out


def sticker_scan(db, out, r, sticker, note, station):
    """Result of a scan that matched a printed sticker: exact pieces done and pending for its JO."""
    batch = sticker["batch"]
    if r["scan_id"] and sticker["grp"]:
        db.execute("UPDATE scans SET grp=? WHERE id=?", (sticker["grp"], r["scan_id"]))
        db.commit()
    if sticker["jo"] is not None:
        rows = sticker_rows(db, batch, jo=sticker["jo"])
    else:
        rows = [x for x in sticker_rows(db, batch) if x["job"] == sticker["job"]]
    me = next((x for x in rows if x["id"] == sticker["id"]), None)
    extra = [note] if note and r["scan_id"] else []
    if r["scan_id"] and me:
        earlier = [STATIONS[s] for s in range(station) if not me["done"][s] and s_in_use(db, batch, s)]
        if earlier:
            extra.append("This piece was not scanned at: " + ", ".join(earlier) + ". A scan was missed?")
        g = db.execute("SELECT sku_key, sku, label FROM jo_groups WHERE batch=? AND grp=?", (batch, sticker["grp"])).fetchone()
        if g and sticker["sku_key"] != g["sku_key"]:
            extra.append(f'JO {g["label"]} is {g["sku"]} in the batch list, but this sticker is {sticker["sku"]}.')
    if extra:
        out["messages"] += extra
        out["level"], out["title"] = "warn", "SAVED, but check this"
        add_warnings(db, r["scan_id"], extra)
    here = sum(x["done"][station] for x in rows)
    out["lines"].append(f'Sticker {sticker["piece"]}/{sticker["pieces"]} · board {sticker["board"] or "?"}'
                        f' · Print sheet row {sticker["row_no"]}')
    out["lines"].append(f'JO {sticker["job"]}: {here} of {len(rows)} pieces scanned at {STATIONS[station]}')
    if sticker["grp"]:
        prog = group_progress(db, batch, sticker["grp"])
        if prog:
            out["lines"].append(group_line(prog, station))
    pending = [x for x in rows if not x["done"][station]]
    out.update(list=sticker_list(pending), list_kind="stickers",
               list_title=f'JO {sticker["job"]}: still to scan at {STATIONS[station]}')
    if r["scan_id"] and not pending and out["level"] == "ok":
        out["title"] = f'SAVED: all {len(rows)} pieces of JO {sticker["job"]} are at {STATIONS[station]}'
    return out


def recent(db, limit=12):
    """The latest scans on any device, newest first (daily list ticks included)."""
    out = []
    for s in db.execute("SELECT * FROM scans ORDER BY id DESC LIMIT ?", (limit,)):
        if s["kind"] == "board":
            what = f'Board {s["batch"]}-{s["board"]} cut'
        elif s["kind"] == "job":
            what = f'JO {s["job"]} packed'
        else:
            what = f'{s["name"] or s["part"]} {s["piece"]}/{s["pieces"]} · JO {s["job"]} · {s["sku"]}'
        out.append(dict(ts=s["ts"], station=STATIONS[s["station"]], what=what, operator=s["operator"] or "",
                        warn=bool((s["warnings"] or "").strip()), undone=bool(s["voided"])))
    out += daily.recent(db, limit)
    out.sort(key=lambda x: x["ts"], reverse=True)
    return out[:limit]


def s_in_use(db, batch, station):
    """Only warn about a skipped station if that station is being scanned for this batch at all."""
    return db.execute("SELECT 1 FROM scans WHERE voided=0 AND batch=? AND station=? LIMIT 1", (batch, station)).fetchone() is not None
