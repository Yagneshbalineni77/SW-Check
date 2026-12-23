"""Daily cut lists: the printed SC sheets (material code, description, L, W, T, qty, finish, line, FG date).

Today these are printed and ticked with a pen. Here every row has a "done" count: tap + / - on the screen,
or scan the material code. Every change is logged, so the count has a history.
"""
import math
import re
from datetime import date, timedelta

import tracker_core as core

SCHEMA = """
CREATE TABLE IF NOT EXISTS daily_lists(id INTEGER PRIMARY KEY, name TEXT, source TEXT, imported TEXT,
  hidden INTEGER DEFAULT 0);
CREATE TABLE IF NOT EXISTS daily_items(id INTEGER PRIMARY KEY, list_id INTEGER, tab TEXT, row_no INTEGER, code TEXT,
  description TEXT, length TEXT, width TEXT, thick TEXT, qty REAL, qty_text TEXT, finish TEXT, line TEXT,
  fg_date TEXT, done INTEGER DEFAULT 0);
CREATE INDEX IF NOT EXISTS daily_items_by_list ON daily_items(list_id);
CREATE INDEX IF NOT EXISTS daily_items_by_code ON daily_items(code);
CREATE TABLE IF NOT EXISTS daily_log(id INTEGER PRIMARY KEY, item_id INTEGER, ts TEXT, delta INTEGER,
  operator TEXT, how TEXT);
"""

CODE_TITLES = {"0", "material", "material code", "material no", "material no.", "code", "sap code", "item code"}
SIZE_TITLES = {"length": {"l", "length", "l(mm)", "l (mm)", "length(mm)", "length (mm)"},
               "width": {"w", "width", "w(mm)", "w (mm)", "width(mm)", "width (mm)"},
               "thick": {"t", "thk", "thickness", "t(mm)", "t (mm)", "thickness(mm)", "thickness (mm)"}}


def col_number(col):
    n = 0
    for ch in col:
        n = n * 26 + ord(ch) - 64
    return n


def find_columns(row):
    """Map a header row to fields. None when this row is not a header."""
    titles = {c: " ".join(t.lower().split()) for c, t in row.items()}
    order = sorted(titles, key=col_number)

    def first(test):
        return next((c for c in order if test(titles[c])), None)
    desc = first(lambda t: "description" in t)
    qty = first(lambda t: t in ("qty", "qty.", "quantity") or t.startswith("qty"))
    if not desc or not qty:
        return None
    cols = {"description": desc, "qty": qty,
            "code": first(lambda t: t in CODE_TITLES),
            "finish": first(lambda t: t.startswith("finish")),
            "line": first(lambda t: t == "line"),
            "fg_date": first(lambda t: "date" in t and not t.startswith(("line", "identification")))}
    for field, names in SIZE_TITLES.items():
        cols[field] = first(lambda t, names=names: t in names)
    if not cols["code"]:  # the code column is usually just left of the description, with a blank or "0" title
        left = [c for c in order if col_number(c) == col_number(desc) - 1]
        cols["code"] = left[0] if left else None
    return cols


def as_date(text):
    """Excel stores dates as day numbers; show them as 25.12.2026."""
    try:
        n = float(text)
    except ValueError:
        return text
    if 30000 < n < 80000:
        return (date(1899, 12, 30) + timedelta(days=int(n))).strftime("%d.%m.%Y")
    return text


def need(qty):
    return max(1, math.ceil(qty - 1e-9))


def import_list(db, xlsx, source=""):
    items = []
    for tab in core.sheet_names(xlsx):
        rows = list(core.read_rows(xlsx, tab))
        start = next((i for i, (_, r) in enumerate(rows[:15]) if find_columns(r)), None)
        if start is None:
            continue
        cols = find_columns(rows[start][1])
        for row_no, r in rows[start + 1:]:
            if find_columns(r):  # the header repeated on a later page
                continue

            def g(k):
                return r.get(cols[k], "") if cols.get(k) else ""
            desc, qty_text = g("description"), core.clean_number(g("qty"))
            try:
                qty = float(qty_text)
            except ValueError:
                continue
            if not desc or qty <= 0:
                continue
            items.append((tab, row_no, core.clean_number(g("code")), desc, *(core.clean_number(g(k)) for k in ("length", "width", "thick")),
                          qty, qty_text, g("finish"), g("line"), as_date(g("fg_date"))))
    if not items:
        raise ValueError('No rows were found. The list needs a header row with "Material description" and "Qty" columns.')
    name = re.sub(r"\.xlsx?$", "", source or "Daily list", flags=re.I)
    with db:
        lid = db.execute("INSERT INTO daily_lists(name, source, imported) VALUES(?,?,?)", (name, source, core.now())).lastrowid
        db.executemany("INSERT INTO daily_items(list_id, tab, row_no, code, description, length, width, thick, qty, qty_text,"
                       " finish, line, fg_date) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)", [(lid, *i) for i in items])
    return {"list": lid, "name": name, "rows": len(items), "lines": sorted({i[10] for i in items if i[10]}),
            "dates": sorted({i[11] for i in items if i[11]})}


def item_dict(r):
    d = dict(r)
    d["need"] = need(r["qty"])
    d["complete"] = r["done"] >= d["need"]
    return d


def list_lists(db, include_hidden=False):
    out = []
    for lst in db.execute("SELECT * FROM daily_lists" + ("" if include_hidden else " WHERE hidden=0") + " ORDER BY id DESC"):
        items = [item_dict(r) for r in db.execute("SELECT * FROM daily_items WHERE list_id=?", (lst["id"],))]
        lines = {}
        for i in items:
            e = lines.setdefault(i["line"] or "-", {"line": i["line"] or "-", "rows": 0, "rows_done": 0, "need": 0, "done": 0})
            e["rows"] += 1
            e["rows_done"] += i["complete"]
            e["need"] += i["need"]
            e["done"] += min(i["done"], i["need"])
        out.append({**dict(lst), "rows": len(items), "rows_done": sum(i["complete"] for i in items),
                    "need": sum(i["need"] for i in items), "done": sum(min(i["done"], i["need"]) for i in items),
                    "dates": sorted({i["fg_date"] for i in items if i["fg_date"]}),
                    "lines": sorted(lines.values(), key=lambda e: core.part_order(e["line"]))})
    return out


def list_items(db, list_id):
    return [item_dict(r) for r in db.execute("SELECT * FROM daily_items WHERE list_id=? ORDER BY tab, row_no", (list_id,))]


def tick(db, item_id, delta, operator="", how="tap"):
    """Add or take away done pieces. The count stays between 0 and what the list asks for."""
    r = db.execute("SELECT * FROM daily_items WHERE id=?", (item_id,)).fetchone()
    if not r:
        raise ValueError("No such row.")
    new = max(0, min(r["done"] + int(delta), need(r["qty"])))
    if new != r["done"]:
        with db:
            db.execute("UPDATE daily_items SET done=? WHERE id=?", (new, item_id))
            db.execute("INSERT INTO daily_log(item_id, ts, delta, operator, how) VALUES(?,?,?,?,?)",
                       (item_id, core.now(), new - r["done"], operator.strip()[:60], how))
    return item_dict(db.execute("SELECT * FROM daily_items WHERE id=?", (item_id,)).fetchone())


def hide_list(db, list_id, hidden=True):
    with db:
        return db.execute("UPDATE daily_lists SET hidden=? WHERE id=?", (int(hidden), list_id)).rowcount == 1


def scan_code(db, code, operator=""):
    """A scanned material code adds one piece to the first open row with that code (oldest list first)."""
    rows = db.execute("SELECT i.* FROM daily_items i JOIN daily_lists l ON l.id=i.list_id WHERE l.hidden=0 AND i.code=?"
                      " ORDER BY l.id, i.row_no", (code,)).fetchall()
    if not rows:
        return dict(level="error", title=f"NOT SAVED: material {code} is not in any open daily list",
                    messages=["Check the code, or load today's list first (Daily lists tab)."])
    open_ = [r for r in rows if r["done"] < need(r["qty"])]
    if not open_:
        r = rows[-1]
        return dict(level="warn", title="ALREADY COMPLETE", lines=[r["description"]],
                    messages=[f'All {need(r["qty"])} were already counted. Nothing was changed.'])
    i = tick(db, open_[0]["id"], 1, operator, how="scan")
    return dict(level="ok", title=f'SAVED: {i["done"]} of {i["need"]} done',
                lines=[i["description"], f'{i["length"]}x{i["width"]}x{i["thick"]} · {i["finish"]} · line {i["line"]} · FG {i["fg_date"]}'],
                undo_item=i["id"])


def recent(db, limit=12):
    return [dict(ts=r["ts"], station=f'Daily list · line {r["line"] or "-"}',
                 what=f'{"+" if r["delta"] > 0 else ""}{r["delta"]} {r["description"]}', operator=r["operator"] or "",
                 warn=False, undone=False)
            for r in db.execute("SELECT g.*, i.description, i.line FROM daily_log g JOIN daily_items i ON i.id=g.item_id"
                                " ORDER BY g.id DESC LIMIT ?", (limit,))]
