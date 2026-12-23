"""Wood shop tracker.

  python server.py --import-cutlist "path\\to\\Universal Cutlist SW .xlsx"   load or refresh the cutlist
  python server.py --import-batch "path\\to\\Batch 496 S.xlsx"               load a batch list or a SW Auto Expander file
  python server.py --import-daily "path\\to\\SC list.xlsx"                   load a daily cut list (SC sheets)
  python server.py                                                       run on this PC only
  python server.py --lan                                                 let other devices on the network use it
"""
import argparse
import csv
import io
import json
import shutil
import socket
import zipfile
from contextlib import closing
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

import batches
import daily
import tracker_core as core

HERE = Path(__file__).resolve().parent
MAX_UPLOAD = 25 * 1024 * 1024
# A ready-loaded database (cutlist + batches 496 and 503) shipped with the repo. On a fresh clone it is copied to
# tracker.db on the first run, so the tracker works with no import step. tracker.db itself is never committed.
STARTER_DB = HERE / "data" / "tracker-starter.db"


def csv_safe(value):
    """Stop Excel from running scanned or imported text as a formula."""
    text = "" if value is None else str(value)
    return "'" + text if text[:1] in "=+-@" else text


def csv_reply(rows, name):
    out = io.StringIO()
    w = csv.writer(out)
    for r in rows:
        w.writerow([csv_safe(x) for x in r])
    return out.getvalue().encode("utf-8-sig"), name


def as_int(text, default=0):
    try:
        return int(text)
    except (TypeError, ValueError):
        return default


class Handler(BaseHTTPRequestHandler):
    db_path = str(HERE / "tracker.db")

    def log_message(self, *args):
        pass

    def reply(self, body, status=200, kind="application/json; charset=utf-8", headers=()):
        data = body if isinstance(body, bytes) else json.dumps(body).encode("utf-8")
        self.send_response(status)
        for k, v in (("Content-Type", kind), ("Content-Length", len(data)), ("Cache-Control", "no-store"),
                     ("X-Content-Type-Options", "nosniff"), *headers):
            self.send_header(k, str(v))
        self.end_headers()
        self.wfile.write(data)

    def reply_csv(self, data, name):
        self.reply(data, kind="text/csv; charset=utf-8", headers=[("Content-Disposition", f'attachment; filename="{name}"')])

    def do_GET(self):
        url = urlparse(self.path)
        query = {k: v[0] for k, v in parse_qs(url.query).items()}
        if url.path == "/":
            return self.reply((HERE / "index.html").read_bytes(), kind="text/html; charset=utf-8",
                              headers=[("Content-Security-Policy", "default-src 'self'; style-src 'self' 'unsafe-inline'; "
                                        "script-src 'self' 'unsafe-inline'; frame-ancestors 'none'")])
        with closing(batches.connect(self.db_path)) as db:
            batch = query.get("batch", "")
            if url.path == "/api/info":
                return self.reply({"stations": core.STATIONS,
                                   "parts": db.execute("SELECT COUNT(*) FROM parts").fetchone()[0],
                                   "batches": [b[0] for b in db.execute("SELECT batch FROM batches ORDER BY CAST(batch AS INTEGER) DESC")],
                                   "daily_lists": db.execute("SELECT COUNT(*) FROM daily_lists WHERE hidden=0").fetchone()[0]})
            if url.path == "/api/batches":
                return self.reply(batches.list_batches(db))
            if url.path == "/api/batch":
                b = batches.batch_overview(db, batch)
                return self.reply(b) if b else self.reply({"error": "No such batch"}, 404)
            if url.path == "/api/group":
                g = batches.group_progress(db, batch, query.get("grp", ""))
                return self.reply(g) if g else self.reply({"error": "No such JO group"}, 404)
            if url.path == "/api/stickers":
                return self.reply(batches.sticker_rows(db, batch))
            if url.path == "/api/box":
                jo = core.parse_jo(query.get("job", ""))
                if not jo or len(jo[1]) != 1:
                    return self.reply({"error": "Give one JO, like 503-15"}, 400)
                return self.reply(batches.box_state(db, jo[0], jo[1][0]))
            if url.path == "/api/recent":
                return self.reply(batches.recent(db, min(as_int(query.get("limit"), 12), 100)))
            if url.path == "/api/units":
                return self.reply(core.list_units(db))
            if url.path == "/api/unit":
                return self.reply(core.unit_pieces(db, query.get("sku_key", ""), query.get("job", "")))
            if url.path == "/api/daily":
                return self.reply(daily.list_lists(db))
            if url.path == "/api/daily/items":
                return self.reply(daily.list_items(db, as_int(query.get("list"))))
            if url.path.endswith(".csv"):
                return self.csv(db, url.path, batch, query)
        self.reply({"error": "Not found"}, 404)

    def csv(self, db, path, batch, query):
        if path == "/api/batch.csv":
            rows = [["JO group", "Product", "JOs", "Pack of", "Status", "Part", "Name", "Size", "Comes from", "Need",
                     *core.STATIONS, "JOs packed"]]
            for g in db.execute("SELECT grp FROM jo_groups WHERE batch=?", (batch,)).fetchall():
                p = batches.group_progress(db, batch, g[0])
                for e in p["parts"]:
                    rows.append([p["label"], p["sku"], p["units"], p["pack"], p["status"], e["part"], e["name"], e["size"],
                                 e["source"], e["need"], *e["counts"], " ".join(p["packed"])])
            return self.reply_csv(*csv_reply(rows, f"batch-{batch}-progress.csv"))
        if path == "/api/stickers.csv":
            # Every printed sticker and where it has got to: the tally the paper sheet cannot give.
            only = query.get("only", "")
            rows = [["Print sheet row", "Board", "JO", "Product", "Finish", "Part", "Name", "Sticker", "Size", "Route",
                     *core.STATIONS, "Now at", "Last scan"]]
            for s in batches.sticker_rows(db, batch):
                if only == "pending" and all(s["done"]):
                    continue
                rows.append([s["row"], s["board"], s["job"], s["sku"], s["finish"], s["part"], s["name"],
                             f'{s["piece"]}/{s["pieces"]}', s["size"], s["route"], *("yes" if d else "" for d in s["done"]),
                             core.STATIONS[s["at"]] if s["at"] >= 0 else "Not scanned", s["last"]])
            return self.reply_csv(*csv_reply(rows, f"batch-{batch}-stickers{'-pending' if only == 'pending' else ''}.csv"))
        if path == "/api/issues.csv":
            rows = [["Level", "Tab", "Row", "Check", "Message"]]
            rows += [[r["level"], r["tab"], r["row_no"], r["code"], r["message"]] for r in db.execute(
                "SELECT * FROM issues WHERE batch=? ORDER BY CASE level WHEN 'error' THEN 0 WHEN 'warn' THEN 1 ELSE 2 END, id", (batch,))]
            return self.reply_csv(*csv_reply(rows, f"batch-{batch}-checks.csv"))
        if path == "/api/boards.csv":
            # One line per board: feed it to the label printer to make the board QR labels.
            rows = [["Label (put this in the QR)", "Board", "Material", "Size", "Parts", "What is cut from it"]]
            for b in (batches.batch_overview(db, batch) or {}).get("boards", []):
                rows.append([f'{batch}-{b["board"]}', b["board"], b["material"], f'{b["length"]}x{b["width"]}x{b["thick"]}',
                             sum(x["qty"] for x in b["lines"]),
                             "; ".join(f'{x["qty"]} x {x["part"]} {x["name"]} (JO {x["grp"]})' for x in b["lines"] if x["qty"])])
            return self.reply_csv(*csv_reply(rows, f"batch-{batch}-board-labels.csv"))
        if path == "/api/daily.csv":
            rows = [["Tab", "Row", "Material", "Description", "L", "W", "T", "Qty", "Done", "Finish", "Line", "FG date"]]
            rows += [[i["tab"], i["row_no"], i["code"], i["description"], i["length"], i["width"], i["thick"], i["qty_text"],
                      i["done"], i["finish"], i["line"], i["fg_date"]] for i in daily.list_items(db, as_int(query.get("list")))]
            return self.reply_csv(*csv_reply(rows, f"daily-list-{as_int(query.get('list'))}.csv"))
        if path == "/api/export.csv":
            rows = [["Product", "Job", "Finish", "Part", "Name", "Piece", "Size", "Route", "Now at", "Last scan"]]
            for u in core.list_units(db):
                for p in core.unit_pieces(db, u["sku_key"], u["job"]):
                    rows.append([u["sku"], u["job"], u["finish"], p["part"], p["name"], f'{p["piece"]} of {p["pieces"]}',
                                 p["size"], p["route"], core.STATIONS[p["at"]] if p["at"] >= 0 else "Not scanned", p["ts"]])
            return self.reply_csv(*csv_reply(rows, "tracker.csv"))
        return self.reply({"error": "Not found"}, 404)

    def do_POST(self):
        # Only JSON or a raw file upload is accepted: a plain web form from another site cannot send either.
        kind = self.headers.get_content_type()
        try:
            size = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            return self.reply({"error": "Bad request"}, 400)
        path = urlparse(self.path).path
        if path in ("/api/import-batch", "/api/daily/import"):
            if kind != "application/octet-stream" or not 0 < size <= MAX_UPLOAD:
                return self.reply({"error": "Send the .xlsx file (at most 25 MB)."}, 400)
            data = self.rfile.read(size)
            name = parse_qs(urlparse(self.path).query).get("name", ["upload.xlsx"])[0][:200]
            try:
                with closing(batches.connect(self.db_path)) as db:
                    if path == "/api/import-batch":
                        return self.reply(batches.import_batch(db, io.BytesIO(data), name))
                    return self.reply(daily.import_list(db, io.BytesIO(data), name))
            except (ValueError, KeyError, IndexError, zipfile.BadZipFile) as e:
                msg = str(e) if isinstance(e, ValueError) else "This is not a readable .xlsx file."
                return self.reply({"error": msg}, 400)
        try:
            if kind != "application/json" or not 0 < size <= 10_000:
                return self.reply({"error": "Bad request"}, 400)
            data = json.loads(self.rfile.read(size))
            with closing(batches.connect(self.db_path)) as db:
                if path == "/api/scan":
                    return self.reply(batches.scan(db, str(data["qr"]), int(data["station"]), str(data.get("operator", "")),
                                                   open_job=str(data.get("open_job") or "") or None, force=bool(data.get("force"))))
                if path == "/api/undo":
                    return self.reply({"undone": core.undo_scan(db, int(data["scan_id"]))})
                if path == "/api/daily/tick":
                    delta = int(data["delta"])
                    if delta not in (-1, 1):
                        raise ValueError("delta")
                    return self.reply(daily.tick(db, int(data["item"]), delta, str(data.get("operator", "")),
                                                 "undo" if data.get("undo") else "tap"))
                if path == "/api/daily/hide":
                    return self.reply({"done": daily.hide_list(db, int(data["list"]), bool(data.get("hidden", True)))})
            self.reply({"error": "Not found"}, 404)
        except (KeyError, TypeError, ValueError):
            self.reply({"error": "Bad request"}, 400)


def main():
    a = argparse.ArgumentParser(description="Wood shop tracker")
    a.add_argument("--import-cutlist", metavar="XLSX")
    a.add_argument("--import-batch", metavar="XLSX")
    a.add_argument("--import-daily", metavar="XLSX")
    a.add_argument("--db", default=Handler.db_path)
    a.add_argument("--port", type=int, default=8080)
    a.add_argument("--lan", action="store_true", help="allow other devices on the network (there is no login)")
    args = a.parse_args()
    if not Path(args.db).exists() and Path(args.db).resolve() == Path(Handler.db_path).resolve() and STARTER_DB.exists():
        shutil.copyfile(STARTER_DB, args.db)
        print(f"First run: copied the ready-loaded database from {STARTER_DB.relative_to(HERE)}", flush=True)
    if args.import_cutlist or args.import_batch or args.import_daily:
        with closing(batches.connect(args.db)) as db:
            if args.import_cutlist:
                for k, v in core.import_cutlist(db, args.import_cutlist).items():
                    print(f"{k.replace('_', ' ')}: {v}")
            if args.import_batch:
                for k, v in batches.import_batch(db, args.import_batch, Path(args.import_batch).name).items():
                    print(f"{k.replace('_', ' ')}: {v}")
            if args.import_daily:
                for k, v in daily.import_list(db, args.import_daily, Path(args.import_daily).name).items():
                    print(f"{k.replace('_', ' ')}: {v}")
        return
    Handler.db_path = args.db
    with closing(batches.connect(args.db)) as db:
        db.execute("PRAGMA journal_mode=WAL")
    server = ThreadingHTTPServer(("0.0.0.0" if args.lan else "127.0.0.1", args.port), Handler)
    print(f"Tracker is running. Open http://localhost:{args.port}  (close this window to stop it)", flush=True)
    if args.lan:
        print(f"Other devices: http://{socket.gethostbyname(socket.gethostname())}:{args.port}", flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
