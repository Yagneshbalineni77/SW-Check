"""Run: python -m unittest -v   (uses a temporary database, never tracker.db)"""
import io
import json
import os
import tempfile
import threading
import unittest
import urllib.error
import urllib.request
import zipfile
from contextlib import closing
from http.server import ThreadingHTTPServer
from xml.sax.saxutils import escape

import batches
import server
import tracker_core as core

# Text read from the QR codes in the shop floor photos.
HEAD = "Tierra Stg Queen Bed_R1 6-10A: | (1/1) 501-08 CB Head Board | 1585*395*25 | K SA"
BACK = "Tierra NS Queen Bed_R0 7-8: | (1/3) 502-01 HB Back support | 555*38*38 | SA"
INFILL_1 = "Oaken (Santi) Stg King Bed_R1 7-7H: | (1/2) 502-09 CB HB INFILL | 541*612*16 | R SA"
INFILL_2 = "Oaken (Santi) Stg King Bed_R1 7-7H: | (2/2) 502-07 HB HB INFILL | 541*612*16 | R SA"
SHELF_1 = "Faylen (cortado) Coffee Table_R3 1-1BA: | (1/2) 502-17 CB BOTTOM SHELF SIDE | 946*40*16 | SA"
SHELF_2 = SHELF_1.replace("(1/2)", "(2/2)")
BEAM, QC, SUB, PACK = range(4)


def add_part(db, sku, part, name, size, qty, tracked=1):
    db.execute("INSERT INTO parts VALUES(?,?,?,?,?,?,?,?,?,?,?)",
               (core.sku_key(sku), part, sku, name, *size.split("*"), qty, "Board", "K", tracked))
    db.commit()


def make_xlsx(sheets):
    """A real .xlsx (shared strings, like Google Sheets exports) built from {tab: [[cell, ...], ...]}."""
    strings, buf = [], io.BytesIO()

    def col(i):
        s = ""
        while True:
            s, i = chr(65 + i % 26) + s, i // 26 - 1
            if i < 0:
                return s
    with zipfile.ZipFile(buf, "w") as z:
        tabs, rels = [], []
        for n, (name, rows) in enumerate(sheets.items(), 1):
            tabs.append(f'<sheet name="{escape(name)}" sheetId="{n}" r:id="rId{n}"/>')
            rels.append(f'<Relationship Id="rId{n}" Type="worksheet" Target="worksheets/sheet{n}.xml"/>')
            xml = []
            for r, row in enumerate(rows, 1):
                cells = []
                for c, v in enumerate(row):
                    if v is None or v == "":
                        continue
                    if isinstance(v, (int, float)):
                        cells.append(f'<c r="{col(c)}{r}"><v>{v}</v></c>')
                    else:
                        strings.append(v)
                        cells.append(f'<c r="{col(c)}{r}" t="s"><v>{len(strings) - 1}</v></c>')
                xml.append(f'<row r="{r}">{"".join(cells)}</row>')
            z.writestr(f"xl/worksheets/sheet{n}.xml", f'<worksheet><sheetData>{"".join(xml)}</sheetData></worksheet>')
        z.writestr("xl/workbook.xml", f'<workbook><sheets>{"".join(tabs)}</sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", f'<Relationships>{"".join(rels)}</Relationships>')
        z.writestr("xl/sharedStrings.xml", "<sst>" + "".join(f"<si><t>{escape(s)}</t></si>" for s in strings) + "</sst>")
    return buf.getvalue()


TIERRA, ORVANE, OAKEN, CHAIR = ("Tierra Stg King Bed_R1", "Orvane (Alphard) SS QueeN Bed_R1",
                                "Oaken (Santi) NS King Bed_R1", "Unis (Cobbler) Dc-R5")
BEAM_HEAD = ["Group No", "Board No", "JO", "Component No", "Component Name", "Component complete name",
             "L", "W", "T", "Qty", "Board Width", "BW", "P1", "P2", "P3", "P4"]
HF_HEAD = ["Group No", "Board No", "JO", "Raw Material", "Component complete name", "L", "Thickness", "Total Width",
           "W", "T", "Number of Pieces", "Remaining Space", "Utilization %", "Remarks"]


def batch_file(number="900"):
    def renumber(rows):
        return [[v.replace("900", number) if isinstance(v, str) else v for v in row] for row in rows]
    beam, hf = batch_rows()
    return make_xlsx({"Beam Saw": renumber(beam), "HF": renumber(hf)})


def batch_rows():
    beam = [["Batch-900 S"], BEAM_HEAD,
            ["G1", "B1", "900-1 & 2", "10A", "Head Board", f"{TIERRA} 6-10A", 1890, 395, 25, 2.0, 1195, 1200, "K", "SA"],
            ["G1", "B1", "900-1 & 2", "11A", "Foot Board", f"{TIERRA} 7-11A", 1890, 395, 25, 2.0, 1195, 1200, "K", "SA"],
            ["G1", "B2", "900-1 & 2", "5A", "Side Panel", f"{TIERRA} 5-5A", 1984, 390, 25, 4.0, 1180, 1185, "K", "SA"],
            ["G2", "B3", "900-3", "7D", "HB DIVIDER RH", f"{ORVANE} 7-7D", 240, 352, 25, 1.0, 352, 357, "R", "H.R CU", "SA"],
            ["G3", "B4", "900-4", "6C", "FOOT BOARD PANEL", f"{OAKEN}-Sheesham Wood 6-6C", 1745, 145, 36, 1.0, 300, 305],
            ["G3", "B4", "900-4", "9Z", "Mystery", f"{OAKEN}-Sheesham Wood 9-9Z", 100, 50, 36, 1.0, 300, 305, "R", "SA"],
            ["G4", "B5", "900-5", "3", "BACK LEG-LHS", f"{CHAIR} 3-3", 935, 1220, 25, 1.0, 1220, 1225, "BAND SAW", "BACCI/SA"],
            ["G5", "B6", "900-7", "6A", "FB LEG", f"{ORVANE} 6-6A", 395, 90, 50, 1.0, 90, 95, "M", "SA"],
            ["", "", "", "", "", "", "", "", "", "", "", 5]]
    hf = [["Batch -900 S"], HF_HEAD,
          ["G1", "B1", "900-1 & 2", "Sheesham 7 x 1.5", "names", 2020, 25, 1195, 1200, 27, 4.0, 30, 97.6, "Excellent"],
          ["G1", "B2", "900-1 & 2", "Sheesham 7 x 1.5", "names", 2020, 25, 1180, 1185, 27, 4.0, 45, 96.3, "Excellent"],
          ["G2", "B3", "900-3", "Sheesham 1.5 x 1.5", "names", 400, 25, 352, 357, 27, 1.0, 0, 50, "Average"],
          ["G3", "B4", "900-4", "Sheesham 6.5 x 2", "names", 1900, 36, 300, 305, 38, 2.0, 0, 50, "Average"],
          ["G4", "B5", "900-5", "Sheesham 3.5 x 1.5", "names", 985, 25, 1220, 1225, 27, 1.0, 5, 99.6, "Excellent"],
          ["G5", "B6", "900-7", "Sheesham 2 x 2", "names", 528, 50, 90, 95, 52, 1.0, 0, 10, "Low"],
          [], ["Lapping"],
          ["L1", "900-4", "2 X 1.5", "", "", f"{ORVANE} 6-6A", "", "", "395X90X25=2", "395X90X50=1", "", "", "", "", 1.0],
          ["L2", "900-1,3", "2 X 1.5", "", "", f"{TIERRA} 1-1A\n{ORVANE} 7-7E", "", "", "970X60X20=8", "970X60X40=4", "", "", "", "", 4.0]]
    return beam, hf


class Base(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.TemporaryDirectory()
        self.path = os.path.join(self.dir.name, "t.db")
        self.db = batches.connect(self.path)
        add_part(self.db, "Faylen (cortado) Coffee Table_R3", "1-1BA", "BOTTOM SHELF SIDE", "946*40*16", 2)
        add_part(self.db, "Faylen (cortado) Coffee Table_R3", "1-1AA", "TOP SHELF SIDE", "1000*40*16", 1)
        add_part(self.db, "Faylen (cortado) Coffee Table_R3", "9-9", "Screw box", "1*1*1", 1, tracked=0)

    def tearDown(self):
        self.db.close()
        self.dir.cleanup()


class BatchBase(Base):
    def setUp(self):
        super().setUp()
        for sku, part, name, size, qty in (
                (TIERRA, "6-10A", "Head Board", "1890*395*25", 1), (TIERRA, "7-11A", "Foot Board", "1890*395*25", 1),
                (TIERRA, "5-5A", "Side Panel", "1984*390*25", 2), (TIERRA, "1-1A", "Short Rail", "970*60*40", 2),
                (ORVANE, "7-7D", "HB DIVIDER RH", "240*172*25", 1), (ORVANE, "7-7E", "HB DIVIDER LH", "240*172*25", 1),
                (ORVANE, "6-6A", "FB LEG", "395*90*50", 1), (OAKEN, "6-6C", "FOOT BOARD PANEL", "1745*145*36", 1),
                (OAKEN + "-Veneer", "6-6C", "FOOT BOARD PANEL", "1745*145*36", 1),
                (CHAIR, "3-3", "BACK LEG-LHS", "935*1220*25", 1)):
            add_part(self.db, sku, part, name, size, qty)

    def load(self, data=None):
        return batches.import_batch(self.db, io.BytesIO(data or batch_file()), "test.xlsx")

    def scan(self, text, station):
        return batches.scan(self.db, text, station)


class Parsing(unittest.TestCase):
    def test_real_stickers(self):
        q = core.parse_qr(HEAD)
        self.assertEqual((q["sku"], q["part"], q["piece"], q["pieces"], q["job"], q["finish"], q["name"], q["size"], q["route"]),
                         ("Tierra Stg Queen Bed_R1", "6-10A", 1, 1, "501-08", "CB", "Head Board", "1585*395*25", "K SA"))
        self.assertEqual((q["batch"], q["jos"], q["job_key"]), ("501", [8], "501-8"))
        q = core.parse_qr(INFILL_2)
        self.assertEqual((q["finish"], q["name"], q["piece"], q["job"]), ("HB", "HB INFILL", 2, "502-07"))
        self.assertTrue(all(core.parse_qr(x) for x in (BACK, INFILL_1, SHELF_1, SHELF_2)))

    def test_grouped_jo(self):
        self.assertEqual(core.parse_jo("496-10 & 11"), ("496", [10, 11]))
        self.assertEqual(core.parse_jo("496-30 To 32"), ("496", [30, 31, 32]))
        self.assertEqual(core.parse_jo("496-1,7"), ("496", [1, 7]))
        self.assertIsNone(core.parse_jo("496-B59"))
        self.assertIsNone(core.parse_jo("496-30 To 3"))
        q = core.parse_qr("Tierra Stg King Bed_R1 6-10A: | (2/2) 496-10 & 11 CB Head Board | 1890*395*25 | K SA")
        self.assertEqual((q["jos"], q["name"], q["piece"]), ([10, 11], "Head Board", 2))

    def test_awkward_names(self):
        q = core.parse_qr("Valtero (Kumen) 5 COD-R2 3-1C: | (1/1) 502-10 CB Top panel | 753*475*18 | K SA")
        self.assertEqual((q["sku"], q["part"]), ("Valtero (Kumen) 5 COD-R2", "3-1C"))
        self.assertEqual(core.sku_key("Raye Dressing Mirrror Unit_R1"), core.sku_key("raye dressing mirror unit R1"))
        for a, b in (("Tierra NS King Bed_R1", "Tierra NS King Bed_R11"),
                     ("VASANTI (VED) Queen S Bed R0", "VASANTI (VED) Queen NS Bed R0"),
                     ("Linora(Aquari) King Stg Bed_R1", "Linora(Aquari) King S.Stg Bed_R1")):
            self.assertNotEqual(core.sku_key(a), core.sku_key(b))
        self.assertTrue(core.related(core.sku_key("Oaken NS King Bed_R1"), core.sku_key("Oaken NS King Bed_R1-Sheesham Wood")))
        self.assertFalse(core.related(core.sku_key("Tierra Bed_R1"), core.sku_key("Tierra Bed_R11")))

    def test_rejects_other_codes(self):
        for bad in ("", "https://example.com", "8901234567890", HEAD.replace("(1/1)", "(3/1)"), HEAD[:40]):
            self.assertIsNone(core.parse_qr(bad), bad)


class Tracking(Base):
    def test_full_flow(self):
        r = core.record_scan(self.db, SHELF_1, 0, "A")
        self.assertEqual((r["level"], r["totals"]), ("ok", {"total": 3, "reached": [1, 0, 0, 0]}))
        self.assertEqual([(p["part"], p["piece"]) for p in r["missing"]], [("1-1AA", 1), ("1-1BA", 2)])
        r = core.record_scan(self.db, SHELF_1, 0)
        self.assertTrue(r["title"].startswith("ALREADY SCANNED"))
        self.assertEqual(self.db.execute("SELECT COUNT(*) FROM scans").fetchone()[0], 1)
        top = "Faylen (cortado) Coffee Table_R3 1-1AA: | (1/1) 502-17 CB TOP SHELF SIDE | 1000*40*16 | SA"
        for station in range(4):
            for qr in (SHELF_1, SHELF_2, top):
                r = core.record_scan(self.db, qr, station)
        self.assertEqual((r["level"], r["missing"]), ("ok", []))
        self.assertIn("all pieces", r["title"])

    def test_warnings(self):
        self.assertIn("No earlier scan at: Beam saw, QC.", core.record_scan(self.db, SHELF_1, 2)["messages"])
        self.assertIn("not in the cutlist", core.record_scan(self.db, HEAD, 0)["messages"][0])
        self.assertIn("different from cutlist", core.record_scan(self.db, SHELF_2.replace("946", "940"), 0)["messages"][0])

    def test_jobs_are_separate(self):
        core.record_scan(self.db, SHELF_1, 0)
        r = core.record_scan(self.db, SHELF_1.replace("502-17", "502-16"), 0)
        self.assertEqual((r["level"], len(core.list_units(self.db))), ("ok", 2))

    def test_undo_then_rescan(self):
        i = core.record_scan(self.db, SHELF_1, 0)["scan_id"]
        self.assertTrue(core.undo_scan(self.db, i))
        self.assertFalse(core.undo_scan(self.db, i))
        self.assertEqual(core.list_units(self.db), [])
        self.assertEqual(core.record_scan(self.db, SHELF_1, 0)["level"], "ok")

    def test_old_database_is_upgraded(self):
        path = os.path.join(self.dir.name, "old.db")
        import sqlite3
        old = sqlite3.connect(path)
        old.executescript(core.SCHEMA)
        old.execute("INSERT INTO scans(ts, station, job) VALUES('x', 0, '1-1')")
        old.commit()
        old.close()
        with closing(batches.connect(path)) as db:
            self.assertEqual(db.execute("SELECT kind FROM scans").fetchone()[0], "part")


class BatchImport(BatchBase):
    def test_import_and_checks(self):
        s = self.load()
        self.assertEqual((s["batch"], s["lines"], s["boards"], s["jo_groups"], s["jos"], s["lapping_rows"]),
                         ("900", 8, 6, 5, 6, 2))
        issues = {(r["code"], r["row_no"]) for r in self.db.execute("SELECT code, row_no FROM issues")}
        codes = {c for c, _ in issues}
        for code in ("name_alias", "not_in_cutlist", "no_route", "bucket_share", "jo_gap", "size", "parts_elsewhere"):
            self.assertIn(code, codes)
        self.assertIn(("lap_jo_mismatch", 11), issues)   # L1: 900-4 is Oaken, not Orvane
        self.assertNotIn(("lap_jo_mismatch", 12), issues)  # L2 is right: 900-1 Tierra, 900-3 Orvane
        self.assertNotIn("qty", codes)  # band saw blank and bucket share are not quantity errors
        gap = self.db.execute("SELECT message FROM issues WHERE code='jo_gap'").fetchone()[0]
        self.assertIn("900-6", gap)
        alias = self.db.execute("SELECT DISTINCT sku_key FROM cut_lines WHERE part='6-6C'").fetchone()[0]
        self.assertEqual(alias, core.sku_key(OAKEN))  # not the -Veneer product

    def test_group_needs(self):
        self.load()
        p = batches.group_progress(self.db, "900", "900-1,2")
        need = {e["part"]: (e["need"], e["on_list"], e["source"]) for e in p["parts"]}
        self.assertEqual(need["6-10A"], (2, 2, "Beam saw"))
        self.assertEqual(need["5-5A"], (4, 4, "Beam saw"))
        self.assertEqual(need["1-1A"][2], "Lapping L2")
        self.assertEqual((p["units"], p["need"], p["beam_need"], p["status"]), (2, 12, 8, "Not started"))
        o = batches.group_progress(self.db, "900", "900-3")
        self.assertEqual({e["part"]: e["on_list"] for e in o["parts"]}["7-7E"], 1)  # from the 352 wide piece

    def test_reimport_keeps_scans(self):
        self.load()
        self.scan("900-B1", BEAM)
        self.load()
        self.assertEqual(batches.group_progress(self.db, "900", "900-1,2")["cut"], 4)

    def test_bad_files(self):
        with self.assertRaises(ValueError):
            batches.import_batch(self.db, io.BytesIO(make_xlsx({"Sheet1": [["x"]]})), "x.xlsx")
        with self.assertRaises(zipfile.BadZipFile):
            batches.import_batch(self.db, io.BytesIO(b"not a zip"), "x.xlsx")


class BatchScanning(BatchBase):
    def setUp(self):
        super().setUp()
        self.load()

    def test_board_scans(self):
        r = self.scan("900-B1", BEAM)
        self.assertEqual((r["level"], len(r["list"])), ("ok", 2))
        self.assertTrue(self.scan("900 b1", BEAM)["title"].startswith("ALREADY"))
        self.assertEqual(self.scan("900-B1", SUB)["level"], "error")
        self.assertEqual(self.scan("900-B99", BEAM)["level"], "error")
        self.assertEqual(batches.group_progress(self.db, "900", "900-1,2")["status"], "Cutting")
        self.scan("900-B2", BEAM)
        self.assertEqual(batches.group_progress(self.db, "900", "900-1,2")["status"], "Cut, in machines")
        self.assertEqual(self.scan("900-B4", BEAM)["level"], "warn")  # board has a part with no route

    def test_part_scans_count_per_group(self):
        self.scan("900-B1", BEAM)
        r = self.scan(f"{TIERRA} 6-10A: | (1/2) 900-1 & 2 CB Head Board | 1890*395*25 | K SA", SUB)
        self.assertEqual(r["level"], "ok", r["messages"])
        self.scan(f"{TIERRA} 6-10A: | (1/1) 900-2 CB Head Board | 1890*395*25 | K SA", SUB)
        p = batches.group_progress(self.db, "900", "900-1,2")
        self.assertEqual(({e["part"]: e["counts"][SUB] for e in p["parts"]}["6-10A"], p["status"]), (2, "Sub assembly (parts missing)"))
        r = self.scan(f"{TIERRA} 6-10A: | (2/2) 900-1 & 2 CB Head Board | 1890*395*25 | K SA", SUB)
        self.assertTrue(any("only 2 needed" in m for m in r["messages"]), r["messages"])
        self.assertEqual(core.list_units(self.db), [])  # all linked to the batch

    def test_missed_beam_saw_scan(self):
        self.scan("900-B1", BEAM)  # the beam saw is scanning, but board B3 was not scanned
        r = self.scan(f"{ORVANE} 7-7D: | (1/1) 900-3 CB HB DIVIDER RH | 240*172*25 | R SA", SUB)
        self.assertTrue(any("Beam saw" in m for m in r["messages"]), r["messages"])
        r = self.scan(f"{TIERRA} 1-1A: | (1/2) 900-1 & 2 CB Short Rail | 970*60*40 | K", SUB)
        self.assertFalse(any("Beam saw" in m for m in r["messages"]), r["messages"])  # lapping part: no beam saw scan expected

    def test_packing(self):
        r = self.scan("900-1", PACK)
        self.assertEqual(r["level"], "warn")  # nothing reached sub assembly
        self.assertTrue(self.scan("900-1", PACK)["title"].startswith("ALREADY"))
        self.assertEqual(self.scan("900-9", PACK)["level"], "error")
        self.assertEqual(self.scan("900-1 & 2", PACK)["level"], "error")
        self.assertEqual(self.scan("900-1", BEAM)["level"], "error")
        self.scan("900-2", PACK)
        self.assertEqual(batches.group_progress(self.db, "900", "900-1,2")["status"], "Packed")

    def test_scans_before_import_are_linked(self):
        sticker = f"{TIERRA} 7-11A: | (1/1) 901-1 CB Foot Board | 1890*395*25 | K SA"
        self.scan(sticker, SUB)
        self.assertEqual(len(core.list_units(self.db)), 1)
        batches.import_batch(self.db, io.BytesIO(batch_file("901")), "t.xlsx")
        self.assertEqual(core.list_units(self.db), [])
        p = batches.group_progress(self.db, "901", "901-1,2")
        self.assertEqual({e["part"]: e["counts"][SUB] for e in p["parts"]}["7-11A"], 1)

    def test_overview(self):
        self.scan("900-B1", BEAM)
        o = batches.batch_overview(self.db, "900")
        self.assertEqual((len(o["boards"]), len(o["groups"]), o["boards"][0]["board"], bool(o["boards"][0]["cut"])),
                         (6, 5, "B1", True))
        self.assertEqual(o["issues"][0]["level"], "error")
        b = batches.list_batches(self.db)[0]
        self.assertEqual((b["batch"], b["boards_cut"], b["boards"]), ("900", 1, 6))


class Http(BatchBase):
    def setUp(self):
        super().setUp()
        handler = type("H", (server.Handler,), {"db_path": self.path})
        self.srv = ThreadingHTTPServer(("127.0.0.1", 0), handler)
        threading.Thread(target=self.srv.serve_forever, daemon=True).start()
        self.url = f"http://127.0.0.1:{self.srv.server_port}"

    def tearDown(self):
        self.srv.shutdown()
        self.srv.server_close()
        super().tearDown()

    def post(self, path, data, kind="application/json"):
        body = data if isinstance(data, bytes) else json.dumps(data).encode()
        req = urllib.request.Request(self.url + path, body, {"Content-Type": kind})
        with urllib.request.urlopen(req) as r:
            return json.load(r)

    def get(self, path):
        with urllib.request.urlopen(self.url + path) as r:
            return r.read()

    def test_scan_undo_export(self):
        r = self.post("/api/scan", {"qr": SHELF_1, "station": 0})
        self.assertEqual(r["level"], "ok")
        text = self.get("/api/export.csv").decode("utf-8-sig")
        self.assertEqual(len(text.strip().splitlines()), 4)
        self.assertIn("Not scanned", text)
        self.assertTrue(self.post("/api/undo", {"scan_id": r["scan_id"]})["undone"])

    def test_upload_and_views(self):
        s = self.post("/api/import-batch?name=b.xlsx", batch_file(), "application/octet-stream")
        self.assertEqual(s["batch"], "900")
        self.assertEqual(self.post("/api/scan", {"qr": "900-B1", "station": 0})["level"], "ok")
        o = json.loads(self.get("/api/batch?batch=900"))
        self.assertEqual(len(o["groups"]), 5)
        g = json.loads(self.get("/api/group?batch=900&grp=900-1,2"))
        self.assertEqual(g["cut"], 4)
        labels = self.get("/api/boards.csv?batch=900").decode("utf-8-sig")
        self.assertIn("900-B1", labels)
        self.assertIn("lap_jo_mismatch", self.get("/api/issues.csv?batch=900").decode("utf-8-sig"))
        self.assertIn("Head Board", self.get("/api/batch.csv?batch=900").decode("utf-8-sig"))
        self.assertEqual(json.loads(self.get("/api/info"))["batches"], ["900"])

    def test_bad_uploads(self):
        for data, kind in ((b"not a zip", "application/octet-stream"), (batch_file(), "text/plain"),
                           (make_xlsx({"Sheet1": [["x"]]}), "application/octet-stream")):
            with self.assertRaises(urllib.error.HTTPError) as e:
                self.post("/api/import-batch", data, kind)
            self.assertEqual(e.exception.code, 400)
            e.exception.close()

    def test_bad_requests(self):
        for data, kind in (({"qr": SHELF_1}, "application/json"), ({"qr": SHELF_1, "station": 9}, "application/json"),
                           ({"qr": SHELF_1, "station": 0}, "text/plain"), ([1], "application/json"),
                           ({"qr": "  ", "station": 0}, "application/json")):
            with self.assertRaises(urllib.error.HTTPError) as e:
                self.post("/api/scan", data, kind)
            self.assertEqual(e.exception.code, 400)
            e.exception.close()

    def test_same_sticker_from_many_devices(self):
        out = []
        ts = [threading.Thread(target=lambda: out.append(self.post("/api/scan", {"qr": SHELF_1, "station": 0}))) for _ in range(8)]
        [t.start() for t in ts]
        [t.join() for t in ts]
        self.assertEqual(sum(bool(r["scan_id"]) for r in out), 1)
        self.assertEqual(len(out), 8)
        with closing(core.connect(self.path)) as db:
            self.assertEqual(db.execute("SELECT COUNT(*) FROM scans").fetchone()[0], 1)

    def test_same_board_from_many_devices(self):
        self.post("/api/import-batch?name=b.xlsx", batch_file(), "application/octet-stream")
        out = []
        ts = [threading.Thread(target=lambda: out.append(self.post("/api/scan", {"qr": "900-B1", "station": 0}))) for _ in range(6)]
        [t.start() for t in ts]
        [t.join() for t in ts]
        self.assertEqual(sum(bool(r["scan_id"]) for r in out), 1)


# ---------------------------------------------------------------- SW Auto Expander files (sticker sheet)

def qr(sku, part, piece, pieces, job, finish, name, size, route):
    return f"{sku} {part}: | ({piece}/{pieces}) {job} {finish} {name} | {size} | {route}"


T_SIDE = [qr(TIERRA, "5-5A", i, 2, job, fin, "Side Panel", "1984*390*25", "K SA") for job, fin in (("800-1", "HB"), ("800-2", "CB")) for i in (1, 2)]
T_HEAD_1 = qr(TIERRA, "6-10A", 1, 1, "800-1", "HB", "Head Board", "1890*395*25", "K SA")
T_HEAD_2 = qr(TIERRA, "6-10A", 1, 1, "800-2", "CB", "Head Board", "1890*395*25", "K SA")  # printed twice by mistake
C_LEGS = [qr(CHAIR, "1-1", i, 2, "800-3", "HB", "FRONT LEG-LHS", "430*45*45", "M SA") for i in (1, 2)]
C_BACK = qr(CHAIR, "3-3", 1, 1, "800-3", "HB", "BACK LEG-LHS", "935*1220*25", "BAND SAW BACCI/SA")


def expander_file():
    head = ["Nos", *BEAM_HEAD]
    inp = [["", "BATCH 800 TEAK"], head,
           [1, "G1", "B1", "800-1,2", "5A", "Side Panel", f"{TIERRA} 5-5A", 1984, 390, 25, 4, 1180, "K", "SA"],
           [2, "G1", "B2", "800-1,2", "10A", "Head Board", f"{TIERRA} 6-10A", 1890, 395, 25, 2, 1195, "K", "SA"],
           [3, "G2", "B3", "800-3", "3", "BACK LEG-LHS", f"{CHAIR} 3-3", 935, 1220, 25, 1, 1225, "BAND SAW", "BACCI/SA"],
           [4, "G2", "B3", "800-3", "1", "FRONT LEG-LHS", f"{CHAIR} 1-1", 430, 45, 45, 2, 1225, "M", "SA"]]
    jos = [[], ["", "", "Batch", "Job Order", "SKU Code", "Batch Qty", "SKU Description"],
           ["", "", "HSRSW-B800", "HSRSW-B800-01", "WSTIERRA", 1, "Tierra SW Bed-MB"],
           ["", "", "HSRSW-B800", "HSRSW-B800-02", "WSTIERRA", 1, "Tierra SW Bed-CB"],
           ["", "", "HSRSW-B800", "HSRSW-B800-03", "WSUNIS", 1, "Unis SW Dining Chair Pack of 2-HB"],
           ["", "", "HSRSW-B800", "HSRSW-B800-04", "WSOAKEN", 1, "Oaken SW Bed-HB"],
           ["", "", "HSRSW-B800", "HSRSW-PLT-9", "Pilot", "", "Pilot shelf"]]
    stickers = [("B1", t) for t in T_SIDE] + [("B2", T_HEAD_1), ("B2", T_HEAD_2), ("B2", T_HEAD_2)] + \
               [("B3", t) for t in C_LEGS] + [("B3", C_BACK)]
    prints = [["Nos", "Part description", "QR code"]] + [[b, t.replace(" | ", "\n"), "", "", t] for b, t in stickers]
    return make_xlsx({"Input Sheet": inp, "Sheet1": jos, "Expanded": [["x"]], "Print sheet": prints})


class ExpanderBase(BatchBase):
    def setUp(self):
        super().setUp()
        add_part(self.db, CHAIR, "1-1", "FRONT LEG-LHS", "430*45*45", 1)
        self.stats = batches.import_batch(self.db, io.BytesIO(expander_file()), "SW Auto Expander.xlsx")

    def codes(self):
        return {r[0]: r[1] for r in self.db.execute("SELECT code, level FROM issues WHERE batch='800'")}

    def scan(self, text, station, **kw):
        return batches.scan(self.db, text, station, **kw)

    def done(self, station):
        return batches.tally(batches.sticker_rows(self.db, "800"))["done"][station]


class Expander(ExpanderBase):
    def test_import(self):
        self.assertEqual((self.stats["batch"], self.stats["stickers"], self.stats["job_list"]), ("800", 10, 4))
        codes = self.codes()
        self.assertEqual(codes["sticker_numbers"], "error")  # 800-2 head board 1/1 printed twice
        self.assertEqual(codes["sticker_count"], "warn")     # 3 head board stickers for 2 on the list
        self.assertEqual(codes["jo_finish"], "warn")         # JO list says MB, stickers say HB
        self.assertEqual(codes["jo_list_not_cut"], "info")   # 800-4 is not on this list
        self.assertNotIn("qty", codes)                       # chair JO is a pack of 2: 2 front legs are right
        self.assertNotIn("no_route", codes)                  # BW holds the first machine in this file
        chair = batches.group_progress(self.db, "800", "800-3")
        self.assertEqual((chair["units"], chair["pack"]), (1, 2))

    def test_board_scan_cuts_its_stickers(self):
        self.assertEqual(self.scan("800-B1", BEAM)["level"], "ok")
        self.assertEqual(self.done(BEAM), 4)

    def test_sticker_scans(self):
        self.scan("800-B1", BEAM)
        r = self.scan(T_SIDE[0], SUB)
        self.assertEqual((r["level"], r["list_kind"]), ("ok", "stickers"))
        self.assertIn("JO 800-1: 1 of 3 pieces scanned at Sub assembly", r["lines"])  # 2 side panels + 1 head board
        self.assertEqual(len(r["list"]), 2)
        r = self.scan(T_HEAD_1, SUB)  # board B2 was never scanned
        self.assertIn("This piece was not scanned at: Beam saw. A scan was missed?", r["messages"])
        # The sticker read with line breaks is the same sticker.
        self.assertEqual(self.scan(T_SIDE[1].replace(" | ", "\n"), SUB)["level"], "ok")
        self.assertTrue(self.scan(T_SIDE[1], SUB)["title"].startswith("ALREADY"))
        self.assertEqual(self.done(SUB), 3)

    def test_same_text_printed_twice(self):
        first, second, third = (self.scan(T_HEAD_2, SUB) for _ in range(3))
        self.assertTrue(first["scan_id"] and second["scan_id"])
        self.assertTrue(any("printed 2 times" in m for m in second["messages"]))
        self.assertTrue(third["title"].startswith("ALREADY"))
        self.assertEqual(self.done(SUB), 2)

    def test_scan_to_pack(self):
        r = self.scan("800-3", PACK)
        self.assertEqual((r["title"], r["open_job"], r["box"]["total"], r["box"]["done"]), ("BOX OPEN: JO 800-3", "800-3", 3, 0))
        self.assertFalse(self.db.execute("SELECT 1 FROM scans WHERE kind='job'").fetchone())  # opening is not packing
        wrong = self.scan(T_SIDE[0], PACK, open_job="800-3")
        self.assertEqual((wrong["level"], wrong["open_job"]), ("error", "800-3"))
        self.assertTrue(wrong["title"].startswith("WRONG BOX"))
        self.assertEqual(self.db.execute("SELECT COUNT(*) FROM scans").fetchone()[0], 0)
        r = self.scan(C_LEGS[0], PACK, open_job="800-3")
        self.assertEqual((r["box"]["done"], r["open_job"]), (1, "800-3"))
        self.scan(C_LEGS[1], PACK, open_job="800-3")
        r = self.scan(C_BACK, PACK, open_job="800-3")
        self.assertTrue(r["title"].startswith("BOX COMPLETE"))
        self.assertIsNone(r["open_job"])
        self.assertEqual(batches.group_progress(self.db, "800", "800-3")["status"], "Packed")

    def test_pack_anyway(self):
        r = self.scan("800-3", PACK, force=True)
        self.assertTrue(r["title"].startswith("SAVED: JO 800-3 packed"))
        self.assertEqual(r["list_kind"], "stickers")
        self.assertEqual(len(r["list"]), 3)  # none of its pieces reached sub assembly

    def test_reimport_keeps_sticker_scans(self):
        self.scan(T_SIDE[0], SUB)
        batches.import_batch(self.db, io.BytesIO(expander_file()), "again.xlsx")
        self.assertEqual(self.done(SUB), 1)
        self.assertEqual(self.db.execute("SELECT COUNT(*) FROM stickers").fetchone()[0], 10)

    def test_scans_before_sticker_sheet(self):
        self.db.execute("DELETE FROM stickers")
        self.db.commit()
        self.scan(T_SIDE[2], SUB)
        batches.import_batch(self.db, io.BytesIO(expander_file()), "again.xlsx")
        self.assertEqual(self.done(SUB), 1)

    def test_beam_saw_list_leaves_stickers(self):
        beam, _ = batch_rows()
        batches.import_batch(self.db, io.BytesIO(make_xlsx({"Beam Saw": [["Batch-800 S"], *beam[1:3]]})), "beam.xlsx")
        self.assertEqual(self.db.execute("SELECT COUNT(*) FROM stickers WHERE batch='800'").fetchone()[0], 10)


# ---------------------------------------------------------------- daily lists (SC sheets)

def daily_file():
    head = ["0", "Material description", "L", "W", "T", "Qty", "Finish", "Line", "MTN6 FG date", "Identification In Sheet"]
    return make_xlsx({"Sheet1": [head,
                                 [2007028515, "SC_Flexia_Seat Front Pnl", 1778, 150, 11, 10, "SC", "H-8", 46381, "H-8_25.12.2026"],
                                 [2007009581, "SC_CURC_Backrest Top Panel", 705, 211, 12, 3, "DRILL", "H-2", "25.12.2026", ""],
                                 head,
                                 [2000020199, "SC_CORNERS_ALL_SOFAS", 178, 178, 18, 4.68, "SC_Drill", "H-2", "25.12.2026", ""],
                                 ["", "", "", "", "", "", "", "", "", ""]]})


class Daily(Base):
    def setUp(self):
        super().setUp()
        self.stats = batches.daily.import_list(self.db, io.BytesIO(daily_file()), "SC 25-12.xlsx")

    def test_import(self):
        self.assertEqual((self.stats["rows"], self.stats["lines"], self.stats["dates"]), (3, ["H-2", "H-8"], ["25.12.2026"]))
        items = batches.daily.list_items(self.db, self.stats["list"])
        self.assertEqual(items[0]["code"], "2007028515")
        self.assertEqual(items[2]["need"], 5)  # 4.68 -> 5 pieces

    def test_tick_and_scan(self):
        items = batches.daily.list_items(self.db, self.stats["list"])
        curc = next(i for i in items if i["code"] == "2007009581")
        self.assertEqual(batches.daily.tick(self.db, curc["id"], 1)["done"], 1)
        self.assertEqual(batches.daily.tick(self.db, curc["id"], -5)["done"], 0)  # never below 0
        for _ in range(3):
            self.assertEqual(batches.scan(self.db, "2007009581", 0)["level"], "ok")
        self.assertEqual(batches.scan(self.db, "2007009581", 0)["title"], "ALREADY COMPLETE")
        self.assertEqual(batches.scan(self.db, "2007000000", 0)["level"], "error")
        lst = batches.daily.list_lists(self.db)[0]
        self.assertEqual((lst["rows_done"], lst["done"]), (1, 3))
        self.assertEqual(len(batches.recent(self.db)), 5)  # +1, -1 and three scans, all logged


class HttpNew(ExpanderBase):
    def setUp(self):
        super().setUp()
        handler = type("H", (server.Handler,), {"db_path": self.path})
        self.srv = ThreadingHTTPServer(("127.0.0.1", 0), handler)
        threading.Thread(target=self.srv.serve_forever, daemon=True).start()
        self.url = f"http://127.0.0.1:{self.srv.server_port}"

    def tearDown(self):
        self.srv.shutdown()
        self.srv.server_close()
        super().tearDown()

    post, get = Http.post, Http.get

    def test_sticker_and_box_views(self):
        self.assertIn(b"SW Tracker", self.get("/"))
        self.assertEqual(len(json.loads(self.get("/api/stickers?batch=800"))), 10)
        r = self.post("/api/scan", {"qr": "800-3", "station": PACK})
        self.assertEqual(r["open_job"], "800-3")
        r = self.post("/api/scan", {"qr": C_LEGS[0], "station": PACK, "open_job": "800-3"})
        self.assertEqual(json.loads(self.get("/api/box?job=800-3"))["done"], 1)
        csv_text = self.get("/api/stickers.csv?batch=800&only=pending").decode("utf-8-sig")
        self.assertEqual(len(csv_text.strip().splitlines()), 1 + 10)
        self.assertEqual(len(json.loads(self.get("/api/recent"))), 1)
        o = json.loads(self.get("/api/batch?batch=800"))
        self.assertEqual(o["stickers"]["total"]["total"], 10)

    def test_daily_over_http(self):
        d = self.post("/api/daily/import?name=sc.xlsx", daily_file(), "application/octet-stream")
        items = json.loads(self.get(f"/api/daily/items?list={d['list']}"))
        self.assertEqual(self.post("/api/daily/tick", {"item": items[0]["id"], "delta": 1})["done"], 1)
        with self.assertRaises(urllib.error.HTTPError) as e:
            self.post("/api/daily/tick", {"item": items[0]["id"], "delta": 50})
        self.assertEqual(e.exception.code, 400)
        e.exception.close()
        self.assertIn("SC_Flexia", self.get(f"/api/daily.csv?list={d['list']}").decode("utf-8-sig"))
        self.assertTrue(self.post("/api/daily/hide", {"list": d["list"]})["done"])
        self.assertEqual(json.loads(self.get("/api/daily")), [])


if __name__ == "__main__":
    unittest.main()
