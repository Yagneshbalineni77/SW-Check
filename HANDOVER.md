# SW Tracker — handover

Status on 23 Dec 2026: working prototype, all 38 tests pass. It has not yet been tested with a real scanner and real
printed stickers; that is the next job (see "Your first job").

## 1. The problem

In the Wakefit SW (solid wood) shop, wood is cut on the beam saw and every piece gets a QR sticker, but **nobody scans
the stickers**. Nobody can say which parts of a cutting list are cut, which are pending, or which have reached packing;
it is all tracked by hand. The paper SC daily lists are ticked with a pen.

SW Tracker turns the stickers that are **already printed** into a live tally: scan at each station, see what is done and
what is missing, and check every box at packing.

## 2. Run it

Python 3.10+ (tested on 3.12, Windows). **Standard library only, nothing to pip install.**

```powershell
python server.py            # or double-click START TRACKER.bat  ->  http://localhost:8080 (this PC only)
python -m unittest test_tracker     # 38 tests, temporary database, never touch tracker.db
```

**No import step needed.** On the first run, `server.py` copies `data/tracker-starter.db` to `tracker.db`. The starter
already holds the cutlist (13,041 parts), batch 496 and batch 503 with its 231 stickers, and no scans.
`tracker.db` is the live database (every scan). It is git-ignored, so each PC keeps its own. Back it up.

The source files are in `data/` (shared with the company's permission) for re-importing after a code change:

| File | What it is | Where it comes from |
|---|---|---|
| `data/Universal Cutlist SW .xlsx` | every product's parts, sizes, qty, machine route | Google Sheet "Universal Cutlist SW" |
| `data/Batch 496 S.xlsx` | beam saw list for batch 496 (tabs Beam Saw, HF with a Lapping section) | planner |
| `data/SW Auto Expander.xlsx` | batch 503: Input Sheet + JO list (Sheet1) + Expanded + **Print sheet** (one row per sticker) | the Google Sheet that prints the stickers |

```powershell
# Re-import (order matters: batch lists are checked against the cutlist). Scans are never deleted by an import.
python server.py --import-cutlist "data/Universal Cutlist SW .xlsx"   # tab "Ideal format"
python server.py --import-batch   "data/Batch 496 S.xlsx"
python server.py --import-batch   "data/SW Auto Expander.xlsx"

python server.py --lan      # other devices on the network. NO LOGIN: only with IT's OK
python server.py --db test.db --port 8081   # a separate test copy
```

New batch files can also be uploaded from the **Batches** screen.

## 3. The screens

| Screen | Who | What |
|---|---|---|
| **Scan** | any station | Pick the scan point (Beam saw / QC / Sub assembly / Packing) and scan. Big green/yellow/red result, Undo button, "still to do" list, latest scans from all devices. |
| **Beam saw** | beam saw operator | Boards of the uploaded list, each showing what to cut from it. **Mark cut** button, or scan/type the board (`B26` or `503-B26`). |
| **Batches** | planner / supervisor | Upload batch files; progress per JO group; checks the import found (errors, things to check, notes); Excel downloads. |
| **Stickers** | supervisor | Every printed sticker, one by one: cut / QC / sub assembly / packed / never scanned. Filter by JO, board; download pending list. |
| **Daily lists** | SC lines | The paper SC sheets as a checklist with − / + per row, or scan the material code. |

### Scan-to-pack (Packing)
1. Scan the **JO** (e.g. `503-18`). A "box" opens with the checklist of every sticker of that JO. Opening a box records nothing.
2. Scan each piece. A piece of the right JO is ticked. A piece of **another JO** gives a red **WRONG BOX** and is not saved.
3. When the last piece is scanned you get **BOX COMPLETE** and the JO is recorded as packed automatically.
4. **Pack without the rest** forces it, with a warning listing the missing pieces. **Close box** just closes the checklist.

If a JO has no stickers loaded (e.g. batch 496), scanning the JO at packing records it as packed directly.

## 4. Code map

| File | Role |
|---|---|
| `server.py` | HTTP server (`http.server`), JSON API, CSV downloads, CLI imports |
| `tracker_core.py` | STATIONS, DB connect + migrations, QR parsing, JO parsing, fast xlsx reader (regex over the zip), cutlist import, `record_scan` |
| `batches.py` | batch import + all checks, sticker sheet import, `scan()` dispatcher, scan-to-pack, progress and tallies |
| `daily.py` | daily SC lists: import, tick, scan by material code |
| `index.html` | the whole UI: vanilla JS, no libraries, no CDN |
| `test_tracker.py` | 38 tests; builds real .xlsx files in memory (`make_xlsx`, `batch_file`, `expander_file`, `daily_file`) |

### What a scan can be (`batches.scan`, checked in this order)
| Scanned text | Example | Where | Effect |
|---|---|---|---|
| Board label | `503-B26` | Beam saw only | every line on that board counts as cut; its stickers count as cut |
| JO | `503-18` | Packing only | opens the scan-to-pack box (or records packed, see above) |
| Material code (8–12 digits) | `2007028515` | any | +1 on the first open daily-list row with that code |
| Part sticker | see below | any | one piece at this station |

### Sticker QR text
```
<SKU name> <part code>: | (<k>/<N>) <JO> <finish> <component name> | <L>*<W>*<T> | <route>
Travello (Praline) Coffee Table_R1 4-4B: | (1/8) 503-15 MB CT_Panel 2 | 290*366*16 | SA
```
* In the Google Sheet, Print sheet column C is `=IMAGE("https://quickchart.io/qr?text="&ENCODEURL(E2))`, so **the QR holds
  column E** (the `|` version). Column B is the same text with line breaks (what is printed under the QR).
* `tracker_core.parse_qr` accepts `|` or line breaks as separators, a grouped JO (`496-10 & 11`, `503-23,27 TO 30`), and
  splits the 2-letter finish (HB, CB, MB) from the component name.
* Matching a scan to a printed sticker: `batches.raw_key()` (lower case, spaces and `|` collapsed) → `stickers.raw_key`.
  If the same text was printed twice, those are 2 pieces (`copy` 1, 2): a scan takes the first copy not yet scanned at
  that station. Fallback: same batch + JO + part + piece number (for a reprint with slightly different text).

### Counting
* A **JO** is one product unit: `503-15` = batch 503, job 15.
* A **JO group** (`503-15,16`, `496-30 To 32`) = identical products cut together; their parts are interchangeable, so the
  beam saw list is counted per group.
* Need per part = cutlist qty × number of JOs × **pack**. Pack comes from the JO list ("Dining Chair **Pack of 2**" → 2).
* Stickers are per **single** JO (the Expander splits groups), so the sticker tally is exact per piece.
* A board scan makes its stickers count as cut; a JO packed by scan makes its stickers count as packed (except in the
  scan-to-pack checklist, which only counts stickers scanned at packing).

### Database (SQLite, `tracker.db`)
`parts` (cutlist) · `scans` (every scan; `kind` = part / board / job; Undo sets `voided=1`, nothing is ever deleted;
`sticker` = id of the printed sticker) · `batches`, `jo_groups` (with `pack`), `jobs`, `boards`, `cut_lines`, `laps`,
`issues` (import checks) · `stickers` (one row per printed sticker) · `job_orders` (JO list) · `daily_lists`,
`daily_items`, `daily_log`.

Re-importing a batch replaces its list and checks but **never deletes scans**. Sticker ids survive a re-import (matched by
text + copy), so scans stay linked. Importing a plain beam saw list for a batch leaves that batch's stickers alone.
Scans made before a batch or sticker sheet was loaded are linked when it is loaded.

### API
GET `/api/info`, `/api/batches`, `/api/batch?batch=`, `/api/group?batch=&grp=`, `/api/stickers?batch=`, `/api/box?job=`,
`/api/recent`, `/api/daily`, `/api/daily/items?list=`, CSV: `/api/batch.csv`, `/api/stickers.csv?batch=&only=pending`,
`/api/issues.csv`, `/api/boards.csv` (board label list for a label printer), `/api/daily.csv?list=`, `/api/export.csv`.
POST (JSON only): `/api/scan {qr, station, operator, open_job, force}`, `/api/undo {scan_id}`,
`/api/daily/tick {item, delta: ±1}`, `/api/daily/hide {list}`. POST (raw .xlsx, `application/octet-stream`, ≤ 25 MB):
`/api/import-batch?name=`, `/api/daily/import?name=`.

## 5. What the shop floor and the files told us

* **Bucket cuts are normal.** Parts of the same length are cut as one wide piece and split later (Orvane 7D: 352 wide =
  2 × 172 + kerf). The import calls this a note, not an error, and shares the extra pieces to the same-size sister part.
* **Chair backrest boards** go whole (1220 wide) to the band saw. Lines with BAND in the route count as blanks, not parts.
* **Chair JOs are packs of 2** (batch 503 JO list: "Unis SW Dining Chair Pack of 2").
* **BW column**: in the Expander's Input Sheet it holds the **first machine** (Bacci, BAND SAW, DMS…). In the batch 496
  list it is a width (a number). The import uses BW as part of the route only when it is not a number.
* Beam saw lists only cover part of each product (rails, beadings, ply, biscuits come from elsewhere). The import lists
  those as "parts elsewhere" notes.

### Problems found in the data (tell the planner)
* **Batch 503, Print sheet rows 140–143:** JO 503-18, Melora part 5-5A, stickers numbered 1/2, 2/2, **1/2, 2/2**. It should
  be 1/4 to 4/4. Cause: the Expander restarts numbering for each Input Sheet line when one JO spans two lines (boards B26
  and B27). This is a bug in the Expander sheet itself; the tracker counts the pieces correctly anyway.
* Batch 503: 13 JOs in the JO list (503-1 to 503-13, the TW items) are not on this teak cutting list.
* **Batch 496, HF tab Lapping rows 87, 88, 94, 98, 99:** the JO does not match the product. Example: row 87 says L1 496-3
  Ferris King, but in the Beam Saw tab 496-3 is Ferris Queen and 496-4 is Ferris King.
* Batch 496: JO 496-9 is not on the list; Ravin 7E/7F are not in the cutlist; Loreno 2B appears 4 times.

## 6. Decisions so far
* Roll out **machine by machine, beam saw first**, HF next. Whoever makes a machine's list uploads it; the operator only
  marks boards cut.
* Use the stickers the Expander already prints. No new labels needed for the pilot. Board labels are optional (`Mark cut`
  works without them; `/api/boards.csv` is ready for a label printer).
* Packing = scan-to-pack.
* Hardware: the team has a USB handheld scanner. It types like a keyboard, so no driver is needed, but it **must read QR
  (2D)**. The scan box waits ~120 ms after Enter so a QR with line breaks is still one scan, and auto-saves when a
  scanner sends no Enter.

## 7. Your first job: test with the real stickers
1. Clone, run the tests, start the server (section 2). The data is already loaded.
2. Plug in the scanner. **Scan** screen → **Sub assembly** → scan a real batch 503 sticker.
   * Expected: green **SAVED**, with `Sticker k/N · board Bxx · Print sheet row nn` and `JO 503-xx: 1 of N pieces…`.
   * **"sticker not recognised"**: look at the `Read:` line and compare it with column E of the Print sheet. Fix
     `tracker_core.QR` / `parse_qr`, and add a test with the exact scanned text.
   * Nothing at all: the scanner may be 1D-only (barcodes only), or the cursor was not in the scan box.
   * Text arrives garbled (wrong symbols): the scanner's keyboard language setting does not match Windows.
3. Scan the same sticker again → **ALREADY SCANNED**. Press **Undo** on your test scans (or test on a copy with `--db`).
4. Packing: scan a JO, then all its stickers → BOX COMPLETE; try a sticker of another JO → WRONG BOX.
5. Beam saw screen: Mark cut / Undo on a board.

## 8. Still open (ask the floor)
* Lapping rows above: is the JO wrong or the name? Do lapped legs get stickers? Who laps, and where do the legs go next?
* "53 come out of a 1220 board": 53 pieces or 53 mm?
* Where are rails, beadings and ply panels cut?
* Will QC scan? (If not, nothing breaks: earlier-station warnings only fire for stations that are being used.)
* The Excel file behind the SC daily-list sheets. The import was written from photos (headers `0`, `Material
  description`, `L`, `W`, `T`, `Qty`, `Finish`, `Line`, `MTN6 FG date`) and is untested on a real file.

## 9. Not built yet / known limits
* **No login.** Binds to 127.0.0.1 by default. `--lan` exposes it to the whole network.
* HF machine screen (next after the beam saw pilot).
* One SQLite file: fine for a few devices; back it up daily.
* The Expander's QR images are made by an outside website (quickchart.io): the sticker text (product, JO, size) leaves
  the company network. That is how their sheet works today, not part of this tracker. Worth raising with IT.
