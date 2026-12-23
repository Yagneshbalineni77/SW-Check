# SW Tracker

Read the handover first: it has the context, the decisions, the data findings and what to do next.
@HANDOVER.md

## Rules for working in this repo
- The app uses the **Python standard library only** and plain JS in `index.html`: no pip packages, no npm, no CDN.
  It must run on a shop PC without internet.
- Text from stickers and uploaded files goes into the page with `textContent` (the `h()` helper), never `innerHTML`.
- Never delete scans. Undo marks `voided=1`. Imports must keep existing scans and their sticker links.
- Station numbers are stored in the database, so do not reorder `STATIONS` in `tracker_core.py`; only add at the end.
- Run `python -m unittest test_tracker` after every change. When a real sticker or file breaks something, add a test with
  the exact real text or columns.
- `data/` holds the starter database and the source Excel files (shared with the company's permission). Never commit
  `tracker.db` (the live scans); `.gitignore` excludes it. If you change the import logic, rebuild
  `data/tracker-starter.db` from the files in `data/` and clear its `scans` and `daily_log` tables.
- Keep binding to 127.0.0.1 by default; `--lan` has no login and needs IT's OK.
- Windows console is cp1252: scripts that print non-ASCII need `sys.stdout.reconfigure(encoding="utf-8")`.
