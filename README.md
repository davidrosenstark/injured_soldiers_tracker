# Soldier Prayer List — Weekly Change Tracker

A small Python tool that reads the weekly "שמות חיילים לתפילה" PDF, stores each
week in a SQLite database, and produces a readable report of who was **added**,
**removed**, and whose **status changed** since the previous week.

## One-time setup

1. Install Python 3 (if you don't have it).
2. Install the libraries:

   ```
   pip install pdfplumber python-docx
   ```

   - `pdfplumber` — required, used to read the PDF.
   - `python-docx` — optional; produces a Word `.docx` report. Without it the
     report is written as a Markdown `.md` file instead.
   - SQLite needs no installation (built into Python).

3. Put `track_soldiers.py` in a normal folder on your computer (e.g.
   `Documents/PrayerList`). The database `soldiers.db` and a `reports/` folder
   are created automatically next to the script.

## Each week

Save the new PDF, then run:

```
python3 track_soldiers.py "שמות חיילים לתפילה.pdf"
```

That's it. It will:
- extract every name,
- save this week's snapshot in `soldiers.db`,
- compare to the most recent previous week,
- write `reports/changes_YYYY-MM-DD.docx` listing additions, removals, and
  status changes.

The date is read automatically from the PDF header (the `dd.mm.yy` near the top).
To set it yourself: `--date 2026-06-12`.

## Other commands

```
python3 track_soldiers.py --history     # list every stored week and its count
python3 track_soldiers.py --list        # print the current full list
```

## How a person is identified

Each person is matched by **name + בן/בת + mother's name**, ignoring vowel marks
(niqqud) and extra spaces. The status note in parentheses — e.g. `(שיקום)`,
`(פיגוע)`, `(בריאות הנפש)` — is stored separately. So when someone moves to
rehab, it shows up as a **status change**, not as a removal plus a new addition.

## Notes / good to know

- The first run has no previous week, so it just records a baseline.
- Re-running the same date replaces that snapshot (safe to re-run).
- Keep `soldiers.db` — it's your full history. Back it up occasionally.
- If you keep the folder inside a cloud-synced location (Dropbox/OneDrive) and
  hit a database error, set an environment variable `SOLDIERS_HOME` to a local
  folder, and the DB + reports will live there instead.
- This week's PDF parsed to **1,116 names**. If a future week's count looks very
  different from the additions/removals reported, open that week's PDF to
  double-check the extraction.
```
