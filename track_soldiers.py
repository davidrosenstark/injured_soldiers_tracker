#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
track_soldiers.py
-----------------
Track the weekly "soldiers for prayer" PDF list and report week-to-week changes.

USAGE:
    python3 track_soldiers.py  path/to/this_week.pdf
    python3 track_soldiers.py  path/to/this_week.pdf  --date 2026-06-05
    python3 track_soldiers.py  --history          # show all stored snapshots
    python3 track_soldiers.py  --list             # print current full list

What it does each run:
  1. Extracts every name (name + mother) from the PDF.
  2. Stores the week's snapshot in a SQLite database (soldiers.db, created next to this script).
  3. Compares against the most recent PREVIOUS snapshot and writes a readable
     changes report (a .docx if python-docx is installed, otherwise a .md file)
     into a "reports" folder, listing who was ADDED, who was REMOVED, and whose
     status note CHANGED.

Identity rule:
  A person is identified by name + בן/בת + mother's name, with vowel-marks (niqqud)
  and extra spaces removed. The status note in parentheses (e.g. "(שיקום)") is
  tracked separately, so moving to rehab is reported as a STATUS CHANGE, not as a
  remove + add.

Dependencies:
  pip install pdfplumber          (required)
  pip install python-docx         (optional - for nicer Word .docx reports)
"""

import sys, os, re, sqlite3, datetime, argparse

# By default everything lives next to this script. Override with SOLDIERS_HOME
# (e.g. if the script sits in a synced/cloud folder that blocks SQLite locking).
HERE = os.environ.get("SOLDIERS_HOME", os.path.dirname(os.path.abspath(__file__)))
DB_PATH = os.path.join(HERE, "soldiers.db")
REPORT_DIR = os.path.join(HERE, "reports")

ANCHORS = {"בן", "בת"}
NIQQUD = re.compile(r"[֑-ׇֽֿׁׂׅׄ]")

# ----------------------------- PDF PARSING -----------------------------------

def _fix(tok):
    """pdfplumber returns RTL words char-reversed; reverse back & un-mirror brackets."""
    s = tok[::-1]
    return s.translate(str.maketrans("()[]", ")(]["))

def parse_pdf(path):
    import pdfplumber
    entries = []
    header_date = None
    with pdfplumber.open(path) as pdf:
        for pi, page in enumerate(pdf.pages):
            if pi == 0:
                txt = page.extract_text() or ""
                m = re.search(r"(\d{2})\.(\d{2})\.(\d{2})", txt)
                if m:
                    d, mo, y = m.groups()
                    header_date = f"20{y}-{mo}-{d}"
            entries += _parse_page(page)
    # de-duplicate by key, keeping first note seen
    seen = {}
    for name, note in entries:
        key = _key(name)
        if not key:
            continue
        if key not in seen:
            seen[key] = {"name": name, "note": note}
        elif note and not seen[key]["note"]:
            seen[key]["note"] = note
    rows = [(k, v["name"], v["note"]) for k, v in seen.items()]
    return rows, header_date

def _parse_page(page):
    words = page.extract_words()
    if not words:
        return []
    words.sort(key=lambda w: (w["top"], w["x0"]))
    rows = []
    for w in words:
        if rows and abs(w["top"] - rows[-1]["top"]) <= 7:
            rows[-1]["ws"].append(w)
            rows[-1]["top"] = (rows[-1]["top"] + w["top"]) / 2
        else:
            rows.append({"top": w["top"], "ws": [w]})
    cells = []
    for r in rows:
        ws = sorted(r["ws"], key=lambda w: w["x0"])
        groups = [[ws[0]]]
        for w in ws[1:]:
            if w["x0"] - groups[-1][-1]["x1"] > 45:
                groups.append([])
            groups[-1].append(w)
        for g in groups:
            g_rtl = sorted(g, key=lambda w: w["x0"], reverse=True)
            text = " ".join(_fix(w["text"]) for w in g_rtl)
            xc = sum(w["x0"] for w in g) / len(g)
            cells.append((xc, text))
    out = []  # list of dict {xc, text}
    for xc, text in cells:
        toks = text.split()
        if any(t in ANCHORS for t in toks):
            out.append({"xc": xc, "text": text})
        elif ("(" in text or ")" in text) and out:
            cand = min(out, key=lambda e: abs(e["xc"] - xc))
            cand["text"] += " " + text
    result = []
    for e in out:
        full = re.sub(r"\s+", " ", e["text"]).strip()
        note = ""
        m = re.search(r"\((.*)\)\s*$", full)
        if m:
            note = m.group(1).strip()
            name = full[:m.start()].strip()
        else:
            name = full
        result.append((name, note))
    return result

def _key(name):
    """Normalized identity: strip niqqud, collapse spaces."""
    s = NIQQUD.sub("", name)
    s = re.sub(r"\s+", " ", s).strip()
    return s

# ----------------------------- DATABASE --------------------------------------

def db_connect():
    con = sqlite3.connect(DB_PATH)
    con.execute("""CREATE TABLE IF NOT EXISTS snapshots(
        id INTEGER PRIMARY KEY, date TEXT UNIQUE, source TEXT,
        count INTEGER, created TEXT)""")
    con.execute("""CREATE TABLE IF NOT EXISTS entries(
        snapshot_id INTEGER, name_key TEXT, display TEXT, note TEXT)""")
    return con

def latest_snapshot(con, before_date=None):
    q = "SELECT id, date FROM snapshots"
    if before_date:
        q += " WHERE date < ?"
        rows = con.execute(q + " ORDER BY date DESC LIMIT 1", (before_date,)).fetchall()
    else:
        rows = con.execute(q + " ORDER BY date DESC LIMIT 1").fetchall()
    return rows[0] if rows else None

def load_entries(con, snap_id):
    return {k: (d, n) for k, d, n in con.execute(
        "SELECT name_key, display, note FROM entries WHERE snapshot_id=?", (snap_id,))}

# ----------------------------- REPORT ----------------------------------------

def write_report(date, prev_date, added, removed, changed, total, prev_total):
    os.makedirs(REPORT_DIR, exist_ok=True)
    title = f"שינויים ברשימת התפילה — {date}"
    sub = (f"בהשוואה ל-{prev_date}" if prev_date else "רשימת בסיס ראשונה")
    try:
        return _write_docx(date, title, sub, added, removed, changed, total, prev_total, prev_date)
    except Exception:
        return _write_md(date, title, sub, added, removed, changed, total, prev_total, prev_date)

def _write_md(date, title, sub, added, removed, changed, total, prev_total, prev_date):
    path = os.path.join(REPORT_DIR, f"changes_{date}.md")
    L = [f"# {title}", "", f"_{sub}_", ""]
    L.append(f"**סה\"כ ברשימה:** {total}" + (f"  (שבוע קודם: {prev_total})" if prev_date else ""))
    L.append("")
    if not prev_date:
        L.append("זוהי הרשימה הראשונה שנשמרה — אין שבוע קודם להשוואה.")
    else:
        L += [f"## ✅ נוספו ({len(added)})", ""]
        L += [f"- {d}" + (f"  ({n})" if n else "") for d, n in added] or ["_אין_"]
        L += ["", f"## ⬜ הוסרו ({len(removed)})", ""]
        L += [f"- {d}" + (f"  ({n})" if n else "") for d, n in removed] or ["_אין_"]
        L += ["", f"## 🔄 שינוי סטטוס ({len(changed)})", ""]
        L += [f"- {d} — כעת: {nn or '—'} (היה: {o or '—'})" for d, o, nn in changed] or ["_אין_"]
    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(L))
    return path

def _write_docx(date, title, sub, added, removed, changed, total, prev_total, prev_date):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    doc = Document()
    style = doc.styles["Normal"]; style.font.name = "Arial"; style.font.size = None

    def rtl(p):
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        pPr = p._p.get_or_add_pPr()
        b = pPr.makeelement(qn("w:bidi"), {}); pPr.append(b)

    h = doc.add_heading(title, level=0); rtl(h)
    p = doc.add_paragraph(sub); rtl(p)
    p = doc.add_paragraph(); r = p.add_run(
        f"סה\"כ ברשימה: {total}" + (f"   (שבוע קודם: {prev_total})" if prev_date else "")
    ); r.bold = True; rtl(p)

    if not prev_date:
        rtl(doc.add_paragraph("זוהי הרשימה הראשונה שנשמרה — אין שבוע קודם להשוואה."))
    else:
        def section(heading, items, fmt):
            hh = doc.add_heading(f"{heading} ({len(items)})", level=1); rtl(hh)
            if not items:
                rtl(doc.add_paragraph("אין"))
            for it in items:
                pp = doc.add_paragraph(fmt(it), style="List Bullet"); rtl(pp)
        section("נוספו", added, lambda x: x[0] + (f"  ({x[1]})" if x[1] else ""))
        section("הוסרו", removed, lambda x: x[0] + (f"  ({x[1]})" if x[1] else ""))
        section("שינוי סטטוס", changed, lambda x: f"{x[0]} — כעת: {x[2] or '—'}  (היה: {x[1] or '—'})")
    path = os.path.join(REPORT_DIR, f"changes_{date}.docx")
    doc.save(path)
    return path

# ----------------------------- MAIN ------------------------------------------

def ingest(pdf_path, date_override=None):
    rows, header_date = parse_pdf(pdf_path)
    date = date_override or header_date or datetime.date.today().isoformat()
    total = len(rows)
    con = db_connect()

    prev = latest_snapshot(con, before_date=date)
    prev_entries = load_entries(con, prev[0]) if prev else {}
    prev_date = prev[1] if prev else None
    prev_total = len(prev_entries)

    cur = {k: (d, n) for k, d, n in rows}
    added = sorted([(d, n) for k, (d, n) in cur.items() if k not in prev_entries])
    removed = sorted([(d, n) for k, (d, n) in prev_entries.items() if k not in cur])
    changed = sorted([(cur[k][0], prev_entries[k][1], cur[k][1])
                      for k in cur if k in prev_entries and cur[k][1] != prev_entries[k][1]])

    # store snapshot (replace if same date re-ingested)
    con.execute("DELETE FROM entries WHERE snapshot_id IN (SELECT id FROM snapshots WHERE date=?)", (date,))
    con.execute("DELETE FROM snapshots WHERE date=?", (date,))
    cur_id = con.execute("INSERT INTO snapshots(date, source, count, created) VALUES(?,?,?,?)",
                         (date, os.path.basename(pdf_path), total,
                          datetime.datetime.now().isoformat(timespec="seconds"))).lastrowid
    con.executemany("INSERT INTO entries(snapshot_id, name_key, display, note) VALUES(?,?,?,?)",
                    [(cur_id, k, d, n) for k, (d, n) in cur.items()])
    con.commit()

    report = write_report(date, prev_date, added, removed, changed, total, prev_total)
    print(f"Snapshot saved: {date}  ({total} names)")
    if prev_date:
        print(f"vs previous {prev_date} ({prev_total}):  +{len(added)} added, "
              f"-{len(removed)} removed, {len(changed)} status changes")
    else:
        print("Baseline snapshot stored (no previous week to compare).")
    print(f"Report: {report}")
    return report

def show_history():
    con = db_connect()
    rows = con.execute("SELECT date, count, source FROM snapshots ORDER BY date").fetchall()
    if not rows:
        print("No snapshots stored yet."); return
    print(f"{'DATE':12} {'COUNT':>6}  SOURCE")
    for d, c, s in rows:
        print(f"{d:12} {c:>6}  {s}")

def show_list():
    con = db_connect()
    snap = latest_snapshot(con)
    if not snap:
        print("No snapshots stored yet."); return
    print(f"# Current list ({snap[1]}):")
    for (d, n) in sorted(load_entries(con, snap[0]).values()):
        print(d + (f"  ({n})" if n else ""))

def main():
    ap = argparse.ArgumentParser(description="Track weekly soldier prayer list and report changes.")
    ap.add_argument("pdf", nargs="?", help="Path to this week's PDF")
    ap.add_argument("--date", help="Override snapshot date (YYYY-MM-DD)")
    ap.add_argument("--history", action="store_true", help="List all stored snapshots")
    ap.add_argument("--list", action="store_true", help="Print the current full list")
    a = ap.parse_args()
    if a.history:
        show_history()
    elif a.list:
        show_list()
    elif a.pdf:
        ingest(a.pdf, a.date)
    else:
        ap.print_help()

if __name__ == "__main__":
    main()
