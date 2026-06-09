#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
export_list_doc.py
------------------
Export the current (latest) soldier prayer list from soldiers.db into a
right-to-left Word document: a 3-column table, 5 names per cell, each cell
padded with a blank line top and bottom, rows kept whole across page breaks.

USAGE:
    python3 export_list_doc.py                 # latest week, names only
    python3 export_list_doc.py --date 2026-06-12   # a specific stored week
    python3 export_list_doc.py --with-status   # include the (status) notes
    python3 export_list_doc.py --cols 3 --per-cell 5   # change the layout
    python3 export_list_doc.py --out my_list.docx

Reads soldiers.db from the same folder (or from $SOLDIERS_HOME, matching
track_soldiers.py). Requires: pip install python-docx
"""

import os, sqlite3, argparse, math, datetime
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt

HERE = os.environ.get("SOLDIERS_HOME", os.path.dirname(os.path.abspath(__file__)))
DB_PATH = os.path.join(HERE, "soldiers.db")

def get_snapshot(date=None):
    con = sqlite3.connect(DB_PATH)
    if date:
        row = con.execute("SELECT id, date FROM snapshots WHERE date=?", (date,)).fetchone()
    else:
        row = con.execute("SELECT id, date FROM snapshots ORDER BY date DESC LIMIT 1").fetchone()
    if not row:
        raise SystemExit("No matching snapshot in soldiers.db. Run track_soldiers.py first.")
    sid, snap_date = row
    rows = con.execute(
        "SELECT display, note FROM entries WHERE snapshot_id=? ORDER BY display", (sid,)
    ).fetchall()
    return snap_date, rows

def fmt_date(iso):
    try:
        d = datetime.date.fromisoformat(iso)
        return d.strftime("%d.%m.%y")
    except Exception:
        return iso

def rtl_par(p):
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p._p.get_or_add_pPr().append(OxmlElement("w:bidi"))

def add_run_rtl(p, text, size=12):
    r = p.add_run(text); r.font.size = Pt(size)
    r._r.get_or_add_rPr().append(OxmlElement("w:rtl"))
    return r

def build(date=None, with_status=False, cols=3, per_cell=5, out=None):
    snap_date, rows = get_snapshot(date)
    names = [(d + (f" ({n})" if (with_status and n) else "")) for d, n in rows]

    cells = [names[i:i + per_cell] for i in range(0, len(names), per_cell)]
    nrows = max(1, math.ceil(len(cells) / cols))

    doc = Document()
    # document-level RTL
    doc.sections[0]._sectPr.append(OxmlElement("w:bidi"))
    doc.styles["Normal"].element.get_or_add_pPr().append(OxmlElement("w:bidi"))

    h = doc.add_heading("שמות חיילים ופצועים לתפילה", level=0); rtl_par(h)
    sub = doc.add_paragraph(); rtl_par(sub)
    add_run_rtl(sub, f"רשימה מעודכנת {fmt_date(snap_date)} — סה\"כ {len(names)} שמות")

    table = doc.add_table(rows=nrows, cols=cols); table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.RIGHT
    table._tbl.tblPr.append(OxmlElement("w:bidiVisual"))

    for idx, group in enumerate(cells):
        r, c = divmod(idx, cols)
        cell = table.cell(r, c); cell.text = ""
        for j, nm in enumerate([""] + group + [""]):   # pad top & bottom
            p = cell.paragraphs[0] if j == 0 else cell.add_paragraph()
            rtl_par(p)
            if nm:
                add_run_rtl(p, nm)

    for row in table.rows:                              # don't split a cell across pages
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))

    out = out or os.path.join(HERE, f"prayer_list_table_{snap_date}.docx")
    doc.save(out)
    print(f"Exported {len(names)} names ({snap_date}) -> {out}")
    return out

if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Export the current prayer list to an RTL Word table.")
    ap.add_argument("--date", help="Stored snapshot date YYYY-MM-DD (default: latest)")
    ap.add_argument("--with-status", action="store_true", help="Include (status) notes after names")
    ap.add_argument("--cols", type=int, default=3, help="Number of columns (default 3)")
    ap.add_argument("--per-cell", type=int, default=5, help="Names per cell (default 5)")
    ap.add_argument("--out", help="Output .docx path")
    a = ap.parse_args()
    build(a.date, a.with_status, a.cols, a.per_cell, a.out)
