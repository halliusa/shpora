"""Convert the cheat-sheet Markdown files to Word (.docx).

Usage: python3 tools/md2docx.py SRC.md DST.docx [--pagebreak]
--pagebreak starts every numbered "## N. ..." section on a new page.
"""
import re
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.shared import Cm, Pt


def add_inline(par, text):
    """Add text with **bold** and *italic* markup to a paragraph."""
    pos = 0
    for m in re.finditer(r"(\*\*(.+?)\*\*|\*(.+?)\*)", text):
        if m.start() > pos:
            par.add_run(text[pos:m.start()])
        if m.group(2) is not None:
            for s in re.split(r"(\*.+?\*)", m.group(2)):
                if s.startswith("*") and s.endswith("*") and len(s) > 2:
                    r = par.add_run(s[1:-1]); r.bold = True; r.italic = True
                elif s:
                    par.add_run(s).bold = True
        else:
            par.add_run(m.group(3)).italic = True
        pos = m.end()
    if pos < len(text):
        par.add_run(text[pos:])


def convert(src, dst, pagebreak=False):
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(12)
    for s in doc.sections:
        s.left_margin = s.right_margin = Cm(2)
        s.top_margin = s.bottom_margin = Cm(1.8)

    lines = open(src, encoding="utf-8").read().split("\n")
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip() or line.strip() == "---":
            i += 1
            continue

        if line.startswith("|"):  # table
            rows = []
            while i < len(lines) and lines[i].startswith("|"):
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if not all(re.fullmatch(r":?-{2,}:?", c) for c in cells):
                    rows.append(cells)
                i += 1
            table = doc.add_table(rows=len(rows), cols=max(len(r) for r in rows))
            table.style = "Table Grid"
            for ri, row in enumerate(rows):
                for ci, cell_text in enumerate(row):
                    p = table.cell(ri, ci).paragraphs[0]
                    add_inline(p, f"**{cell_text.replace('**', '')}**" if ri == 0 else cell_text)
            doc.add_paragraph()
            continue

        m = re.match(r"^(#{1,4}) (.+)$", line)
        if m:
            level = len(m.group(1))
            if pagebreak and level == 2 and re.match(r"^\d+\. ", m.group(2)):
                doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
            add_inline(doc.add_heading(level=min(level, 3)), m.group(2))
            i += 1
            continue

        if line.startswith(">"):  # block quote -> indented paragraphs
            buf = []
            while i < len(lines) and lines[i].startswith(">"):
                buf.append(lines[i][1:].strip())
                i += 1
            paras, cur = [], []
            for b in buf:
                if b:
                    cur.append(b)
                elif cur:
                    paras.append(" ".join(cur)); cur = []
            if cur:
                paras.append(" ".join(cur))
            for ptxt in paras:
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Cm(0.8)
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                add_inline(p, ptxt)
            continue

        m = re.match(r"^(\s*)[-*] (.+)$", line)
        if m:
            p = doc.add_paragraph(style="List Bullet")
            if len(m.group(1)) >= 2:
                p.paragraph_format.left_indent = Cm(1.6)
            add_inline(p, m.group(2))
            i += 1
            continue

        p = doc.add_paragraph()
        if len(line) > 200:  # long argument paragraphs
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.space_after = Pt(10)
        add_inline(p, line)
        i += 1

    doc.save(dst)


if __name__ == "__main__":
    convert(sys.argv[1], sys.argv[2], pagebreak="--pagebreak" in sys.argv[3:])
    print("saved", sys.argv[2])
