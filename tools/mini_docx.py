"""Build a compact two-column Word cheat sheet (A4, small font).

Usage: python3 tools/mini_docx.py mini_shpora.md Мини_шпаргалка.docx [font_pt]
"""
import os
import re
import sys

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt, RGBColor

sys.path.insert(0, os.path.dirname(__file__))
from md2docx import add_inline  # noqa: E402

src, dst = sys.argv[1], sys.argv[2]
size = float(sys.argv[3]) if len(sys.argv) > 3 else 8.5

doc = Document()
sec = doc.sections[0]
sec.page_height, sec.page_width = Cm(29.7), Cm(21.0)
sec.left_margin = sec.right_margin = Cm(0.8)
sec.top_margin = sec.bottom_margin = Cm(0.8)
cols = sec._sectPr.find(qn("w:cols"))
if cols is None:
    cols = OxmlElement("w:cols")
    sec._sectPr.append(cols)
cols.set(qn("w:num"), "2")
cols.set(qn("w:space"), str(int(0.5 / 2.54 * 1440)))  # 0.5 cm gap

normal = doc.styles["Normal"]
normal.font.name = "Arial Narrow"
normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial Narrow")
normal.font.size = Pt(size)
pf = normal.paragraph_format
pf.space_before = Pt(0)
pf.space_after = Pt(1)
pf.line_spacing = 1.0


def heading(text, pt, color=None, before=3):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(pt)
    if color:
        r.font.color.rgb = RGBColor(*color)


for raw in open(src, encoding="utf-8").read().split("\n"):
    line = raw.rstrip()
    if not line.strip():
        continue
    if line.startswith("# "):
        heading(line[2:], size + 3, before=0)
    elif line.startswith("## "):
        heading(line[3:], size + 1.5, (0x1F, 0x4E, 0x79), before=4)
    elif line.startswith("### "):
        heading(line[4:], size + 0.5, (0x80, 0x30, 0x30), before=2)
    elif line.startswith("• "):
        para = doc.add_paragraph()
        para.paragraph_format.left_indent = Pt(size * 0.8)
        para.paragraph_format.first_line_indent = Pt(-size * 0.8)
        add_inline(para, line)
    else:
        add_inline(doc.add_paragraph(), line)

doc.save(dst)
chars = sum(len(p.text) for p in doc.paragraphs)
print("saved", dst, "chars:", chars, "paragraphs:", len(doc.paragraphs))
