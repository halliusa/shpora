"""Two-column compact PDF cheat sheet (A4, PT Sans Narrow).

Usage: python3 tools/mini_pdf.py mini_shpora.md Мини_шпаргалка.pdf [font_pt]
"""
import os, re, sys
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.fonts import addMapping
from reportlab.platypus import BaseDocTemplate, Frame, PageTemplate, Paragraph

src, dst = sys.argv[1], sys.argv[2]
size = float(sys.argv[3]) if len(sys.argv) > 3 else 8
fd = os.path.join(os.path.dirname(__file__), "fonts")
pdfmetrics.registerFont(TTFont("PTN", os.path.join(fd, "PTSansNarrow_400Regular.ttf")))
pdfmetrics.registerFont(TTFont("PTN-B", os.path.join(fd, "PTSansNarrow_700Bold.ttf")))
pdfmetrics.registerFont(TTFont("DJ-B", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"))
for b, i, n in [(0, 0, "PTN"), (1, 0, "PTN-B"), (0, 1, "PTN"), (1, 1, "PTN-B")]:
    addMapping("PTN", b, i, n)

M, GAP = 0.8 * cm, 0.5 * cm
W, H = A4
cw = (W - 2 * M - GAP) / 2
doc = BaseDocTemplate(dst, pagesize=A4, leftMargin=M, rightMargin=M, topMargin=M, bottomMargin=M,
                      title=open(src, encoding="utf-8").readline().lstrip("# ").strip())
frames = [Frame(M, M, cw, H - 2 * M, id="c1", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0),
          Frame(M + cw + GAP, M, cw, H - 2 * M, id="c2", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)]
doc.addPageTemplates([PageTemplate(id="two", frames=frames)])

lead = size * 1.15
body = ParagraphStyle("b", fontName="PTN", fontSize=size, leading=lead, spaceAfter=1.2)
bul = ParagraphStyle("bul", parent=body, leftIndent=size * 0.8, firstLineIndent=-size * 0.8, spaceAfter=0.8)
h1 = ParagraphStyle("h1", parent=body, fontName="PTN-B", fontSize=size + 3, leading=size + 4, spaceBefore=5, spaceAfter=2, keepWithNext=1)
h2 = ParagraphStyle("h2", parent=body, fontName="PTN-B", fontSize=size + 1.5, leading=size + 2.5,
                    textColor="#1F4E79", spaceBefore=4, spaceAfter=1.5, keepWithNext=1)
h3 = ParagraphStyle("h3", parent=body, fontName="PTN-B", fontSize=size + 0.5, leading=size + 1.5,
                    textColor="#803030", spaceBefore=2.5, spaceAfter=1, keepWithNext=1)


def inline(t):
    t = t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    t = t.replace("\ufe0f", "")
    for ch, col in (("→", None), ("★", "#C08000"), ("⚠", "#C04000")):
        c = ' color="%s"' % col if col else ""
        t = t.replace(ch, '<font name="DJ-B" size="%s"%s>%s</font>' % (size - 1, c, ch))
    t = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", t)
    t = re.sub(r"\*(.+?)\*", r'<font color="#555555"><b>\1</b></font>', t)
    return t


story = []
for line in open(src, encoding="utf-8").read().split("\n"):
    line = line.rstrip()
    if not line.strip():
        continue
    if line.startswith("# "):
        story.append(Paragraph(inline(line[2:]), h1))
    elif line.startswith("## "):
        story.append(Paragraph(inline(line[3:]), h2))
    elif line.startswith("### "):
        story.append(Paragraph(inline(line[4:]), h3))
    elif line.startswith("• "):
        story.append(Paragraph(inline(line), bul))
    else:
        story.append(Paragraph(inline(line), body))
doc.build(story)
print("pages:", doc.page)
