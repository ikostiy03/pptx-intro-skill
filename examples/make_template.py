"""Make a small neutral intro template, so the example runs without any company file."""
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

HERE = Path(__file__).resolve().parent


def box(slide, x, y, w, h, text, size, bold=False, fill=None):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(fill)
    frame = shape.text_frame
    frame.word_wrap = True
    frame.text = text
    for p in frame.paragraphs:
        for r in p.runs:
            r.font.size, r.font.bold, r.font.name = Pt(size), bold, "Arial"


prs = Presentation()
prs.slide_width, prs.slide_height = Inches(10), Inches(5.625)
s = prs.slides.add_slide(prs.slide_layouts[6])
box(s, .6, 1.8, 8.8, 1.6, "KICK-OFF MEETING\n[CLIENT NAME]", 36, True)

s = prs.slides.add_slide(prs.slide_layouts[6])
box(s, .4, .3, 9, .6, "[CLIENT NAME]", 28, True)
for i, head in enumerate(["CURRENT CONTEXT", "GOAL", "NEXT STEPS"]):
    x = .4 + i * 3.1
    box(s, x, 1.3, 2.9, .4, head, 12, True)
    box(s, x, 1.8, 2.9, 2.6, "[insert text about the client here]", 12, fill="F3F3F3")

s = prs.slides.add_slide(prs.slide_layouts[6])
box(s, .4, .3, 9, .6, "BUDGET", 28, True)
box(s, .4, 1.5, 9, 1, "[insert sum] per month", 44)
prs.save(str(HERE / "template.pptx"))
print("saved", HERE / "template.pptx")
