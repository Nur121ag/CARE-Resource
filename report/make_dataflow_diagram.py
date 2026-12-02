"""Builds the CARE-Recourse web-application data flow diagram as an editable PowerPoint slide (native shapes only).

Run from the project folder:
    uv run --with python-pptx python report/make_dataflow_diagram.py
Output: report/figures/CARE_dataflow.pptx
"""
import os

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "figures", "CARE_dataflow.pptx")
FONT = "Calibri"
INK, MUTED, LINE = "1F2933", "52606D", "7B8794"
CLIENT, SERVER, MODEL, RESP = "2E5E8C", "1B7F79", "5B4B9A", "B5722A"

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
slide = prs.slides.add_slide(prs.slide_layouts[6])
sh = slide.shapes
E = 914400


def rgb(h):
    return RGBColor.from_string(h)


def tint(h, f):
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    return "".join(f"{round(c + (255 - c) * f):02X}" for c in (r, g, b))


def shadow(shape):
    eff = etree.SubElement(shape._element.spPr, qn("a:effectLst"))
    sd = etree.SubElement(eff, qn("a:outerShdw"), blurRad="38100", dist="19050", dir="5400000", algn="t", rotWithShape="0")
    etree.SubElement(etree.SubElement(sd, qn("a:srgbClr"), val="000000"), qn("a:alpha"), val="22000")


def text(shape, parts, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margin=0.08):
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(margin)
    tf.margin_top = tf.margin_bottom = Inches(0.03)
    for k, (t, size, bold, color) in enumerate(parts):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(2)
        r = p.add_run()
        r.text = t
        r.font.name, r.font.size, r.font.bold, r.font.color.rgb = FONT, Pt(size), bold, rgb(color)


def shape(kind, x, y, w, h, fill=None, line=None, lw=1.25, radius=None, dash=False, shade=False, name=None):
    s = sh.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    if radius is not None:
        s.adjustments[0] = radius
    if fill:
        s.fill.solid(); s.fill.fore_color.rgb = rgb(fill)
    else:
        s.fill.background()
    if line:
        s.line.color.rgb = rgb(line); s.line.width = Pt(lw)
        if dash:
            s.line.dash_style = MSO_LINE.DASH
    else:
        s.line.fill.background()
    if shade:
        shadow(s)
    if name:
        s.name = name
    return s


def box(x, y, w, h, title, body, color, kind=MSO_SHAPE.ROUNDED_RECTANGLE, size=12, name=None):
    s = shape(kind, x, y, w, h, tint(color, 0.88), color, radius=0.14 if kind == MSO_SHAPE.ROUNDED_RECTANGLE else None,
              shade=True, name=name or title)
    text(s, [(title, size, True, color)] + ([(body, 10, False, INK)] if body else []))
    return s


def label(x, y, w, t, size=10, color=MUTED, align=PP_ALIGN.CENTER, bold=False, italic=False):
    b = sh.add_textbox(Inches(x), Inches(y), Inches(w), Inches(0.3))
    text(b, [(t, size, bold, color)], align, MSO_ANCHOR.MIDDLE, 0)
    if italic:
        b.text_frame.paragraphs[0].runs[0].font.italic = True
    return b


def arrow(x1, y1, x2, y2, color=LINE, head=True, width=1.75, both=False):
    c = sh.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = rgb(color); c.line.width = Pt(width)
    ln = c.line._get_or_add_ln()
    if both:
        etree.SubElement(ln, qn("a:headEnd"), type="triangle", w="med", len="med")
    if head:
        etree.SubElement(ln, qn("a:tailEnd"), type="triangle", w="med", len="med")
    return c


# ------------------------------------------------------------------ title
t = sh.add_textbox(Inches(0.45), Inches(0.28), Inches(12.4), Inches(0.5))
text(t, [("Data flow of the CARE-Recourse web application", 26, True, INK)], PP_ALIGN.LEFT, MSO_ANCHOR.TOP, 0)
label(0.45, 0.8, 12.4, "A browser interface sends JSON requests to a FastAPI service that loads one saved model bundle; "
      "student data are processed in memory and never stored", 13, MUTED, PP_ALIGN.LEFT)

# ------------------------------------------------------------------ swim lanes
LY, LH = 1.3, 3.95
lanes = [(0.45, 3.5, CLIENT, "Client · browser"), (4.15, 4.95, SERVER, "Server · FastAPI"), (9.3, 3.58, MODEL, "Model artefacts")]
for x, w, color, title in lanes:
    shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, LY, w, LH, tint(color, 0.95), tint(color, 0.6), 1, radius=0.04, name=f"Lane {title}")
    label(x + 0.15, LY + 0.06, w - 0.3, title.upper(), 11, color, PP_ALIGN.LEFT, True)

# ------------------------------------------------------------------ client: user and web interface
cx = 0.45 + 3.5 / 2
head = shape(MSO_SHAPE.OVAL, cx - 0.21, 1.72, 0.42, 0.42, CLIENT, name="User head")
body = shape(MSO_SHAPE.ROUND_2_SAME_RECTANGLE, cx - 0.4, 2.2, 0.8, 0.5, CLIENT, radius=0.5, name="User body")
label(0.45, 2.74, 3.5, "Student / advisor", 12, INK, bold=True)
arrow(cx, 3.06, cx, 3.5)
label(cx + 0.1, 3.12, 1.7, "profile form or CSV file", 10, MUTED, PP_ALIGN.LEFT, italic=True)

win = shape(MSO_SHAPE.ROUNDED_RECTANGLE, 0.65, 3.52, 3.1, 1.55, "FFFFFF", CLIENT, radius=0.08, shade=True, name="Web interface")
bar = shape(MSO_SHAPE.ROUND_2_SAME_RECTANGLE, 0.65, 3.52, 3.1, 0.36, CLIENT, radius=0.35, name="Window bar")
text(bar, [("Web interface", 11.5, True, "FFFFFF")])
for k in range(3):
    shape(MSO_SHAPE.OVAL, 0.78 + k * 0.15, 3.65, 0.09, 0.09, "FFFFFF", name=f"Window dot {k + 1}")
label(0.65, 3.94, 3.1, "HTML · CSS · JavaScript", 10, MUTED)
for k, tab in enumerate(["Student", "Class list", "Model card"]):
    chip = shape(MSO_SHAPE.ROUNDED_RECTANGLE, 0.78 + k * 0.97, 4.42, 0.88, 0.4, tint(CLIENT, 0.85), CLIENT, 1, radius=0.5)
    text(chip, [(tab, 10, True, CLIENT)], margin=0.02)
    chip.name = f"View {tab}"

# ------------------------------------------------------------------ server: endpoints and processing steps
api = shape(MSO_SHAPE.ROUNDED_RECTANGLE, 4.35, 1.72, 4.4, 3.35, "FFFFFF", SERVER, radius=0.05, shade=True, name="FastAPI service")
label(4.5, 1.78, 4.3, "FastAPI service", 12.5, SERVER, PP_ALIGN.LEFT, True)
ENDPOINTS = ["/api/schema", "/api/predict", "/api/simulate", "/api/recourse", "/api/batch", "/api/model-card"]
for k, ep in enumerate(ENDPOINTS):
    chip = shape(MSO_SHAPE.ROUNDED_RECTANGLE, 4.5, 2.2 + k * 0.47, 1.32, 0.36, SERVER, radius=0.5, name=f"Endpoint {ep}")
    text(chip, [(ep, 10, True, "FFFFFF")], margin=0.02)
STEPS = [("Validate input", "required, numeric, in range (else 422)"),
         ("Build features", "shared block + own-domain block"),
         ("Predict & explain", "CARE · 90% range · risk · exact SHAP"),
         ("Filter recourse", "DiCE + checks · one request at a time")]
SX, SW, SH_, SG = 6.07, 2.53, 0.6, 0.12
steps = []
for k, (title, sub) in enumerate(STEPS):
    s = box(SX, 2.2 + k * (SH_ + SG), SW, SH_, f"{k + 1}  {title}", sub, SERVER, size=11.5)
    steps.append(s)
for a, b in zip(steps, steps[1:]):
    arrow(SX + SW / 2, (a.top + a.height) / E, SX + SW / 2, b.top / E, SERVER, width=1.25)
bus_x = 5.97
arrow(4.5 + 1.32, 2.38, bus_x, 2.38, SERVER, head=False, width=1.25)
arrow(bus_x, 2.2 + 0.18, bus_x, 2.2 + 5 * 0.47 + 0.18, SERVER, head=False, width=1.25)
for k in range(1, 6):
    arrow(4.5 + 1.32, 2.2 + k * 0.47 + 0.18, bus_x, 2.2 + k * 0.47 + 0.18, SERVER, head=False, width=1.25)
arrow(bus_x, 2.2 + SH_ / 2, SX, 2.2 + SH_ / 2, SERVER, width=1.25)

# client <-> server
arrow(3.75, 4.1, 4.35, 4.1)
label(3.62, 3.72, 0.86, "request", 9.5, MUTED, italic=True)

# ------------------------------------------------------------------ model artefacts
bundle = box(9.5, 1.72, 3.18, 2.05, "Model bundle", "care_bundle.joblib · 13.3 MB\nCARE stack + domain experts\n5 tuned models · conformal widths\nLOF model · reliability gate",
             MODEL, MSO_SHAPE.CAN, 12.5)
tables = box(9.5, 3.95, 3.18, 0.78, "Result tables", "outputs/tables", MODEL, MSO_SHAPE.CAN, 11.5)
lock = shape(MSO_SHAPE.ROUNDED_RECTANGLE, 9.5, 4.82, 3.18, 0.34, MODEL, radius=0.5, name="Privacy note")
text(lock, [("Uploads kept in memory, never stored", 10, True, "FFFFFF")], margin=0.02)
arrow(9.5, 2.75, 8.75, 2.75, MODEL)
label(8.77, 2.42, 0.7, "loads", 9.5, MUTED, italic=True)
arrow(9.5, 4.34, 8.75, 4.34, MODEL)
label(8.77, 4.01, 0.7, "reads", 9.5, MUTED, italic=True)

# ------------------------------------------------------------------ responses band
BY, BH = 5.5, 1.6
shape(MSO_SHAPE.ROUNDED_RECTANGLE, 0.45, BY, 12.43, BH, tint(RESP, 0.93), tint(RESP, 0.55), 1, radius=0.06, dash=True, name="Responses")
label(6.7, BY + 0.06, 6.0, "JSON RESPONSES RENDERED IN THE BROWSER", 11, RESP, PP_ALIGN.RIGHT, True)
OUTS = [("Prediction", "GPA · percentile\n90% range · risk"), ("Explanation", "top SHAP factors,\nchangeable ones marked"),
        ("Options", "ranked changes\nagreement · effort"), ("What-if", "slider simulation\nof any change"),
        ("Class list", "ranked students\nrejected rows + reason"), ("Model card", "results · coverage\ngroups · limits")]
DW, DG = 1.88, 0.17
for k, (title, sub) in enumerate(OUTS):
    box(0.6 + k * (DW + DG), BY + 0.42, DW, 1.0, title, sub, RESP, MSO_SHAPE.FLOWCHART_DOCUMENT, 11.5)

# server -> responses -> client
arrow(6.55, 5.07, 6.55, BY + 0.42, SERVER)
label(6.65, 5.17, 1.4, "JSON response", 9.5, MUTED, PP_ALIGN.LEFT, italic=True)
arrow(1.2, BY + 0.42, 1.2, 5.07, CLIENT)
label(1.3, 5.17, 1.2, "shown to user", 9.5, MUTED, PP_ALIGN.LEFT, italic=True)

os.makedirs(os.path.dirname(OUT), exist_ok=True)
prs.save(OUT)
print("saved", OUT)
