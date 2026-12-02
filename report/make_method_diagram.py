"""Builds the CARE-Recourse methodology diagram as an editable PowerPoint slide (native shapes only).

Run from the project folder:
    uv run --with python-pptx python report/make_method_diagram.py
Output: report/figures/CARE_methodology.pptx
"""
import os

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "figures", "CARE_methodology.pptx")
FONT = "Calibri"
INK, MUTED, LINE = "1F2933", "52606D", "7B8794"
PHASES = [("Data sources", "2E5E8C"), ("Prepare & audit", "1B7F79"), ("Model", "5B4B9A"),
          ("Calibrate & explain", "B5722A"), ("Filter recourse", "B23A48")]

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
slide = prs.slides.add_slide(prs.slide_layouts[6])
sh = slide.shapes


def rgb(h):
    return RGBColor.from_string(h)


def tint(h, f):
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    return "".join(f"{round(c + (255 - c) * f):02X}" for c in (r, g, b))


def shadow(shape):
    sppr = shape._element.spPr
    eff = etree.SubElement(sppr, qn("a:effectLst"))
    sd = etree.SubElement(eff, qn("a:outerShdw"), blurRad="38100", dist="19050", dir="5400000", algn="t", rotWithShape="0")
    clr = etree.SubElement(sd, qn("a:srgbClr"), val="000000")
    etree.SubElement(clr, qn("a:alpha"), val="22000")


def text(shape, parts, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margin=0.08):
    """parts: list of (text, size, bold, color) - one paragraph each."""
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    for side in ("left", "right"):
        setattr(tf, f"margin_{side}", Inches(margin))
    tf.margin_top = tf.margin_bottom = Inches(0.04)
    for k, (t, size, bold, color) in enumerate(parts):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(2)
        r = p.add_run()
        r.text = t
        f = r.font
        f.name, f.size, f.bold, f.color.rgb = FONT, Pt(size), bold, rgb(color)


def box(x, y, w, h, title, body, color, kind=MSO_SHAPE.ROUNDED_RECTANGLE, fill=None, name=None):
    s = sh.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    if kind == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = 0.12
    s.fill.solid(); s.fill.fore_color.rgb = rgb(fill or tint(color, 0.88))
    s.line.color.rgb = rgb(color); s.line.width = Pt(1.25)
    shadow(s)
    parts = [(title, 12.5, True, color if not fill else "FFFFFF")]
    if body:
        parts.append((body, 10.5, False, INK if not fill else "FFFFFF"))
    text(s, parts)
    s.name = name or title
    return s


def arrow(x1, y1, x2, y2, color=LINE, head=True, width=1.5):
    c = sh.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = rgb(color); c.line.width = Pt(width)
    if head:
        ln = c.line._get_or_add_ln()
        etree.SubElement(ln, qn("a:tailEnd"), type="triangle", w="med", len="med")
    return c


def bus(x, y_from, sources_y, targets):
    """Fan-out through a vertical line at x: from (x_src, y_from) into the left side of each target."""
    x_src = sources_y
    ys = [y_from] + [(t.top + t.height / 2) / 914400 for t in targets]
    arrow(x_src, y_from, x, y_from, head=False)
    arrow(x, min(ys), x, max(ys), head=False)
    for t in targets:
        arrow(x, (t.top + t.height / 2) / 914400, t.left / 914400, (t.top + t.height / 2) / 914400)


# ------------------------------------------------------------------ title
t = sh.add_textbox(Inches(0.45), Inches(0.28), Inches(12.4), Inches(0.5))
text(t, [("CARE-Recourse methodology", 26, True, INK)], PP_ALIGN.LEFT, MSO_ANCHOR.TOP, 0)
t = sh.add_textbox(Inches(0.45), Inches(0.78), Inches(12.4), Inches(0.3))
text(t, [("From audited survey records to calibrated, explained predictions and checked recommendations", 13, False, MUTED)],
     PP_ALIGN.LEFT, MSO_ANCHOR.TOP, 0)

# ------------------------------------------------------------------ phase header chevrons
W, GAP, X0 = 2.24, 0.31, 0.45
XS = [X0 + i * (W + GAP) for i in range(5)]
for i, (label, color) in enumerate(PHASES):
    kind = MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON
    c = sh.add_shape(kind, Inches(XS[i] - (0 if i == 0 else 0.12)), Inches(1.25), Inches(W + (0.12 if i else 0.1)), Inches(0.52))
    c.adjustments[0] = 0.35
    c.fill.solid(); c.fill.fore_color.rgb = rgb(color); c.line.fill.background()
    text(c, [(f"{i + 1}   {label}", 12, True, "FFFFFF")], margin=0.12)
    c.name = f"Phase {i + 1}"

TOP = 2.05
c1, c2, c3, c4, c5 = (p[1] for p in PHASES)

# ------------------------------------------------------------------ 1 data sources (database cylinders)
uni = box(XS[0] + 0.1, TOP, W - 0.2, 1.55, "University survey", "2 linked files · 1,194 rows\nGPA out of 4.00", c1, MSO_SHAPE.CAN)
sch = box(XS[0] + 0.1, TOP + 1.9, W - 0.2, 1.55, "School survey", "1,504 rows · GPA out of 5.00\nrange answers → midpoints", c1, MSO_SHAPE.CAN)

# ------------------------------------------------------------------ 2 preparation
link = box(XS[1], TOP, W, 0.95, "Record linkage", "Hungarian matching on 25 answers", c2)
clean = box(XS[1], TOP + 1.2, W, 1.25, "Cleaning & audit", "filled-in, unconfirmed and near-duplicate records removed", c2)
badge = sh.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(XS[1] + 0.1), Inches(TOP + 2.28), Inches(W - 0.2), Inches(0.34))
badge.adjustments[0] = 0.5
badge.fill.solid(); badge.fill.fore_color.rgb = rgb(c2); badge.line.fill.background()
text(badge, [("956 university · 1,502 school", 10, True, "FFFFFF")], margin=0.02); badge.name = "Record count"
split = box(XS[1], TOP + 2.85, W, 0.95, "Split 70 / 15 / 15", "stratified · percentile target per source", c2)

# ------------------------------------------------------------------ 3 modelling
ref = box(XS[2], TOP, W, 0.95, "Reference models", "median · previous GPA · 5 tuned algorithms", c3)
core = box(XS[2], TOP + 1.2, W, 1.0, "CARE core stack", "RF · XGBoost · LightGBM · CatBoost on shared features", c3)
plus = sh.add_shape(MSO_SHAPE.OVAL, Inches(XS[2] + W / 2 - 0.2), Inches(TOP + 2.3), Inches(0.4), Inches(0.4))
plus.fill.solid(); plus.fill.fore_color.rgb = rgb(c3); plus.line.fill.background()
text(plus, [("+", 18, True, "FFFFFF")], margin=0); plus.name = "Combine"
exp = box(XS[2], TOP + 2.85, W, 0.95, "Domain residual experts", "own-domain features · weight λ per domain", c3)

# ------------------------------------------------------------------ 4 calibration and explanation
conf = box(XS[3], TOP, W, 0.95, "Conformal 90% range", "half-width from validation errors, per domain", c4)
gate = box(XS[3], TOP + 1.2, W, 1.0, "Reliability gate", "advise only if the R² lower bound is above 0", c4)
shap = box(XS[3], TOP + 2.85, W, 0.95, "Exact SHAP", "weighted TreeSHAP of the combined model", c4)

# ------------------------------------------------------------------ 5 recourse funnel
STEPS = ["Feasible target", "DiCE candidates · 381", "Validity · 289", "Plausibility (LOF) · 289",
         "Agreement ≥ 3 of 5 · 89", "Gain check · 87 accepted", "Effort ranking"]
fy, fh, fg = TOP, 0.47, 0.085
funnel = []
for k, label in enumerate(STEPS):
    w = W - k * 0.1
    s = sh.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(XS[4] + (W - w) / 2), Inches(fy + k * (fh + fg)), Inches(w), Inches(fh))
    s.adjustments[0] = 0.3
    s.fill.solid(); s.fill.fore_color.rgb = rgb(tint(c5, 0.62 - k * 0.1)); s.line.fill.background()
    text(s, [(label, 10.5, True, "FFFFFF" if k >= 2 else INK)], margin=0.04)
    s.name = f"Recourse step {k + 1}"
    funnel.append(s)

# ------------------------------------------------------------------ bottom band: evaluation and output
BY = 6.1
ev = sh.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(XS[0]), Inches(BY), Inches(XS[3] + W - XS[0]), Inches(0.82))
ev.adjustments[0] = 0.18
ev.fill.solid(); ev.fill.fore_color.rgb = rgb("EEF1F4"); ev.line.color.rgb = rgb(MUTED); ev.line.width = Pt(1)
ev.line.dash_style = MSO_LINE.DASH
text(ev, [("Evaluation on the held-out test set", 12.5, True, INK),
          ("MAE · R² · AUC   |   paired bootstrap   |   repeated CV (Nadeau–Bengio, Holm)   |   ablation   |   fairness audit   |   post-hoc file audit",
           10.5, False, MUTED)])
ev.name = "Evaluation"
app = box(XS[4], BY, W, 0.82, "Web application", "prediction · range · SHAP\noptions · class list · model card", INK, fill=INK)

# ------------------------------------------------------------------ connectors
R = lambda s: (s.left + s.width) / 914400
L = lambda s: s.left / 914400
T = lambda s: s.top / 914400
B = lambda s: (s.top + s.height) / 914400
M = lambda s: (s.top + s.height / 2) / 914400
C = lambda s: (s.left + s.width / 2) / 914400

gx = lambda i: XS[i] + W + GAP / 2          # x of the gap after column i
arrow(R(uni), M(uni), L(link), M(link))
arrow(R(sch), M(sch), gx(0), M(sch), head=False)
arrow(gx(0), M(sch), gx(0), M(clean), head=False)
arrow(gx(0), M(clean), L(clean), M(clean))
arrow(C(link), B(link), C(link), T(clean))
arrow(C(clean), B(badge), C(split), T(split))
bus(gx(1), M(split), R(split), [ref, core, exp])
arrow(C(core), B(core), C(core), T(plus))
arrow(C(exp), T(exp), C(exp), B(plus))
bus(gx(2), M(plus), R(plus), [conf, gate, shap])
arrow(R(gate), M(gate), gx(3), M(gate), head=False)
arrow(gx(3), M(gate), gx(3), M(funnel[0]), head=False)
arrow(gx(3), M(funnel[0]), L(funnel[0]), M(funnel[0]))
arrow(C(funnel[-1]), B(funnel[-1]), C(app), T(app))
arrow(C(exp), B(exp), C(exp), T(ev), color=MUTED)
arrow(C(split), B(split), C(split), T(ev), color=MUTED)
arrow(C(shap), B(shap), C(shap), T(ev), color=MUTED)

os.makedirs(os.path.dirname(OUT), exist_ok=True)
prs.save(OUT)
print("saved", OUT)
