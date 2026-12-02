"""Draws the two diagrams used in the report."""
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "outputs", "figures")


def box(ax, x, y, w, h, title, body="", fc="#eef3f8"):
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.02,rounding_size=0.12", fc=fc, ec="#33475b", lw=1.1))
    ax.text(x + w / 2, y + h - 0.28 if body else y + h / 2, title, ha="center", va="center", fontsize=10, weight="bold")
    if body:
        ax.text(x + w / 2, y + (h - 0.42) / 2, body, ha="center", va="center", fontsize=8.4, linespacing=1.35)


def arrow(ax, a, b):
    ax.add_patch(FancyArrowPatch(a, b, arrowstyle="-|>", mutation_scale=12, lw=1.1, color="#33475b"))


fig, ax = plt.subplots(figsize=(9, 9.6))
ax.set_xlim(0, 12); ax.set_ylim(0, 12.6); ax.axis("off")
box(ax, 0.3, 11.1, 5.3, 1.3, "University survey", "two files, linked record by record", "#e6f1ec")
box(ax, 6.4, 11.1, 5.3, 1.3, "School survey", "range answers converted to midpoints", "#e6f1ec")
box(ax, 2.2, 9.2, 7.6, 1.3, "Cleaning and audit", "placeholder and unconfirmed grades removed; near-duplicates removed\n956 university and 1,502 school records")
box(ax, 2.2, 7.3, 7.6, 1.3, "Split 70 / 15 / 15", "stratified by source and GPA; percentile targets fitted on training rows")
box(ax, 0.3, 5.0, 3.6, 1.6, "Reference models", "training median\nprevious GPA only\nfive tuned algorithms", "#f5f0e6")
box(ax, 4.2, 5.0, 3.6, 1.6, "CARE core stack", "RF, XGBoost, LightGBM,\nCatBoost on shared features", "#ece8f4")
box(ax, 8.1, 5.0, 3.6, 1.6, "Domain experts", "university and school residual\nmodels with own features", "#ece8f4")
box(ax, 0.3, 2.7, 3.6, 1.5, "Evaluation", "test metrics, bootstrap,\nablation, fairness")
box(ax, 4.2, 2.7, 3.6, 1.5, "Conformal range", "90 % interval per domain\nand reliability gate")
box(ax, 8.1, 2.7, 3.6, 1.5, "SHAP", "exact attribution of the\ncombined prediction")
box(ax, 2.2, 0.5, 7.6, 1.5, "Filtered recourse", "feasible target, DiCE candidates, validity, plausibility,\nmodel agreement, gain check, effort ranking", "#e6f1ec")
for a, b in [((2.95, 11.1), (4.6, 10.5)), ((9.05, 11.1), (7.4, 10.5)), ((6, 9.2), (6, 8.6)), ((4.2, 7.3), (2.1, 6.6)), ((6, 7.3), (6, 6.6)),
             ((7.8, 7.3), (9.9, 6.6)), ((7.8, 5.8), (8.1, 5.8)), ((2.1, 5), (2.1, 4.2)), ((6, 5), (6, 4.2)), ((9.9, 5), (9.9, 4.2)),
             ((6, 2.7), (6, 2.0)), ((9.9, 2.7), (8.6, 2.0)), ((2.1, 2.7), (3.4, 2.0))]:
    arrow(ax, a, b)
fig.savefig(os.path.join(OUT, "diagram_method.png"), dpi=220, bbox_inches="tight"); plt.close(fig)

fig, ax = plt.subplots(figsize=(10, 4.6))
ax.set_xlim(0, 14); ax.set_ylim(0, 6); ax.axis("off")
box(ax, 0.2, 3.7, 2.8, 1.6, "Student / advisor", "form or CSV", "#e6f1ec")
box(ax, 3.9, 3.7, 2.8, 1.6, "Web page", "HTML, CSS,\nJavaScript")
box(ax, 7.6, 3.7, 2.8, 1.6, "FastAPI service", "validation,\nfeature building")
box(ax, 11.1, 3.7, 2.7, 1.6, "Model bundle", "CARE, baselines,\ncalibration", "#ece8f4")
box(ax, 3.9, 0.6, 2.8, 1.7, "Prediction", "GPA, 90 % range,\nrisk, SHAP")
box(ax, 7.6, 0.6, 2.8, 1.7, "Options", "filtered, ranked\nchanges, what-if")
box(ax, 11.1, 0.6, 2.7, 1.7, "Lists and card", "ranked class list,\nmodel card")
for a, b in [((3.0, 4.5), (3.9, 4.5)), ((6.7, 4.7), (7.6, 4.7)), ((10.4, 4.7), (11.1, 4.7)), ((11.1, 4.3), (10.4, 4.3)), ((7.6, 4.3), (6.7, 4.3)),
             ((8.6, 3.7), (5.6, 2.3)), ((9.0, 3.7), (9.0, 2.3)), ((9.6, 3.7), (12.2, 2.3))]:
    arrow(ax, a, b)
fig.savefig(os.path.join(OUT, "diagram_dataflow.png"), dpi=220, bbox_inches="tight"); plt.close(fig)
