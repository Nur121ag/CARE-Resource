"""CARE-Recourse web app.

Run from the project folder:  uv run python -m uvicorn app.main:app --port 8000
"""
import csv
import io
import json
import math
import sys
import threading
from pathlib import Path

import joblib
import numpy as np
import pandas as pd
from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse, PlainTextResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import care_core as sc  # noqa: E402

BUNDLE = joblib.load(ROOT / "outputs" / "models" / "care_bundle.joblib")
META = json.loads((ROOT / "outputs" / "metadata.json").read_text(encoding="utf-8"))
CARE = BUNDLE["care"]
SOURCE = {"university": "University", "school": "School"}
SCALE = {"university": 4.0, "school": 5.0}
MAX_BATCH = 500
LOCK = threading.Lock()  # DiCE keeps internal state, so recourse runs one request at a time

LABELS = {
    "gender_male": "Gender", "disability": "Physical disability", "family_income": "Monthly family income (BDT)",
    "prev_gpa": "Previous GPA", "study_hours_daily": "Daily self-study (hours)", "attendance_pct": "Class attendance (%)",
    "extracurricular": "Co-curricular activity", "age": "Age", "semester": "Current semester",
    "credits_completed": "Credits completed", "scholarship": "Merit scholarship", "uni_transport": "Uses university transport",
    "study_sessions": "Study sessions per day", "online_learning": "Prefers online learning", "smartphone": "Has smartphone",
    "personal_computer": "Has personal computer", "social_media_hours": "Daily social media (hours)",
    "english_level": "English level", "probation": "Ever on probation", "suspension": "Ever suspended",
    "teacher_consultancy": "Consults teachers", "skill_dev_hours": "Daily skill development (hours)",
    "n_skills": "Number of skills", "in_relationship": "In a relationship", "lives_with_family": "Lives with family",
    "health_issue": "Health issue", "class_level": "Class", "parental_involvement": "Parental involvement",
    "resource_access": "Access to resources", "resource_gaps": "Missing resources (count)",
    "sleep_hours": "Sleep (hours/night)", "teaching_quality": "Teaching quality", "private_institution": "Institution",
    "commute_km": "Commute (km)", "physical_activity_hours": "Physical activity (hours)",
    "tutoring_hours_weekly": "Tutoring (hours/week)", "log_family_income": "Family income", "prev_gpa_pct": "Previous GPA",
}
CHOICES = {
    "gender_male": [[0, "Female"], [1, "Male"]], "english_level": [[0, "Basic"], [1, "Intermediate"], [2, "Advanced"]],
    "parental_involvement": [[0, "None"], [1, "Slight"], [2, "Moderate"], [3, "High"], [4, "Very active"]],
    "resource_access": [[0, "Low"], [1, "Medium"], [2, "High"]],
    "teaching_quality": [[0, "Poor"], [1, "Fair"], [2, "Good"], [3, "Very good"], [4, "Excellent"]],
    "private_institution": [[0, "Public"], [1, "Private"], [0.5, "Mixed"]],
}
BASE_FIELDS = ["prev_gpa", "attendance_pct", "study_hours_daily", "extracurricular", "family_income", "gender_male", "disability"]
INTEGER = {"age", "semester", "credits_completed", "study_sessions", "n_skills", "class_level", "resource_gaps", "attendance_pct"}


def field_list(d):
    out = []
    for f in BASE_FIELDS + sc.RICH[d]:
        lo, hi = BUNDLE["feature_ranges"][d][f]
        if f == "prev_gpa":
            lo, hi, default = 0.0 if d == "university" else 1.0, SCALE[d], round(0.75 * SCALE[d], 2)
        elif f == "family_income":
            lo, default = 0, float(BUNDLE["income_median"][SOURCE[d]])
        else:
            default = float(BUNDLE["medians"][d][f])
        if f == "attendance_pct":
            lo, hi = 0, 100
        if f == "study_hours_daily":
            lo = 0
        kind = "choice" if f in CHOICES else ("bool" if f in sc.BINARY else "number")
        out.append({"name": f, "label": LABELS[f], "type": kind, "min": lo, "max": hi,
                    "default": int(round(default)) if f in INTEGER or kind == "bool" else round(default, 2),
                    "choices": CHOICES.get(f), "step": 1 if f in INTEGER else (0.01 if f == "prev_gpa" else (500 if f == "family_income" else 0.5)),
                    "core": f in BASE_FIELDS, "actionable": f in sc.ACTION[d], "required": f in BASE_FIELDS or f in sc.ACTION[d]})
    return out


FIELDS = {d: field_list(d) for d in SOURCE}


def build_row(d, values):
    """Validates raw form values and returns one full feature row (Series)."""
    if d not in SOURCE:
        raise HTTPException(422, "domain must be 'university' or 'school'")
    raw = {}
    for f in FIELDS[d]:
        v = values.get(f["name"])
        if v is None or v == "":
            if f["required"]:
                raise HTTPException(422, f"'{f['label']}' is required")
            v = f["default"]
        try:
            v = float(v)
        except (TypeError, ValueError):
            raise HTTPException(422, f"'{f['label']}' must be a number")
        if not math.isfinite(v) or not (f["min"] - 1e-9 <= v <= f["max"] + 1e-9):
            raise HTTPException(422, f"'{f['label']}' must be between {f['min']:g} and {f['max']:g}")
        raw[f["name"]] = v
    df = pd.DataFrame([{**raw, "source": SOURCE[d], "domain": d, "log_family_income": np.log1p(raw["family_income"])}])
    df = sc.add_derived(df, BUNDLE["prev_ecdf"])
    df[sc.WIDE] = df[sc.WIDE].astype(float)
    return df


def summary(df, d):
    p = CARE.predict(df)
    lo, hi = BUNDLE["conformal"].interval(p, df.domain)
    gpa = lambda q: float(BUNDLE["target_ecdf"].inverse(q, df.source)[0])
    return {"percentile": float(p[0]), "low": float(lo[0]), "high": float(hi[0]), "gpa": gpa(p), "gpa_low": gpa(lo), "gpa_high": gpa(hi),
            "scale": SCALE[d], "at_risk": bool(p[0] < BUNDLE["risk_threshold"][d]), "risk_threshold": BUNDLE["risk_threshold"][d]}


def shown(c, row):
    """The student's own answer as text, for the SHAP labels."""
    if c == "log_family_income":
        return f"{row['family_income']:,.0f}"
    if c == "prev_gpa_pct":
        return f"{row['prev_gpa']:g} (rank {row[c] * 100:.0f})"
    v = float(row[c])
    if c in CHOICES:
        return next((t for k, t in CHOICES[c] if k == v), f"{v:g}")
    return ("Yes" if v >= 0.5 else "No") if c in sc.BINARY else f"{v:g}"


class StudentIn(BaseModel):
    domain: str
    values: dict


class BatchIn(BaseModel):
    domain: str
    csv_text: str


app = FastAPI(title="CARE-Recourse")


@app.get("/api/schema")
def schema():
    return {"fields": FIELDS, "scale": SCALE, "reliable": BUNDLE["reliable_domains"],
            "test": {d: META["test"][d]["CARE (proposed)"] for d in SOURCE}}


@app.post("/api/simulate")
def simulate(s: StudentIn):
    return summary(build_row(s.domain, s.values), s.domain)


@app.post("/api/predict")
def predict(s: StudentIn):
    df = build_row(s.domain, s.values)
    out = summary(df, s.domain)
    phi, base = sc.care_shap(CARE, df)
    cols = sc.CORE + sc.RICH[s.domain]
    contrib = phi.iloc[0][cols]
    order = contrib.abs().sort_values(ascending=False).index
    top = [{"name": c, "label": f"{LABELS[c]}: {shown(c, df.iloc[0])}", "value": float(contrib[c]), "actionable": c in sc.ACTION[s.domain]}
           for c in order[:9]]
    out.update({"base": float(base[0]), "shap": top, "other": float(contrib[order[9:]].sum())})
    return out


@app.post("/api/recourse")
def recourse(s: StudentIn):
    df = build_row(s.domain, s.values)
    if s.domain not in BUNDLE["reliable_domains"]:
        return {"status": "unreliable", "options": []}
    with LOCK:
        p0, cands, info = sc.generate_recourse(df.iloc[0], BUNDLE, n_cfs=8, seed=0, method="dice")
    if info["max_gain"] < 0.02:
        return {"status": "none_reachable", "options": [], "max_gain": info["max_gain"]}
    opts, row = [], df.iloc[0]
    if len(cands):
        for _, c in cands[cands.accepted].head(4).iterrows():
            changes = {k: float(c[k]) for k in sc.ACTION[s.domain] if k in c and abs(float(c[k]) - float(row[k])) > 1e-9}
            opts.append({"actions": sc.describe(row, c, s.domain), "changes": changes, "predicted": float(c.pred), "gain": float(c.gain),
                         "gain_models": float(c.gain_mean_baselines), "agreement": int(c.consensus), "effort": float(c.effort)})
    return {"status": "ok" if opts else "none_accepted", "options": opts, "max_gain": info["max_gain"],
            "target_gain": info["target_gain"], "generated": int(len(cands))}


@app.get("/api/template/{domain}")
def template(domain: str):
    if domain not in SOURCE:
        raise HTTPException(404, "unknown domain")
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(["student_id"] + [f["name"] for f in FIELDS[domain]])
    w.writerow(["S001"] + [f["default"] for f in FIELDS[domain]])
    return PlainTextResponse(buf.getvalue(), media_type="text/csv",
                             headers={"Content-Disposition": f"attachment; filename=template_{domain}.csv"})


@app.post("/api/batch")
def batch(b: BatchIn):
    if b.domain not in SOURCE:
        raise HTTPException(422, "domain must be 'university' or 'school'")
    if len(b.csv_text) > 2_000_000:
        raise HTTPException(413, "file is larger than 2 MB")
    rows = list(csv.DictReader(io.StringIO(b.csv_text.lstrip("﻿"))))
    if not rows:
        raise HTTPException(422, "no data rows found")
    if len(rows) > MAX_BATCH:
        raise HTTPException(422, f"at most {MAX_BATCH} rows per upload")
    good, errors, results = [], [], []
    for i, r in enumerate(rows, start=2):
        sid = (r.get("student_id") or f"row {i}")[:60]
        try:
            good.append((sid, build_row(b.domain, r)))
        except HTTPException as e:
            errors.append({"row": i, "student_id": sid, "error": e.detail})
    for sid, df in good:
        s = summary(df, b.domain)
        results.append({"student_id": sid, **{k: s[k] for k in ("percentile", "low", "high", "gpa", "at_risk")}})
    results.sort(key=lambda x: x["percentile"])
    return {"results": results, "errors": errors}


@app.get("/api/model-card")
def model_card():
    fair = pd.read_csv(ROOT / "outputs" / "tables" / "fairness_groups.csv")
    fair = fair[(fair.Model == "CARE (proposed)")][["Group", "n", "MAE", "At-risk recall", "Interpretable"]].round(3)
    checks = pd.read_csv(ROOT / "outputs" / "tables" / "posthoc_university_checks.csv")
    return {"test": META["test"], "best_single": META["best_single_university"], "conformal": META["conformal"],
            "rows": META["rows"], "split": META["split"], "fairness": fair.to_dict("records"), "checks": checks.to_dict("records")}


@app.get("/")
def index():
    return FileResponse(Path(__file__).parent / "static" / "index.html")


app.mount("/static", StaticFiles(directory=Path(__file__).parent / "static"), name="static")
