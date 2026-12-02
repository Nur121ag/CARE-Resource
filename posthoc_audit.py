"""Post-hoc audit, written AFTER the test results were seen. It changes nothing in the experiment.

Run:  uv run python posthoc_audit.py
"""
import json
import warnings

import numpy as np
import pandas as pd
from sklearn.ensemble import RandomForestRegressor
from sklearn.linear_model import LinearRegression
from sklearn.metrics import mean_absolute_error, r2_score
from sklearn.model_selection import GroupKFold, KFold, cross_val_predict

from care_core import CORE, UNI_RICH

warnings.filterwarnings("ignore")
T = "outputs/tables/"
P = json.load(open(T + "tuned_hyperparameters.json"))["wide"]["Random Forest"]
d = pd.read_csv("outputs/harmonized_dataset.csv")
u = d[d.domain == "university"].reset_index(drop=True)   # same order as the xlsx file
u["prev_gpa_pct"] = u.prev_gpa.rank(pct=True)
y = u.current_gpa.rank(pct=True).values
X = u[CORE + UNI_RICH]
rf = lambda: RandomForestRegressor(random_state=0, n_jobs=-1, **P)

# 1. change along the file
u["block"] = u.index // 96
blocks = u.groupby("block").apply(lambda g: pd.Series({
    "n": len(g), "previous_gpa_mean": g.prev_gpa.mean(), "cgpa_mean": g.current_gpa.mean(),
    "pearson_prev_cgpa": g.prev_gpa.corr(g.current_gpa), "income_multiple_of_5000": (g.family_income % 5000 == 0).mean(),
    "cgpa_equals_previous": g.same_gpa.mean()})).round(3)
blocks.to_csv(T + "posthoc_university_file_audit.csv")

# 2. what drives the score
cv = KFold(5, shuffle=True, random_state=1)
early = u.index < 480
rows = []
def add(label, yt, p):
    rows.append({"Check": label, "n": len(yt), "MAE": mean_absolute_error(yt, p), "R2": r2_score(yt, p)})
add("RF, random folds", y, cross_val_predict(rf(), X, y, cv=cv))
pair = u.prev_gpa.round(3).astype(str) + "|" + u.current_gpa.round(3).astype(str)
add("RF, students with the same (previous, current) GPA kept together", y,
    cross_val_predict(rf(), X, y, cv=GroupKFold(5), groups=pair))
add("RF, train on first 480 records -> test on the rest", y[~early], rf().fit(X[early], y[early]).predict(X[~early]))
add("RF, train on the rest -> test on first 480 records", y[early], rf().fit(X[~early], y[~early]).predict(X[early]))
Z = pd.DataFrame({"prev": u.prev_gpa, "part": (~early).astype(int)})
Z["inter"] = Z.prev * Z.part
add("Linear, previous GPA only", y, cross_val_predict(LinearRegression(), Z[["prev"]], y, cv=cv))
add("Linear, previous GPA + which part of the file", y, cross_val_predict(LinearRegression(), Z, y, cv=cv))
for nm, m in (("first 480 records", early), ("remaining records", ~early)):
    add(f"Linear, previous GPA only, within {nm}", y[m], cross_val_predict(LinearRegression(), Z.loc[m, ["prev"]], y[m], cv=cv))
    add(f"RF, all features, within {nm}", y[m], cross_val_predict(rf(), X[m], y[m], cv=cv))
checks = pd.DataFrame(rows).round(4)
checks.to_csv(T + "posthoc_university_checks.csv", index=False)

# 3. recourse per domain
q, c = pd.read_csv(T + "recourse_per_student.csv"), pd.read_csv(T + "recourse_candidates.csv")
rec = []
for dom, g in q.groupby("domain"):
    k, a = c[c.domain == dom], c[(c.domain == dom) & c.accepted]
    cur = d.loc[a.student, "attendance_pct"].values
    att = np.abs(a.attendance_pct.fillna(pd.Series(cur, index=a.index)).values - cur) > 1e-9
    rec.append({"Domain": dom, "Students queried": len(g), "With an accepted option (3/5)": int((g.n_accepted > 0).sum()),
                "With an accepted option (4/5)": int((g.n_accepted_strict > 0).sum()), "Candidates": len(k), "Accepted": len(a),
                "Mean gain CARE (accepted)": a.gain.mean(), "Mean gain 5 models (accepted)": a.gain_mean_baselines.mean(),
                "Largest gain CARE": a.gain.max(), "Accepted options that raise attendance": att.mean()})
rec = pd.DataFrame(rec).round(3)
rec.to_csv(T + "posthoc_recourse_by_domain.csv", index=False)
print(blocks.to_string(), "\n\n", checks.to_string(index=False), "\n\n", rec.T.to_string())
