"""Lists spreadsheet rows to check against the original survey forms (Excel row numbers, header = row 1)."""
import os

import numpy as np
import pandas as pd
from scipy.optimize import linear_sum_assignment

os.makedirs("outputs/verification", exist_ok=True)
PV, CG = "What was your previous SGPA?", "What is your current CGPA?"
x = pd.read_excel("data/raw/Students_Performance_data_set.xlsx")
a = pd.read_csv("data/raw/classified_dataset.csv")
a = a[[c for c in a.columns if not c.startswith("Unnamed") and c != "Performance_Category"]]
a.columns = x.columns
text = ["What are the skills do you have ?", "What is you interested area?", "What is your relationship status?",
        "Do you have any health issues?", "Do you use smart phone?", "Do you have personal Computer?"]
cols = [c for c in x.columns if c not in text]
num = set(x.select_dtypes("number").columns) | {CG, PV}


def norm(d):
    return pd.DataFrame({c: pd.to_numeric(d[c], errors="coerce").round(3).fillna(-9).astype(float) if c in num
                         else d[c].astype(str).str.strip().str.lower() for c in cols}).values


A, X = norm(a), norm(x)
ra, rb = linear_sum_assignment(-np.array([(X == r).sum(1) for r in A]))
link = dict(zip(rb, ra))
ca, sa = pd.to_numeric(a[CG], errors="coerce").values, pd.to_numeric(a[PV], errors="coerce").values
CHANGE = 746
rows = []
for i in range(len(x)):
    p, c, issues = x[PV].iloc[i], x[CG].iloc[i], []
    j = link.get(i)
    if p == 2.68 and c == 3.15:
        issues.append("previous SGPA 2.68 and CGPA 3.15 (repeated pair)")
    elif c == 0 or p == 0:
        issues.append("CGPA or previous SGPA is 0")
    if j is not None:
        for name, v, w in (("CGPA", ca[j], c), ("previous SGPA", sa[j], p)):
            if np.isnan(v):
                if w > 0:
                    issues.append(f"{name} is blank in classified_dataset.csv but {w:g} here")
            elif abs(v - w) > 0.05:
                issues.append(f"{name} is {v:g} in classified_dataset.csv but {w:g} here")
    if x["What is your monthly family income?"].iloc[i] == 62488:
        issues.append("family income 62488 (repeated value)")
    if issues:
        rows.append({"xlsx_row": i + 2, "classified_csv_row": "" if j is None else j + 2, "previous_SGPA": p, "CGPA": c,
                     "issue": "; ".join(issues), "correct_previous_SGPA": "", "correct_CGPA": "", "note": ""})
out = pd.DataFrame(rows)
out.to_csv("outputs/verification/university_rows_to_check.csv", index=False)

ok = (x[CG] > 0) & (x[CG] <= 4) & (x[PV] > 0) & ~((x[PV] == 2.68) & (x[CG] == 3.15))
after = pd.Series(np.arange(len(x)) + 2 >= CHANGE)
late = ok & after
sample = x[late].sample(30, random_state=1).index.sort_values()
pd.DataFrame({"xlsx_row": sample + 2, "previous_SGPA": x.loc[sample, PV], "CGPA": x.loc[sample, CG], "form_previous_SGPA": "",
              "form_CGPA": "", "note": ""}).to_csv("outputs/verification/university_second_part_sample.csv", index=False)

b = pd.read_csv("data/raw/cleaned_dataset.csv", encoding="utf-8")
s = b.iloc[600:].sample(30, random_state=1).index.sort_values()
t = b.loc[s, ["gpa_last_year", "gpa_2nd_last_year", "gpa_3rd_last_year"]].copy()
t.insert(0, "csv_row", s + 2)
for c in ("form_last_year", "form_2nd_last_year", "form_3rd_last_year", "note"):
    t[c] = ""
t.to_csv("outputs/verification/school_sample.csv", index=False)

diff = x[CG] - x[PV]
print("rows listed:", len(out)); print(out.issue.str.replace(r"[\d.]+", "#", regex=True).value_counts().head(12).to_string())
for n, m in (("before row 746", ok & ~after), ("from row 746", late)):
    q = diff[m]
    print(n, "n", int(m.sum()), "| CGPA - previous SGPA: median %.2f, middle 50%% %.2f to %.2f, share between 0.8 and 1.3: %.2f"
          % (q.median(), q.quantile(.25), q.quantile(.75), q.between(.8, 1.3).mean()))
print("linked to classified file:", {n: round(float(np.mean([i in link for i in np.where(m)[0]])), 2)
                                     for n, m in (("before", ok & ~after), ("from", late))})
