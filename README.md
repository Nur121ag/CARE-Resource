# CARE-Recourse

**Calibrated, Agreement-Checked, Reachable and Explained Recourse for Student Performance**

Predicts student performance from survey data, explains each prediction with SHAP, gives a 90 % interval, and
proposes filtered "what-if" changes. One university source (956 students) and one school source (1,502 students).

## Data facts that must be stated in the report

* `classified_dataset.csv` and `Students_Performance_data_set.xlsx` contain **the same university students**
  (all 894 rows link one-to-one). They are used as one source.
* The xlsx file has filled-in grades: 140 rows with the pair 2.68 / 3.15, and CGPAs copied from the previous SGPA.
  Those rows are excluded (see `outputs/tables/university_record_flow.csv`).
* The university file changes around usable record 500: the mean previous GPA drops from about 3.3 to 2.2 while the
  mean CGPA stays near 3.3. A model trained on one part transfers poorly to the other. The cause is unknown.
* In the school file, the correlation between a student's yearly GPAs falls from 0.52 to about 0.03 along the file.

## Headline test results (one final evaluation, seed 2026)

| University, n = 142 | MAE (percentile) | R2 | At-risk AUC |
|---|---|---|---|
| Previous GPA only | 0.196 | 0.37 | 0.891 |
| Random Forest (lowest MAE) | 0.084 | 0.84 | 0.970 |
| CARE | 0.091 | 0.83 | 0.967 |

* CARE is **not** more accurate than the tuned tree models (no clear difference in the paired bootstrap).
* Interval coverage: university 93.7 %, school 89.0 % (target 90 %).
* School prediction is very weak (best R2 0.07).
* These scores depend on the mixed university file and must not be presented as accuracy on new students.
* Recourse gains are changes in model predictions, not evidence that a change raises a real GPA.

## Limitations of the procedure

Earlier exploratory runs, with faulty cleaning, informed three design choices and included most of these students.
The test set is therefore re-drawn but not fully untouched. `posthoc_audit.py` was written after seeing the test results.

## Layout and run

`experiment.ipynb` (main run), `care_core.py` (written by the notebook), `posthoc_audit.py`,
`outputs/tables`, `outputs/figures`, `outputs/models/care_bundle.joblib`, `outputs/metadata.json`.

```powershell
uv run jupyter nbconvert --to notebook --execute experiment.ipynb --inplace --ExecutePreprocessor.timeout=-1
```

```powershell
uv run python posthoc_audit.py
```

## Web app

```powershell
uv run python -m uvicorn app.main:app --port 8000
```

Then open http://127.0.0.1:8000

## Report

`report/CARE_Recourse_Report.docx` is built by `report/build_report.py` (tables are read from `outputs/tables`).
Yellow brackets mark details the students must add. Rebuilding overwrites edits made in Word.

```powershell
uv run python report/diagrams.py
```

```powershell
uv run --with python-docx python report/build_report.py
```
