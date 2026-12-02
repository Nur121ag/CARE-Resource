"""Builds report/CARE_Recourse_Report.docx. All result tables are read from outputs/tables.

Run:  uv run --with python-docx python report/build_report.py
"""
import json
import os
import re
from importlib.metadata import version

import pandas as pd
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
T = lambda f: pd.read_csv(os.path.join(ROOT, "outputs", "tables", f))
FIG = lambda f: os.path.join(ROOT, "outputs", "figures", f)
META = json.load(open(os.path.join(ROOT, "outputs", "metadata.json"), encoding="utf-8"))
TITLE = "CARE-Recourse: Calibrated, Agreement-Checked, Reachable and Explained Recourse for Student Performance"

# ------------------------------------------------------------------ numbers used in the text
res = T("test_results.csv"); R = lambda m, d="university": res[(res.Model == m) & (res.Domain == d)].iloc[0]
CARE = "CARE (proposed)"
S, RF, PREV = R(CARE), R("Random Forest"), R("Previous GPA only")
boot = T("paired_bootstrap.csv"); BU = boot[boot.Domain == "university"].set_index("CARE vs")
abl = T("ablation.csv"); AU = abl[abl.Domain == "university"].set_index("Model")
conf = T("conformal_coverage.csv").set_index("Domain")
gate = T("reliability_gate.csv").set_index("Domain")
flow = T("university_record_flow.csv")
chk = T("posthoc_university_checks.csv").set_index("Check")
rec = T("posthoc_recourse_by_domain.csv").set_index("Domain")
cands = T("recourse_candidates.csv")
blocks = T("posthoc_university_file_audit.csv"); sch = T("school_file_audit.csv")
tr = T("cross_domain_transfer_summary.csv")
fg = T("fairness_groups.csv"); fgap = T("fairness_gaps.csv").set_index("Model")
cvs = T("repeated_cv_summary.csv"); cvs.columns = ["Model"] + list(cvs.columns[1:]); CV = cvs.set_index("Model")
sens = T("sensitivity_subsets.csv"); SE = lambda sub, m: sens[(sens.Subset == sub) & (sens.Model == m)].iloc[0]
ncore = AU.loc["- residual experts (core stack only)"]
n_all, n_val, n_pl = len(cands), int(cands.valid.sum()), int((cands.valid & cands.plausible).sum())
n_ag = int((cands.valid & cands.plausible & (cands.consensus >= 3)).sum()); n_acc = int(cands.accepted.sum())
f2, f3 = (lambda x: f"{x:.2f}"), (lambda x: f"{x:.3f}")
pc = lambda x: f"{100 * x:.1f}%"

# ------------------------------------------------------------------ document helpers
doc = Document()
FONT = "Times New Roman"
st = doc.styles
st["Normal"].font.name, st["Normal"].font.size = FONT, Pt(12)
st["Normal"].element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
st["Normal"].paragraph_format.line_spacing, st["Normal"].paragraph_format.space_after = 1.5, Pt(8)
for n, size, before, after in (("Heading 1", 20, 0, 18), ("Heading 2", 15, 16, 8), ("Heading 3", 13, 12, 6)):
    s = st[n]
    s.font.name, s.font.size, s.font.bold, s.font.color.rgb = FONT, Pt(size), True, RGBColor(0, 0, 0)
    s.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        s.element.rPr.rFonts.attrib.pop(qn(a), None)
    s.paragraph_format.space_before, s.paragraph_format.space_after, s.paragraph_format.keep_with_next = Pt(before), Pt(after), True
st["Heading 1"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
for n in ("Figure Caption", "Table Caption", "Front Heading"):
    s = st.add_style(n, WD_STYLE_TYPE.PARAGRAPH)
    s.base_style = st["Normal"]
    s.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    s.font.size = Pt(16 if n == "Front Heading" else 11)
    s.font.bold = n == "Front Heading"
    s.paragraph_format.line_spacing = 1.15
st["Table Caption"].paragraph_format.keep_with_next = True
st["Table Caption"].paragraph_format.space_before = Pt(8)
st["Figure Caption"].paragraph_format.space_after = Pt(14)


def runs(p, text):
    """**bold**, *italic*, [[placeholder]] (highlighted)."""
    for part in re.split(r"(\*\*.+?\*\*|\*.+?\*|\[\[.+?\]\])", text):
        if part.startswith("**"):
            p.add_run(part[2:-2]).bold = True
        elif part.startswith("[["):
            p.add_run("[" + part[2:-2] + "]").font.highlight_color = WD_COLOR_INDEX.YELLOW
        elif part.startswith("*"):
            p.add_run(part[1:-1]).italic = True
        elif part:
            p.add_run(part)
    return p


def P(text, align=WD_ALIGN_PARAGRAPH.JUSTIFY, style=None, after=None):
    p = runs(doc.add_paragraph(style=style), text)
    p.alignment = align
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    return p


def C(text, size=12, bold=False, after=6):
    p = runs(doc.add_paragraph(), text)
    p.alignment, p.paragraph_format.space_after, p.paragraph_format.line_spacing = WD_ALIGN_PARAGRAPH.CENTER, Pt(after), 1.15
    for r in p.runs:
        r.font.size, r.bold = Pt(size), bold or r.bold
    return p


def L(items, style="List Bullet"):
    for t in items:
        p = runs(doc.add_paragraph(style=style), t)
        p.alignment, p.paragraph_format.space_after = WD_ALIGN_PARAGRAPH.JUSTIFY, Pt(4)


def field(p, code, text="Update this field in Word"):
    for kind in ("begin", None, "separate", "text", "end"):
        r = p.add_run()
        if kind is None:
            e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = code
        elif kind == "text":
            r.text = text
            continue
        else:
            e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), kind)
        r._r.append(e)


chap = [0]; nfig, ntab = {}, {}
def H1(title):
    chap[0] += 1
    c = C(f"Chapter {chap[0]}", 16, True, 6).paragraph_format
    c.keep_with_next, c.page_break_before = True, chap[0] > 1
    doc.add_heading(title, 1)


def H2(t): doc.add_heading(t, 2)
def H3(t): doc.add_heading(t, 3)


def figure(path, caption, width=15.2):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next, p.paragraph_format.space_after, p.paragraph_format.line_spacing = True, Pt(4), 1.0
    p.add_run().add_picture(path, width=Cm(width))
    nfig[chap[0]] = nfig.get(chap[0], 0) + 1
    P(f"Figure {chap[0]}.{nfig[chap[0]]}: {caption}", WD_ALIGN_PARAGRAPH.CENTER, "Figure Caption")


def table(head, rows, caption, widths=None, size=10):
    ntab[chap[0]] = ntab.get(chap[0], 0) + 1
    P(f"Table {chap[0]}.{ntab[chap[0]]}: {caption}", WD_ALIGN_PARAGRAPH.CENTER, "Table Caption")
    t = doc.add_table(rows=1, cols=len(head)); t.style, t.alignment = "Table Grid", WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    widths = widths or [15.6 / len(head)] * len(head)
    def fill(cell, text, bold, right):
        cell.text = ""
        p = runs(cell.paragraphs[0], str(text)); p.paragraph_format.space_after, p.paragraph_format.line_spacing = Pt(1), 1.05
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if right else WD_ALIGN_PARAGRAPH.LEFT
        for r in p.runs:
            r.font.size = Pt(size); r.bold = True if bold else r.bold
    isnum = lambda x: bool(re.fullmatch(r"[-+−]?[\d,.]+%?( .*)?|–|\[.*\]|< 0\.0+1", str(x)))
    for i, h in enumerate(head):
        fill(t.rows[0].cells[i], h, True, i > 0 and all(isnum(r[i]) for r in rows))
        sh = OxmlElement("w:shd"); sh.set(qn("w:val"), "clear"); sh.set(qn("w:fill"), "E7ECEF"); t.rows[0].cells[i]._tc.get_or_add_tcPr().append(sh)
    rep = OxmlElement("w:tblHeader"); rep.set(qn("w:val"), "true"); t.rows[0]._tr.get_or_add_trPr().append(rep)
    for r in rows:
        cells = t.add_row().cells
        for i, v in enumerate(r):
            fill(cells[i], v, False, i > 0 and isnum(v))
    for k, row in enumerate(t.rows):
        if len(t.rows) <= 16 and k < len(t.rows) - 1:
            for cell in row.cells:
                for para in cell.paragraphs:
                    para.paragraph_format.keep_with_next = True
        cs = OxmlElement("w:cantSplit"); row._tr.get_or_add_trPr().append(cs)
        for i, w in enumerate(widths):
            row.cells[i].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)


def page_numbers(section, fmt, start=1):
    section.footer.is_linked_to_previous = False
    p = section.footer.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    field(p, "PAGE", "1")
    pg = OxmlElement("w:pgNumType"); pg.set(qn("w:fmt"), fmt); pg.set(qn("w:start"), str(start)); section._sectPr.append(pg)


def layout(s):
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin, s.right_margin, s.top_margin, s.bottom_margin = Cm(3), Cm(2.4), Cm(2.6), Cm(2.4)


# ------------------------------------------------------------------ cover
layout(doc.sections[0])
C("", 12, after=30); C(TITLE, 20, True, 30); C("By", 13, after=14)
C("[[Student name 1]]", 14, True, 2); C("[[Student ID 1]]", 12, after=12); C("[[Student name 2]]", 14, True, 2); C("[[Student ID 2]]", 12, after=34)
C("FINAL YEAR DESIGN PROJECT REPORT", 15, True, 16)
C("This report is presented in partial fulfillment of the requirements for the degree of Bachelor of Science in Computer Science and Engineering", 12, after=30)
C("Supervised by", 12, after=4); C("[[Supervisor name]]", 13, True, 2); C("[[Designation]]", 12, after=30)
C("DAFFODIL INTERNATIONAL UNIVERSITY", 15, True, 4); C("Dhaka, Bangladesh", 12, after=4); C("[[Month Year]]", 12)

# ------------------------------------------------------------------ front matter
sec = doc.add_section(WD_SECTION.NEW_PAGE); layout(sec); page_numbers(sec, "lowerRoman")
front = lambda t: P(t, WD_ALIGN_PARAGRAPH.CENTER, "Front Heading", 14)
front("APPROVAL")
P(f"This project titled **{TITLE}**, submitted by [[Student name 1]] and [[Student name 2]] to the Department of Computer Science and Engineering, Daffodil International University, has been accepted as satisfactory for the partial fulfillment of the requirements for the degree of B.Sc. in Computer Science and Engineering and approved as to its style and contents. The presentation was held on [[date]].")
C("BOARD OF EXAMINERS", 13, True, 24)
for x in ("Board Chairman", "Internal Examiner 1", "Internal Examiner 2", "External Examiner"):
    P("______________________________", WD_ALIGN_PARAGRAPH.LEFT, after=0); P(f"[[Name]], **{x}**", WD_ALIGN_PARAGRAPH.LEFT, after=0); P("[[Designation and department]]", WD_ALIGN_PARAGRAPH.LEFT, after=22)
doc.add_page_break(); front("DECLARATION")
P("We hereby declare that this project has been done by us under the supervision of [[Supervisor name]], Department of Computer Science and Engineering, Daffodil International University. We also declare that neither this project nor any part of it has been submitted elsewhere for the award of any degree or diploma. [[To be read and confirmed by the students before signing; add the department's statement on the use of AI tools if one is required.]]")
for x in ("Supervised by: [[Supervisor name]]", "Submitted by: [[Student name 1, ID]]", "Submitted by: [[Student name 2, ID]]"):
    P("", after=20); P("______________________________", WD_ALIGN_PARAGRAPH.LEFT, after=0); P(x, WD_ALIGN_PARAGRAPH.LEFT)
doc.add_page_break(); front("ACKNOWLEDGEMENTS"); P("[[To be written by the students.]]")
doc.add_page_break(); front("ABSTRACT")
P(f"Student performance models are often judged by a single accuracy score, and their advice is rarely checked. This project presents CARE-Recourse, a system that predicts a student's standing, explains the prediction, attaches a 90% range to it, and proposes only those behavioural changes that pass several checks. Five algorithms (Ridge, Random Forest, XGBoost, LightGBM and CatBoost) were tuned and compared with the proposed model, which combines a shared stacked ensemble with a residual expert for each student group. A record-level audit linked the two university files and removed filled-in and unconfirmed grades, leaving {META['rows']['University']:,} university and {META['rows']['School']:,} school records. On the held-out university test set (n = 142), CARE reached a mean absolute error of {f3(S.MAE)} on the percentile scale, R² {f2(S.R2)} and an at-risk AUC of {f3(S.AUC)}. It was clearly better than previous GPA alone, Ridge and a conventional GPA/scale pipeline, but not distinguishable from the tuned tree models; Random Forest had the lowest error ({f3(RF.MAE)}). The residual experts were the one component with a clear benefit. The 90% ranges covered {pc(conf.loc['university','Mondrian coverage'])} of university and {pc(conf.loc['school','Mondrian coverage'])} of school students. School performance was barely predictable (R² {f2(R(CARE,'school').R2)}). Of {n_all} generated changes, {n_acc} passed all filters. A later audit showed that the university file changes part-way through and that a model trained on one part transfers poorly to the other, so the scores do not represent accuracy on new students. The main lessons are the value of label auditing, calibrated ranges and filtered advice, and the limits of high scores on a single survey file.")
P("**Keywords:** student performance, explainable AI, SHAP, counterfactual explanations, conformal prediction, data quality.")
doc.add_page_break(); front("TABLE OF CONTENTS"); field(doc.add_paragraph(), r'TOC \o "1-3" \h \z \u')
doc.add_page_break(); front("LIST OF FIGURES"); field(doc.add_paragraph(), r'TOC \h \z \t "Figure Caption,1"')
P("", after=10); front("LIST OF TABLES"); field(doc.add_paragraph(), r'TOC \h \z \t "Table Caption,1"')
sec = doc.add_section(WD_SECTION.NEW_PAGE); layout(sec); page_numbers(sec, "decimal")

# ------------------------------------------------------------------ chapter 1
H1("Introduction")
H2("1.1 Introduction")
P("Universities and schools collect information about attendance, study habits and grades, and machine learning can turn it into an early estimate of performance. An estimate is useful only if it can be trusted and acted on. Three questions decide that: how certain is the prediction, why was it made, and which changes, if any, are worth suggesting? This project builds and evaluates a system that answers all three.")
P("The system is called **CARE-Recourse**. The letters name the four checks behind its advice: predictions are **calibrated** with a 90% range (Section 3.7), recommendations must be **agreement-checked** across several models (Section 3.9), targets are limited to what is **reachable** for the student (Section 3.9), and every prediction is **explained** (Section 3.8).")
H2("1.2 Motivation")
L(["**A single number hides uncertainty.** Two students can receive the same predicted GPA although the model is far less certain about one of them.",
   "**Advice from one model can be an artefact.** A counterfactual shows what would change one model's output. Another equally accurate model may disagree.",
   "**Scores depend on data quality.** Duplicates, filled-in values and changes in how data were recorded can raise a test score without making the model more useful.",
   "**Different student groups answer different questions.** Keeping only the common questions throws away information."])
H2("1.3 Objectives")
L(["To audit and harmonize the survey files into a documented analysis dataset.",
   "To tune and compare five machine learning algorithms against simple references.",
   "To design and evaluate a model that combines shared and group-specific information.",
   "To attach calibrated 90% ranges to predictions and explain them with SHAP.",
   "To generate counterfactual changes and keep only those that pass feasibility, plausibility and agreement checks.",
   "To deliver the system as a web application for students and advisors."], "List Number")
H2("1.4 Methodology")
P("The work follows a protocol fixed before the final run. Records are linked and cleaned, near-duplicates are removed, and the data are split once into training, validation and test sets. Models are tuned on training data. Validation data are used only for decision thresholds, calibration of ranges and a reliability check. The test set is used for one final evaluation. Differences between models are judged with paired bootstrap intervals and repeated cross-validation rather than by rank order.")
H2("1.5 Project Outcome")
L(["A cleaned dataset with a documented record flow and data audit.",
   "One reproducible notebook containing the complete experiment.",
   "The CARE model with calibrated ranges, exact SHAP attribution and filtered recourse.",
   "A web application with prediction, explanation, options, what-if simulation, class lists and a model card.",
   "A measured account of what worked and what did not."])
H2("1.6 Organization of the Report")
P("Chapter 2 reviews the background and related work. Chapter 3 describes the data, the proposed method and the system design. Chapter 4 reports implementation and results. Chapter 5 discusses standards, impact and engineering aspects. Chapter 6 concludes with limitations and future work.")

# ------------------------------------------------------------------ chapter 2
H1("Background")
H2("2.1 Introduction")
P("This chapter introduces the techniques used in the project, reviews related studies and states the gap addressed.")
H2("2.2 Key Concepts")
H3("2.2.1 Prediction models")
P("Ridge regression is a regularized linear model and serves as a transparent baseline. Random Forest averages many decision trees grown on resampled data [1]. XGBoost [2], LightGBM [3] and CatBoost [4] are gradient boosting systems that add trees one after another to correct earlier errors. Stacking combines several models through a second-level learner [5]. Hyper-parameters are tuned with Optuna [6].")
H3("2.2.2 Conformal prediction")
P("Conformal prediction turns the errors observed on calibration data into ranges with a stated coverage, without assuming a particular error distribution [7], [8]. Calibrating separately within groups (Mondrian conformal prediction) aims at the stated coverage inside every group.")
H3("2.2.3 SHAP")
P("SHAP assigns every feature a share of a prediction so that the shares sum to the difference between the prediction and a base value [9]. It describes the model and does not show that a feature causes the outcome.")
H3("2.2.4 Counterfactual explanations and recourse")
P("A counterfactual explanation states what would have to differ for a model to give another output [10]. DiCE generates several diverse counterfactuals [11]. Useful properties include validity, proximity, sparsity, plausibility and actionability [12].")
H2("2.3 Literature Review")
P("Nagy and Molontay proposed interpretable dropout prediction aimed at personalized intervention [13]. Nnadi et al. applied explainable AI to student adaptability prediction [14]. Çavuş and Kuzilek studied how balancing techniques affect counterfactual explanations of student success models [15] and benchmarked counterfactual methods for actionability [16]. Ujkani et al. used explainable AI for course success prediction and early identification of at-risk students [17]. Talamás-Carvajal et al. examined behavioural differences in student groups under intervention [18]. Afzaal et al. studied informative feedback and explainable recommendations for self-regulation [19]. Warren et al. compared categorical and continuous features in counterfactual explanations [20]. Lee et al. used explainable AI to investigate bias in student performance prediction [21].")
table(["Study", "Focus", "Relevance to this project"], [
    ["Nagy and Molontay [13]", "Interpretable dropout prediction", "Explanation in support of intervention"],
    ["Nnadi et al. [14]", "Student adaptability with explainable AI", "Explaining educational predictions"],
    ["Çavuş and Kuzilek [15]", "Balancing and counterfactuals", "Data choices affect counterfactual quality"],
    ["Çavuş and Kuzilek [16]", "Benchmark of counterfactual methods", "Actionability differs between methods"],
    ["Ujkani et al. [17]", "Course success and at-risk students", "Early identification"],
    ["Talamás-Carvajal et al. [18]", "Behaviour under intervention", "Differences need validation"],
    ["Afzaal et al. [19]", "Explainable feedback", "Presenting recommendations"],
    ["Warren et al. [20]", "Feature types in counterfactuals", "Mixed survey features"],
    ["Lee et al. [21]", "Bias in performance prediction", "Auditing groups"],
    ["Verma et al. [12]", "Review of recourse", "Evaluation properties"]], "Summary of the literature reviewed", [4.3, 5.6, 5.7])
H2("2.4 Gap Analysis")
P("The studies above cover prediction, explanation, counterfactuals and feedback, usually one or two at a time. Within the reviewed work, less attention is paid to checking recourse against several models, to reporting calibrated ranges next to advice, and to auditing whether survey labels support the reported scores. This project addresses these three points together. It does not claim that no other work has done so.")
H2("2.5 Summary")
P("The chapter introduced the methods and related studies. The next chapter presents the data and the proposed method.")

# ------------------------------------------------------------------ chapter 3
H1("Research Methodology")
H2("3.1 Overview")
P("Figure 3.1 shows the complete method, from the survey files to the filtered recommendations.")
figure(FIG("diagram_method.png"), "Overall methodology of CARE-Recourse", 13.6)
H2("3.2 Data")
H3("3.2.1 Data sources")
P("The survey data were collected by the project team. [[Add: collection period, institutions, how respondents were recruited, questionnaire form, number of responses received, consent procedure, and who produced each file version.]] Three files were used.")
table(["File", "Rows", "Content", "Role"], [
    ["Students_Performance_data_set.xlsx", "1,194", "University students, 31 fields, GPA out of 4.00", "University source"],
    ["classified_dataset.csv", "894", "The same university survey with a derived category", "Label verification only"],
    ["cleaned_dataset.csv", "1,504", "School students, 20 fields, GPA out of 5.00", "School source"]], "Survey files", [5.8, 1.6, 5.2, 3.0])
H3("3.2.2 Record linkage")
P("The two university files were linked one-to-one by the number of identical answers over 25 fields, using the Hungarian assignment algorithm. All 894 rows of the smaller file matched a row of the larger one with 20 to 25 equal fields, and the two files list the matched rows in almost the same order. They are therefore treated as one source, and the smaller file is used to check labels.")
H3("3.2.3 Cleaning rules")
P("The larger file contains 140 rows with the repeated pair previous SGPA 2.68 and CGPA 3.15. In other rows a CGPA that is blank, zero or impossible in the smaller file appears filled in the larger one, often as a copy of the previous SGPA. Such rows would give the model the answer or a wrong answer, so they are excluded. Table 3.2 lists every step.")
table(["Step", "Records left"], [[(a[0].upper() + a[1:]) if i else "Rows in the university file", f"{n:,}"] for i, (a, n) in enumerate(zip(flow["University records"], flow.n))], "University record flow", [12.4, 3.0])
P(f"In the school file, one row without valid GPAs and one row with an identical answer set were removed, leaving {META['rows']['School']:,} records. Range answers were converted to midpoints, so school study hours and attendance are approximate. Missing family income is replaced by the training-set median of the same source.")
figure(FIG("fig01_record_flow.png"), "University record flow", 14.6)
H3("3.2.4 Data audit")
P(f"Consecutive yearly GPAs of a student should agree. In the school file their Spearman correlation is {f2(sch.rho_last_vs_previous_year.iloc[0])} in the first block of 250 rows and {f2(sch.rho_last_vs_previous_year.iloc[-1])} in the last block (Figure 3.3). The cause cannot be determined from the file. School results are therefore reported separately.")
figure(FIG("fig02_school_audit.png"), "Agreement between yearly GPAs along the school file", 12.6)
d = T("descriptive_by_source.csv").set_index("source")
table(["Property", "University", "School"], [[lab] + [f"{d.loc[z, k]:,.0f}" if k in ("rows", "disability_n", "income") else f"{d.loc[z, k]:,.2f}" for z in ("University", "School")] for lab, k in
      (("Records", "rows"), ("Mean GPA", "gpa_mean"), ("GPA standard deviation", "gpa_std"), ("Daily study hours", "study_h"), ("Attendance (%)", "attendance"),
       ("Share in co-curricular activity", "extracurricular"), ("Share male", "male"), ("Students with a disability", "disability_n"), ("Median family income (BDT)", "income"))],
      "Description of the analysis dataset", [8, 3.6, 3.6])
H2("3.3 Target and Features")
P("The two sources use different grading scales. The target is the student's percentile within the own source, computed from the empirical distribution of the training rows:")
C("*y = F̂ₛ(GPA),   s = source of the student*", 12, after=8)
P("A student is called *at risk* when the GPA lies in the bottom 25% of the own source. Predictions are mapped back to GPA through the inverse distribution for display.")
table(["Block", "Features"], [
    ["Shared (7)", "Gender, disability, log family income, previous GPA (percentile), daily study hours, attendance, co-curricular activity"],
    ["University only (19)", "Age, semester, credits, scholarship, transport, study sessions, learning mode, smartphone, computer, social media hours, English level, probation, suspension, teacher consultation, skill development hours, number of skills, relationship, living with family, health"],
    ["School only (10)", "Class, parental involvement, resource access, missing resources, sleep, teaching quality, institution type, commute, physical activity, tutoring"]], "Feature blocks", [3.8, 11.8])
H2("3.4 Data Split")
P(f"Records were split 70/15/15 with a fixed seed, stratified by source and GPA quintile. No validation or test university record agrees with any training record on more than {META['max_train_heldout_overlap']} of 25 fields.")
sp = T("split_sizes.csv")
table(["Set", "University", "School", "Total"], [[r.iloc[0].capitalize(), f"{r.University:,}", f"{r.School:,}", f"{r.total:,}"] for _, r in sp.iterrows()], "Data split", [4, 3.6, 3.6, 3.6])
H2("3.5 Reference Models")
P("Two simple references show what can be achieved without machine learning: the training median, and a linear model on previous GPA only. Each of the five algorithms is tuned with 25 Optuna trials and three-fold cross-validation on the training set, and evaluated in two versions: trained on both sources together, and on the own source only. A conventional pipeline (GPA divided by scale, shared fields and source indicators) is also included.")
H2("3.6 Proposed CARE Model")
P("The prediction for a student *x* from domain *d* is")
C("*ŷ(x) = Σₘ wₘ fₘ(x_core) + λ_d · g_d(x_core, x_d)*", 12, after=8)
P("The first term is a stacked ensemble of Random Forest, XGBoost, LightGBM and CatBoost on the shared features. The weights *w* are non-negative and learned from out-of-fold predictions. The second term is a LightGBM residual expert for each domain, which learns from that domain's own features what the shared model misses. The factor *λ* is chosen per domain on out-of-fold training predictions.")
P(f"In the final run the learned weights were concentrated on XGBoost and CatBoost, and *λ* was {META['lambda']['university']:g} for the university and {META['lambda']['school']:g} for the school domain.")
H2("3.7 Prediction Ranges and Reliability Gate")
P("For each domain, the 90% half-width is the corresponding quantile of absolute errors on the validation set. The range is the prediction plus or minus this half-width, limited to the percentile scale. A domain is called reliable, and recommendations are offered for it, only if the bootstrap 95% lower bound of validation R² is above zero.")
H2("3.8 Explanation")
P("Because the stacking weights are linear, the SHAP values of CARE are the weighted sum of the base learners' TreeSHAP values plus *λ* times those of the expert. An additivity check confirms that they reproduce the model output.")
H2("3.9 Filtered Recourse")
L(["**Feasible target.** The largest gain reachable inside realistic ranges is estimated first. The requested gain is the smaller of 0.10 and 60% of the reachable gain. Below 0.02, no recommendation is made.",
   "**Generation.** DiCE proposes changes to actionable features only. Each feature has an allowed direction and a maximum step. Gender, disability, income, previous GPA and history are fixed.",
   "**Validity.** CARE must reach the target.",
   "**Plausibility.** A Local Outlier Factor model [22] must accept the changed profile.",
   "**Agreement.** At least three of the five tuned models must predict a gain above 0.02. Four of five is reported as a stricter variant.",
   "**Gain check.** The mean gain of the five models minus one standard deviation must be positive.",
   "**Ranking.** Accepted changes are ordered by gain divided by effort, a weighted and step-normalized distance."], "List Number 2")
P("The five models learned from the same data. Agreement is a robustness check and not evidence that a change would raise a real grade.")
H2("3.10 Evaluation Design")
P("The primary endpoint is the university test MAE. CARE is called better than a model only if the 95% paired-bootstrap interval of the MAE difference excludes zero. Repeated five-fold cross-validation (two repeats) on training and validation rows is tested with the Nadeau–Bengio correction [23]. Groups with fewer than 30 test students are listed but not interpreted.")
P("**Disclosure.** Earlier exploratory runs used a faulty cleaning that left copies of training students in the test set. Three design choices were informed by those runs: tuning the experts, adapting the recourse target, and lowering the agreement rule from four to three of five. The test rows were drawn again after the cleaning was corrected, but most of these students had been seen in the earlier runs, so the test set is not fully untouched.")
H2("3.11 System Design")
P("The application has a browser interface and a FastAPI service that loads the saved model bundle. Inputs are validated on the server. Uploaded class lists are processed in memory and not stored.")
figure(FIG("diagram_dataflow.png"), "Data flow of the web application", 15)
table(["Type", "Requirement"], [
    ["Functional", "Accept a student profile for a university or school student"], ["Functional", "Return predicted GPA, 90% range and risk status"],
    ["Functional", "Show the factors behind the prediction"], ["Functional", "Offer filtered options and a what-if simulation"],
    ["Functional", "Rank an uploaded class list and report rejected rows"], ["Functional", "Show a model card with results and limits"],
    ["Non-functional", "Reject missing, non-numeric and out-of-range input with a clear message"], ["Non-functional", "Work on desktop and mobile widths"],
    ["Non-functional", "Keep student data out of storage"]], "System requirements", [3.6, 12])
H2("3.12 Project Plan and Task Allocation")
P("[[Add the project timeline and each member's tasks.]]")
H2("3.13 Summary")
P("The chapter described the data, the proposed method, the evaluation rules and the system. Results follow in Chapter 4.")

# ------------------------------------------------------------------ chapter 4
H1("Implementation and Results")
H2("4.1 Environment Setup")
v = T("software_versions.csv")
table(["Software", "Version"], [list(r) for r in v.values if r[0] not in ("DiCE",)] + [["DiCE (dice-ml)", version("dice-ml")], ["FastAPI", version("fastapi")]], "Software used", [6, 6])
H2("4.2 Model Comparison")
H3("4.2.1 University test set")
order = res[(res.Domain == "university") & ~res.Model.str.contains("own domain")].sort_values("MAE")
table(["Model", "MAE", "RMSE", "R²", "GPA-MAE", "AUC", "F1"], [[r.Model, f3(r.MAE), f3(r.RMSE), f3(r.R2), f3(r["GPA-MAE"]), f3(r.AUC), f3(r.F1)] for _, r in order.iterrows()],
      "University test results (n = 142)", [5.4, 1.7, 1.7, 1.7, 1.9, 1.7, 1.7])
P(f"Random Forest has the lowest MAE ({f3(RF.MAE)}). CARE reaches {f3(S.MAE)}, which corresponds to {f2(S['GPA-MAE'])} GPA points. Previous GPA alone reaches {f3(PREV.MAE)}. CatBoost has the highest F1 score, closely followed by CARE ({f3(S.F1)}).")
figure(FIG("fig06_model_comparison.png"), "University test results", 15.4)
keep = ["Training median", "Previous GPA only", "Ridge", "Conventional GPA/scale (CatBoost)", "XGBoost", "CatBoost", "LightGBM", "Random Forest"]
table(["CARE compared with", "MAE difference", "95% interval", "Conclusion"], [[k, f"{BU.loc[k,'MAE diff']:+.3f}", f"[{BU.loc[k,'CI low']:+.3f}, {BU.loc[k,'CI high']:+.3f}]", BU.loc[k, "Verdict"]] for k in keep],
      "Paired bootstrap on the university test set (negative values favour CARE)", [5.6, 3, 4, 3.2])
P("CARE is clearly better than the simple references, Ridge and the conventional pipeline. It is not clearly different from any tuned tree model, and the point estimates favour Random Forest and LightGBM. The claim that CARE is more accurate than standard models is therefore not supported.")
table(["Model", "Mean MAE", "SD", "Mean rank"], [[m, f3(r["Mean MAE"]), f3(r.SD), f"{r['Mean rank']:.1f}"] for m, r in CV.iterrows()], "Repeated cross-validation, university MAE", [6, 3, 3, 3])
P(f"Repeated cross-validation gives the same picture. None of the differences between CARE and the four tree models is significant after correction.")
H3("4.2.2 School test set")
so = res[(res.Domain == "school") & ~res.Model.str.contains("own domain")].sort_values("MAE")
table(["Model", "MAE", "R²", "AUC", "F1"], [[r.Model, f3(r.MAE), f3(r.R2), f3(r.AUC), f3(r.F1)] for _, r in so.iterrows()], "School test results (n = 227)", [6.4, 2.2, 2.2, 2.2, 2.2])
P(f"No model predicts school performance well. CARE has the lowest MAE, but its R² is only {f2(R(CARE,'school').R2)}, and no difference from the tree models is clear.")
H3("4.2.3 Sensitivity subsets")
subs = ["all university", "verified in both files", "CGPA differs from previous SGPA"]
table(["Model"] + [f"{s[0].upper() + s[1:]} (n = {int(SE(s, CARE).n)})" for s in subs], [[m] + [f3(SE(s, m).MAE) for s in subs] for m in ("Previous GPA only", "Ridge", "Random Forest", "XGBoost", "LightGBM", "CatBoost", CARE)],
      "University MAE in sensitivity subsets", [4.2, 3.8, 3.8, 3.8])
P("The ordering of the models is stable across the subsets.")
H2("4.3 Ablation")
table(["Variant", "MAE", "R²", "AUC", "CARE minus variant, 95% interval"], [[m.replace("- ", "Without ", 1) if m.startswith("- ") else m, f3(r.MAE), f3(r.R2), f3(r.AUC), r["CARE minus variant: CI"] if isinstance(r["CARE minus variant: CI"], str) else "–"] for m, r in AU.iterrows()],
      "Ablation on the university test set", [6.2, 1.7, 1.7, 1.7, 4.3])
P(f"Removing the residual experts raises the MAE from {f3(S.MAE)} to {f3(ncore.MAE)}, and the interval excludes zero. Stacking, the percentile target and the additional school data show no clear effect on university accuracy; the point estimates without them are slightly better.")
H2("4.4 Cross-Domain Transfer")
table(["Trained on", "Tested on", "Target", "Spearman", "AUC"], [[r.Train, r.Test, r.Setting, f3(r.Spearman), f3(r.AUC)] for _, r in tr.iterrows()], "Transfer between domains (mean of five algorithms)", [3, 3, 4.6, 2.4, 2.4])
P("Transfer between domains is weak. The percentile target gives higher rank metrics than GPA/scale in both directions, but the values remain low in three of the four settings.")
H2("4.5 Prediction Ranges")
table(["Group", "n", "Coverage", "95% interval", "Mean width", "Coverage, one common width"], [[g.capitalize(), str(int(r.n)), pc(r["Mondrian coverage"]), f"[{pc(r['CI low'])}, {pc(r['CI high'])}]", f2(r["Mondrian width"]), pc(r["Global coverage"])] for g, r in conf.iterrows()],
      "Coverage of the 90% ranges on the test set", [2.4, 1.4, 2.4, 3.8, 2.4, 3.2])
P(f"The group-specific ranges are close to the 90% target in both domains. A common width would cover {pc(conf.loc['university','Global coverage'])} of university and {pc(conf.loc['school','Global coverage'])} of school students. School ranges span {f2(conf.loc['school','Mondrian width'])} of the percentile scale on average, which is too wide to guide decisions.")
figure(FIG("fig09_conformal.png"), "Prediction ranges on the test set", 15.6)
P(f"The reliability gate passed the university domain (lower bound {f2(gate.loc['university','95% lower bound'])}). The school domain also passed, by a very narrow margin ({gate.loc['school','95% lower bound']:.4f}), although its test R² is {f2(R(CARE,'school').R2)}. A stricter gate would be needed in practice.")
H2("4.6 SHAP Results")
figure(FIG("fig10_shap_global.png"), "Global feature importance", 15.8)
P(f"Previous GPA is the strongest factor for university students, followed by credits completed and attendance. Actionable features carry {pc(META['care_actionable_shap_share']['university'])} of the total attribution. In the conventional pipeline, source indicators carry {pc(META['conventional_source_shap_share'])}.")
figure(FIG("fig11_shap_beeswarm_university.png"), "SHAP summary for university test students", 12.6)
H2("4.7 Recourse Results")
table(["Stage", "Counterfactuals left"], [["Generated by DiCE", str(n_all)], ["Valid", str(n_val)], ["Plausible", str(n_pl)], ["Agreement of at least 3 of 5 models", str(n_ag)], ["Gain check (accepted)", str(n_acc)]], "Recourse filtering, both domains", [9, 4.4])
ru, rs = rec.loc["university"], rec.loc["school"]
table(["Measure", "University", "School"], [[k, (f"{ru[k]:.0f}" if i < 5 else f"{ru[k]:.3f}"), (f"{rs[k]:.0f}" if i < 5 else f"{rs[k]:.3f}")] for i, k in enumerate(rec.columns)], "Recourse by domain", [9, 3.2, 3.2])
P(f"Of {int(ru['Students queried'])} university students, {int(ru['With an accepted option (3/5)'])} received at least one accepted option, or {int(ru['With an accepted option (4/5)'])} under the stricter rule. Agreement between models is the filter that removes most candidates. The plausibility filter removed no valid candidate and added nothing in this run. The average gain predicted by the five models ({f3(ru['Mean gain 5 models (accepted)'])}) is smaller than the gain predicted by CARE ({f3(ru['Mean gain CARE (accepted)'])}).")
P(f"Some predicted gains are implausibly large, up to {f2(ru['Largest gain CARE'])} on the percentile scale. They reflect associations in the data and must not be presented to students as expected improvements.")
figure(FIG("fig13_recourse_funnel.png"), "Recourse filtering and actions used in accepted options", 15.6)
H2("4.8 Fairness Audit")
fs = fg[fg.Model == CARE]
table(["Group", "n", "At risk", "MAE", "At-risk recall", "Interpreted"], [[r.Group, str(r.n), str(r["n at risk"]), f3(r.MAE), f3(r["At-risk recall"]), "Yes" if r.Interpretable else "No"] for _, r in fs.iterrows()], "CARE on groups of the university test set", [4, 1.8, 2, 2.2, 3, 2.6])
g = fgap.loc[CARE]
P(f"The MAE difference between male and female students is {g.iloc[1]:+.3f} (95% interval {g['CI low']:+.3f} to {g['CI high']:+.3f}), so no clear gap is found. With two test students the disability group cannot be assessed, and the absence of evidence must not be read as fairness.")
H2("4.9 Post-hoc Audit of the University File")
P("The gap between previous GPA alone and the tree models is unusually large. An audit was therefore carried out after the test results were known. Nothing in the experiment was changed.")
table(["Records", "Mean previous GPA", "Mean CGPA", "Correlation", "CGPA equals previous"], [[f"{int(r.block) * 96 + 1}–{int(r.block) * 96 + int(r.n)}", f2(r.previous_gpa_mean), f2(r.cgpa_mean), f2(r.pearson_prev_cgpa), pc(r.cgpa_equals_previous)] for _, r in blocks.iterrows()],
      "University records in file order", [3.2, 3.2, 2.8, 2.8, 3.6])
P("From about record 500 the mean previous GPA falls by about one point while the mean CGPA does not change. In the original spreadsheet the change is located near row 746. Before it, the median difference between CGPA and previous SGPA is 0.00. From that row on it is 1.08, with half of the students between 1.05 and 1.14. The files do not show the reason. [[Add an explanation if the original responses provide one.]]")
table(["Check", "n", "MAE", "R²"], [[k, str(int(r.n)), f3(r.MAE), f3(r.R2)] for k, r in chk.iterrows()], "Post-hoc checks on university records", [9.6, 1.6, 2, 2])
a, b = chk.loc["RF, train on first 480 records -> test on the rest"], chk.loc["RF, train on the rest -> test on first 480 records"]
P(f"The high scores are not caused by repeated GPA pairs. Part of them comes from the model recognizing which part of the file a record belongs to: a linear model on previous GPA improves from R² {f2(chk.loc['Linear, previous GPA only'].R2)} to {f2(chk.loc['Linear, previous GPA + which part of the file'].R2)} when it is told the part. Trained on the first part and tested on the second, a Random Forest reaches R² {f2(a.R2)}; in the other direction {f2(b.R2)}. The reported test scores describe interpolation inside this file and not accuracy on new students.")
H2("4.10 Web Application")
figure(FIG("app/app_prediction.png"), "Prediction and explanation page", 15)
figure(FIG("app/app_options.png"), "Options and what-if simulation", 12)
figure(FIG("app/app_batch.png"), "Class list with demonstration records", 14)
table(["Test", "Result"], [["University and school prediction", "Passed"], ["SHAP values sum to the prediction", "Passed"], ["Options, what-if and reset", "Passed"],
      ["Missing, non-numeric and out-of-range input rejected", "Passed"], ["Class list with one invalid row: valid rows ranked, invalid row reported", "Passed"],
      ["Warning shown for school predictions", "Passed"], ["No horizontal overflow at 375 px width", "Passed"]], "Functional tests of the application", [12, 3])
P("The tests were run with an automated browser script. No user study was carried out.")
H2("4.11 Discussion")
P("Four findings stand out. First, a careful audit changed the conclusions more than any modelling choice: what looked like two university cohorts was one, and many grades were filled in. Second, the domain-specific experts help, while the added complexity of stacking and pooling does not pay off here. Third, group-wise calibrated ranges and agreement filtering are useful because they show when a model should not be trusted. Fourth, a high test score on one survey file says little about new students.")
H2("4.12 Summary")
P("CARE is not clearly different from tuned tree models on the university test set, its ranges are close to their target, and its recommendations are strongly filtered. School data support almost no prediction.")

# ------------------------------------------------------------------ chapter 5
H1("Engineering Standards and Design Challenges")
H2("5.1 Compliance with Standards")
H3("5.1.1 Software standards")
P("The code follows the PEP 8 style guide [24] where practical. Quality is considered along ISO/IEC 25010:2023 characteristics such as functional suitability, reliability and usability [25]; no formal certification was performed.")
H3("5.1.2 Hardware standards")
P("The experiment and application run on an ordinary personal computer without a dedicated accelerator.")
H3("5.1.3 Communication standards")
P("The interface and the service communicate over HTTP with JSON messages. A public deployment would need HTTPS and user authentication, which are not part of this prototype.")
H2("5.2 Impact on Society, Environment and Sustainability")
H3("5.2.1 Impact on life")
P("Early identification can help students receive support sooner. A wrong label can also discourage a student, which is why the system shows ranges and is limited to advising.")
H3("5.2.2 Impact on society and environment")
P("The complete experiment ran in about 20 minutes on a personal computer, so the energy demand is low.")
H3("5.2.3 Ethical aspects")
L(["The system must not be used for grading, admission or disciplinary decisions.", "Protected attributes are never proposed for change, but gender and disability are model inputs; their effect needs continued auditing.",
   "Options are described as changes in predictions, not as promised improvements.", "Class lists are processed in memory and not stored.",
   "[[Confirm the consent statement and ethics approval that apply to the collected data.]]"])
H3("5.2.4 Sustainability plan")
P("The notebook, locked dependencies and shared module make the work reproducible. New data should pass the same linkage and audit steps before retraining.")
H2("5.3 Project Management and Financial Analysis")
P("All software used is free and open source. [[Add the project budget in the department's format.]]")
H2("5.4 Complex Engineering Problem")
table(["Attribute", "How it is addressed"], [
    ["P1 Depth of knowledge", "Ensemble learning, conformal prediction, explainability, counterfactual search and statistical testing"],
    ["P2 Conflicting requirements", "Accuracy against interpretability; helpful advice against cautious filtering"],
    ["P3 Depth of analysis", "Record linkage, protocol, ablation, bootstrap and post-hoc audit"],
    ["P4 Familiarity of issues", "Combining calibrated ranges with multi-model recourse checks"],
    ["P5 Applicable codes", "Data protection, software quality and coding guidelines"],
    ["P6 Stakeholder involvement", "Students, advisors and institutions; no user study yet"],
    ["P7 Interdependence", "Cleaning, modelling, calibration, recourse and interface depend on one another"]], "Mapping with complex engineering problem attributes", [4.6, 11])
table(["Activity", "How it is addressed"], [
    ["A1 Range of resources", "Survey data, open-source libraries, personal computers"], ["A2 Level of interaction", "Coordination between data, modelling and interface work"],
    ["A3 Innovation", "Feasible-target recourse with model agreement on top of calibrated predictions"], ["A4 Consequences", "Risk of mislabelling students, limited by ranges, warnings and usage rules"],
    ["A5 Familiarity", "Extends standard pipelines with audit and reliability steps"]], "Mapping with complex engineering activities", [4.6, 11])
H2("5.5 Summary")
P("The chapter covered standards, impact, ethics and the engineering character of the project.")

# ------------------------------------------------------------------ chapter 6
H1("Conclusion")
H2("6.1 Summary")
P(f"This project built CARE-Recourse, a system that predicts student standing, explains it, attaches 90% ranges and filters recommendations. After auditing the files, {META['rows']['University']:,} university and {META['rows']['School']:,} school records were analysed. CARE reached a university test MAE of {f3(S.MAE)} and R² of {f2(S.R2)}, clearly better than simple references and not clearly different from tuned tree models. The residual experts are the component with a demonstrated benefit. The ranges cover {pc(conf.loc['university','Mondrian coverage'])} and {pc(conf.loc['school','Mondrian coverage'])} of students. The web application delivers prediction, explanation, options, class lists and a model card.")
H2("6.2 Limitations")
L(["The university file changes part-way through, and models transfer poorly between its parts. Accuracy on new students is unknown.",
   "Some grades in the source file were filled in. Rows that could be identified were excluded; 137 of the 956 university records could not be verified against the second file.",
   "School GPAs show little agreement between years in most of the file, and school behaviour is recorded in ranges.",
   "The test set is not fully untouched, because earlier runs informed three design choices.",
   "Hyper-parameters were tuned once on the training rows and kept fixed in cross-validation.",
   "Recommendations are associations learned by models and were not tested with students.",
   "The disability group is too small to audit, and no user study was carried out.",
   "[[Add limits of the sampling when the collection details are known.]]"])
H2("6.3 Future Work")
L(["Compare the files with the original responses and rerun the notebook on confirmed records.", "Collect a new cohort and use it once as an external test set.",
   "Use a stricter reliability gate and a plausibility check that can reject unrealistic profiles.", "Study recommended changes in a supervised pilot with advisors.", "Add authentication and secure deployment."])

# ------------------------------------------------------------------ references
doc.add_heading("References", 1).paragraph_format.page_break_before = True
REFS = [
    "L. Breiman, “Random forests,” Machine Learning, vol. 45, no. 1, pp. 5–32, 2001.",
    "T. Chen and C. Guestrin, “XGBoost: A scalable tree boosting system,” in Proc. 22nd ACM SIGKDD Int. Conf. Knowledge Discovery and Data Mining, pp. 785–794, 2016.",
    "G. Ke et al., “LightGBM: A highly efficient gradient boosting decision tree,” in Advances in Neural Information Processing Systems, vol. 30, 2017.",
    "L. Prokhorenkova, G. Gusev, A. Vorobev, A. V. Dorogush, and A. Gulin, “CatBoost: Unbiased boosting with categorical features,” in Advances in Neural Information Processing Systems, vol. 31, 2018.",
    "D. H. Wolpert, “Stacked generalization,” Neural Networks, vol. 5, no. 2, pp. 241–259, 1992.",
    "T. Akiba, S. Sano, T. Yanase, T. Ohta, and M. Koyama, “Optuna: A next-generation hyperparameter optimization framework,” in Proc. 25th ACM SIGKDD Int. Conf. Knowledge Discovery and Data Mining, pp. 2623–2631, 2019.",
    "V. Vovk, A. Gammerman, and G. Shafer, Algorithmic Learning in a Random World. Springer, 2005.",
    "J. Lei, M. G’Sell, A. Rinaldo, R. J. Tibshirani, and L. Wasserman, “Distribution-free predictive inference for regression,” Journal of the American Statistical Association, vol. 113, no. 523, pp. 1094–1111, 2018.",
    "S. M. Lundberg and S.-I. Lee, “A unified approach to interpreting model predictions,” in Advances in Neural Information Processing Systems, vol. 30, 2017.",
    "S. Wachter, B. Mittelstadt, and C. Russell, “Counterfactual explanations without opening the black box: Automated decisions and the GDPR,” Harvard Journal of Law & Technology, vol. 31, no. 2, pp. 841–887, 2018.",
    "R. K. Mothilal, A. Sharma, and C. Tan, “Explaining machine learning classifiers through diverse counterfactual explanations,” in Proc. 2020 Conf. Fairness, Accountability, and Transparency, pp. 607–617, 2020, doi: 10.1145/3351095.3372850.",
    "S. Verma, V. Boonsanong, M. Hoang, K. E. Hines, J. P. Dickerson, and C. Shah, “Counterfactual explanations and algorithmic recourses for machine learning: A review,” ACM Computing Surveys, vol. 56, no. 12, Art. no. 312, 2024, doi: 10.1145/3677119.",
    "M. Nagy and R. Molontay, “Interpretable dropout prediction: Towards XAI-based personalized intervention,” Int. J. Artificial Intelligence in Education, vol. 34, pp. 274–300, 2024, doi: 10.1007/s40593-023-00331-8.",
    "L. C. Nnadi, Y. Watanobe, M. M. Rahman, and A. M. John-Otumu, “Prediction of students’ adaptability using explainable AI in educational machine learning models,” Applied Sciences, vol. 14, Art. no. 5141, 2024, doi: 10.3390/app14125141.",
    "M. Çavuş and J. Kuzilek, “An effect analysis of the balancing techniques on the counterfactual explanations of student success prediction models,” JMEEP, vol. 15, special issue, pp. 302–317, 2024, doi: 10.21031/epod.1526704.",
    "M. Çavuş and J. Kuzilek, “The actionable explanations for student success prediction models: A benchmark study on the quality of counterfactual methods,” in Joint Proc. HEXED-L3MNGT 2024, CEUR Workshop Proceedings, vol. 3840, pp. 1–10, 2024.",
    "B. Ujkani, D. Minkovska, and N. Hinov, “Course success prediction and early identification of at-risk students using explainable artificial intelligence,” Electronics, vol. 13, no. 21, Art. no. 4157, 2024, doi: 10.3390/electronics13214157.",
    "J. A. Talamás-Carvajal, H. G. Ceballos, and I. Hilliger, “The facts behind the prophecy: Validating a methodology for identifying behavioural differences in higher education student subpopulations under intervention,” Journal of Learning Analytics, vol. 12, no. 2, pp. 211–223, 2025, doi: 10.18608/jla.2025.8553.",
    "M. Afzaal, A. Zia, J. Nouri, and U. Fors, “Informative feedback and explainable AI-based recommendations to support students’ self-regulation,” Technology, Knowledge and Learning, vol. 29, pp. 331–354, 2024, doi: 10.1007/s10758-023-09650-0.",
    "G. Warren, R. M. J. Byrne, and M. T. Keane, “Categorical and continuous features in counterfactual explanations of AI systems,” ACM Trans. Interactive Intelligent Systems, vol. 14, no. 4, Art. no. 28, 2024, doi: 10.1145/3673907.",
    "H. J. Lee, C. Belitz, N. Nasiar, and N. Bosch, “XAI reveals the causes of attention deficit hyperactivity disorder (ADHD) bias in student performance prediction,” in Proc. LAK 2025, pp. 418–428, 2025, doi: 10.1145/3706468.3706521.",
    "M. M. Breunig, H.-P. Kriegel, R. T. Ng, and J. Sander, “LOF: Identifying density-based local outliers,” in Proc. 2000 ACM SIGMOD Int. Conf. Management of Data, pp. 93–104, 2000.",
    "C. Nadeau and Y. Bengio, “Inference for the generalization error,” Machine Learning, vol. 52, no. 3, pp. 239–281, 2003.",
    "G. van Rossum, B. Warsaw, and A. Coghlan, “PEP 8 – Style guide for Python code,” Python Software Foundation, 2001.",
    "ISO/IEC 25010:2023, Systems and Software Engineering – SQuaRE – Product Quality Model, 2nd ed., International Organization for Standardization, 2023."]
for i, r in enumerate(REFS, 1):
    p = P(f"[{i}]  {r}", WD_ALIGN_PARAGRAPH.LEFT, after=5)
    p.paragraph_format.left_indent, p.paragraph_format.first_line_indent, p.paragraph_format.line_spacing = Cm(1), Cm(-1), 1.15

out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "CARE_Recourse_Report.docx")
doc.core_properties.title, doc.core_properties.author = TITLE, ""
doc.save(out)
print("saved", os.path.abspath(out))
