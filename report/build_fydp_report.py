"""Fills the department's FYDP report template with the CARE-Recourse work.

The template (report/template/FYDP Report Template_v2.1.docx) keeps its cover, front matter,
chapter structure, heading numbering and tables. Every number is read from outputs/tables and
outputs/metadata.json, as in build_report.py. Text font: Times New Roman.

Run from the project folder:
    uv run --with python-docx python report/build_fydp_report.py
    powershell -ExecutionPolicy Bypass -File report/update_fields.ps1
The second step lets Word fill in the table of contents, the lists of figures and tables and the
page numbers. Yellow brackets mark details the students must add. Rebuilding overwrites edits
made in Word.
"""
import copy
import json
import os
import re
from importlib.metadata import PackageNotFoundError, version
from xml.sax.saxutils import escape

import pandas as pd
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm
from docx.text.paragraph import Paragraph

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..")
TEMPLATE = os.path.join(HERE, "template", "FYDP Report Template_v2.1.docx")
OUT = os.path.join(HERE, "FYDP_Report.docx")

TITLE = "CARE-Recourse: Calibrated, Agreement-Checked, Reachable and Explained Recourse for Student Performance"
STUDENTS = [("Alif Nur", "0242220005101863")]
SUPERVISOR = ("Nafiz Ahmed Emon", "Lecturer")
CO_SUPERVISOR = ("Dr. Md. Ali Hossain", "Associate Professor")

# ------------------------------------------------------------------ numbers used in the text
T = lambda f: pd.read_csv(os.path.join(ROOT, "outputs", "tables", f))
FIG = lambda f: os.path.join(ROOT, "outputs", "figures", f)
META = json.load(open(os.path.join(ROOT, "outputs", "metadata.json"), encoding="utf-8"))
res = T("test_results.csv")
R = lambda m, d="university": res[(res.Model == m) & (res.Domain == d)].iloc[0]
CARE = "CARE (proposed)"
S, RF, PREV, SS = R(CARE), R("Random Forest"), R("Previous GPA only"), R(CARE, "school")
boot = T("paired_bootstrap.csv"); BU = boot[boot.Domain == "university"].set_index("CARE vs")
abl = T("ablation.csv"); AU = abl[abl.Domain == "university"].set_index("Model")
conf = T("conformal_coverage.csv").set_index("Domain")
gate = T("reliability_gate.csv").set_index("Domain")
flow = T("university_record_flow.csv")
chk = T("posthoc_university_checks.csv").set_index("Check")
rec = T("posthoc_recourse_by_domain.csv").set_index("Domain")
cands = T("recourse_candidates.csv")
recm = T("recourse_metrics.csv").set_index("Set")
blocks = T("posthoc_university_file_audit.csv"); sch = T("school_file_audit.csv")
tr = T("cross_domain_transfer_summary.csv")
fg = T("fairness_groups.csv"); fgap = T("fairness_gaps.csv").set_index("Model")
cvs = T("repeated_cv_summary.csv"); cvs.columns = ["Model"] + list(cvs.columns[1:]); CV = cvs.set_index("Model")
cvt = T("repeated_cv_tests.csv").set_index("CARE vs")
sens = T("sensitivity_subsets.csv"); SE = lambda sub, m: sens[(sens.Subset == sub) & (sens.Model == m)].iloc[0]
link = T("record_linkage.csv").set_index("equal_fields")["count"]
desc = T("descriptive_by_source.csv").set_index("source")
split = T("split_sizes.csv")
ncore = AU.loc["- residual experts (core stack only)"]
n_all, n_val, n_pl = len(cands), int(cands.valid.sum()), int((cands.valid & cands.plausible).sum())
n_ag = int((cands.valid & cands.plausible & (cands.consensus >= 3)).sum()); n_acc = int(cands.accepted.sum())
f2, f3 = (lambda x: f"{x:.2f}"), (lambda x: f"{x:.3f}")
pc = lambda x: f"{100 * x:.1f}%"
NU, NS = META["rows"]["University"], META["rows"]["School"]
ru, rs = rec.loc["university"], rec.loc["school"]
cov = META["recourse"]
TREES = ["LightGBM", "Random Forest", "CatBoost", "XGBoost"]
min_holm = min(cvt.loc[m, "p (Holm)"] for m in TREES)


def pkg_version(name, fallback):
    try:
        return version(name)
    except PackageNotFoundError:
        return fallback


# ------------------------------------------------------------------ XML helpers
FONT = "Times New Roman"
TICK_FONT = "Segoe UI Symbol"
BODY, TAB, CAP = 24, 20, 22            # half-points: 12 pt body, 10 pt tables, 11 pt captions
TEXT_W = 9026                          # text width of the template pages (twips)
FIGNUM, TABNUM, SECNUM, CITES = {}, {}, {}, []


def rpr(sz=BODY, b=False, i=False, hl=None, vert=None, font=FONT, color="000000"):
    x = f'<w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:cs="{font}" w:eastAsia="{font}"/>'
    x += "<w:b/><w:bCs/>" if b else '<w:b w:val="0"/><w:bCs w:val="0"/>'
    x += "<w:i/><w:iCs/>" if i else '<w:i w:val="0"/><w:iCs w:val="0"/>'
    x += f'<w:color w:val="{color}"/><w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>'
    if hl:
        x += f'<w:highlight w:val="{hl}"/>'
    if vert:
        x += f'<w:vertAlign w:val="{vert}"/>'
    return f"<w:rPr>{x}</w:rPr>"


TOK = re.compile(r"(\{[cfts]:[^}]+\}|\\\*|\*\*|\*|\[\[|\]\]|_\{|\^\{|\})")


def resolve(token):
    kind, arg = token[1], token[3:-1]
    if kind == "c":
        keys = [k.strip() for k in arg.split(",")]
        for k in keys:
            if k not in REFS:
                raise KeyError(f"unknown reference {k}")
            if k not in CITES:
                CITES.append(k)
        return ", ".join(f"[{CITES.index(k) + 1}]" for k in keys)
    if kind == "f":
        return f"Figure {FIGNUM[arg]}"
    if kind == "t":
        return f"Table {TABNUM[arg]}"
    return SECNUM[arg]


def runs(text, sz=BODY, b=False, i=False):
    """**bold**, *italic*, [[placeholder]] (yellow), _{sub}, ^{sup}, {c:key} citation,
    {f:label} figure, {t:label} table, {s:label} section number."""
    st = dict(b=False, i=False, hl=None, vert=None)
    stack, out = [], []
    for part in TOK.split(text):
        if not part:
            continue
        if part == "\\*":
            out.append(("*", dict(st)))
        elif part == "**":
            st["b"] = not st["b"]
        elif part == "*":
            st["i"] = not st["i"]
        elif part == "[[":
            st["hl"] = "yellow"; out.append(("[", dict(st)))
        elif part == "]]":
            out.append(("]", dict(st))); st["hl"] = None
        elif part in ("_{", "^{"):
            stack.append(st["vert"]); st["vert"] = "subscript" if part == "_{" else "superscript"
        elif part == "}" and stack:
            st["vert"] = stack.pop()
        elif part.startswith("{") and len(part) > 3 and part[2] == ":":
            out.append((resolve(part), dict(st)))
        else:
            out.append((part, dict(st)))
    xml = ""
    for t, s in out:
        font = TICK_FONT if t == "✓" else FONT
        xml += (f'<w:r>{rpr(sz, b or s["b"], i or s["i"], s["hl"], s["vert"], font)}'
                f'<w:t xml:space="preserve">{escape(t)}</w:t></w:r>')
    return xml


def el(xml):
    return parse_xml(xml.replace("<w:p>", f"<w:p {nsdecls('w')}>", 1) if xml.startswith("<w:p>") else xml)


def para(text, jc="both", sz=BODY, before=0, after=120, line=293, left=100, right=30, hanging=None,
         keep=False, numpr=None, b=False, i=False):
    ppr = "<w:pPr>" + ("<w:keepNext/>" if keep else "") + "<w:widowControl/>"
    if numpr:
        ppr += f'<w:numPr><w:ilvl w:val="{numpr[0]}"/><w:numId w:val="{numpr[1]}"/></w:numPr>'
    ppr += f'<w:spacing w:before="{before}" w:after="{after}" w:line="{line}" w:lineRule="auto"/>'
    ppr += (f'<w:ind w:left="{left}" w:right="{right}" w:hanging="{hanging}"/>' if hanging is not None
            else f'<w:ind w:left="{left}" w:right="{right}" w:firstLine="0"/>')
    ppr += f'<w:jc w:val="{jc}"/>{rpr(sz)}</w:pPr>'
    return el(f"<w:p {nsdecls('w')}>{ppr}{runs(text, sz, b, i)}</w:p>")


CH_NUMID = {1: 7, 2: 6, 3: 5, 4: 4, 5: 3, 6: 2}       # heading numbering list of each chapter


def heading(level, text, chap):
    style, ilvl, ind, sp = (("Heading3", 1, (836, 736), (280, 120)) if level == 2
                            else ("Heading4", 2, (922, 822), (220, 100)))
    return el(f"<w:p {nsdecls('w')}><w:pPr><w:pStyle w:val=\"{style}\"/><w:keepNext/><w:keepLines/>"
              f"<w:numPr><w:ilvl w:val=\"{ilvl}\"/><w:numId w:val=\"{CH_NUMID[chap]}\"/></w:numPr>"
              f"<w:spacing w:before=\"{sp[0]}\" w:after=\"{sp[1]}\"/><w:ind w:left=\"{ind[0]}\" w:hanging=\"{ind[1]}\"/>"
              f"<w:rPr/></w:pPr><w:r><w:t xml:space=\"preserve\">{escape(text)}</w:t></w:r></w:p>")


def caption(kind, number, first, text, keep):
    chap, n = number.split(".")
    r = rpr(CAP)
    seq = f" SEQ {kind} \\r 1 " if first else f" SEQ {kind} "
    ppr = (f"<w:pPr>{'<w:keepNext/>' if keep else ''}<w:widowControl/>"
           f"<w:spacing w:before=\"{160 if kind == 'Table' else 60}\" w:after=\"{80 if kind == 'Table' else 200}\" w:line=\"240\" w:lineRule=\"auto\"/>"
           f"<w:ind w:left=\"0\" w:right=\"0\" w:firstLine=\"0\"/><w:jc w:val=\"center\"/>{r}</w:pPr>")
    xml = (f"<w:p {nsdecls('w')}>{ppr}<w:r>{r}<w:t xml:space=\"preserve\">{kind} {chap}.</w:t></w:r>"
           f"<w:r>{r}<w:fldChar w:fldCharType=\"begin\"/></w:r><w:r>{r}<w:instrText xml:space=\"preserve\">{seq}</w:instrText></w:r>"
           f"<w:r>{r}<w:fldChar w:fldCharType=\"separate\"/></w:r><w:r>{r}<w:t>{n}</w:t></w:r>"
           f"<w:r>{r}<w:fldChar w:fldCharType=\"end\"/></w:r>{runs(': ' + text, CAP)}</w:p>")
    return el(xml)


SPACER = f"<w:p {nsdecls('w')}><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/><w:rPr><w:sz w:val=\"16\"/><w:szCs w:val=\"16\"/></w:rPr></w:pPr></w:p>"
NUMERIC = re.compile(r"[-+−]?\d[\d,]*(\.\d+)?%?|[-+−]?\.\d+|–|-|\[.*\]|✓|Yes|No|Limited|Passed|A|B")


def cell_par(text, sz, b, jc, keep):
    ppr = (f"<w:pPr>{'<w:keepNext/>' if keep else ''}<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/>"
           f"<w:ind w:left=\"0\" w:right=\"0\" w:firstLine=\"0\"/><w:jc w:val=\"{jc}\"/>{rpr(sz)}</w:pPr>")
    return f"<w:p>{ppr}{runs(text, sz, b)}</w:p>"


def new_table(header, rows, widths, sz=TAB, first_col_bold=False, aligns=None):
    total = sum(widths)
    keep_all = len(rows) <= 16
    bd = "".join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                 for s in ("top", "left", "bottom", "right", "insideH", "insideV"))
    xml = (f"<w:tbl {nsdecls('w')}><w:tblPr><w:tblW w:w=\"{total}\" w:type=\"dxa\"/><w:jc w:val=\"center\"/>"
           f"<w:tblBorders>{bd}</w:tblBorders><w:tblLayout w:type=\"fixed\"/><w:tblCellMar><w:top w:w=\"35\" w:type=\"dxa\"/>"
           f"<w:left w:w=\"85\" w:type=\"dxa\"/><w:bottom w:w=\"35\" w:type=\"dxa\"/><w:right w:w=\"85\" w:type=\"dxa\"/></w:tblCellMar>"
           f"<w:tblLook w:val=\"04A0\" w:firstRow=\"1\" w:lastRow=\"0\" w:firstColumn=\"1\" w:lastColumn=\"0\" w:noHBand=\"0\" w:noVBand=\"1\"/></w:tblPr>"
           f"<w:tblGrid>{''.join(f'<w:gridCol w:w=\"{w}\"/>' for w in widths)}</w:tblGrid>")
    for k, row in enumerate([header] + rows):
        hdr = k == 0
        keep = keep_all and k < len(rows)
        xml += f"<w:tr><w:trPr><w:cantSplit/>{'<w:tblHeader/>' if hdr else ''}</w:trPr>"
        for j, (txt, w) in enumerate(zip(row, widths)):
            txt = str(txt)
            jc = "center" if hdr or (j > 0 and NUMERIC.fullmatch(txt)) else "left"
            if aligns and not hdr:
                jc = aligns[j]
            bold = hdr or (first_col_bold and j == 0)
            xml += (f"<w:tc><w:tcPr><w:tcW w:w=\"{w}\" w:type=\"dxa\"/><w:vAlign w:val=\"center\"/></w:tcPr>"
                    + "".join(cell_par(line, sz, bold, jc, keep) for line in txt.split("\n")) + "</w:tc>")
        xml += "</w:tr>"
    return el(xml + "</w:tbl>")


def set_cell(tc, text, sz=TAB, b=False, jc=None, keep=False):
    ps = tc.findall(qn("w:p"))
    old_jc = None
    if ps and ps[0].find(qn("w:pPr")) is not None and ps[0].find(qn("w:pPr")).find(qn("w:jc")) is not None:
        old_jc = ps[0].find(qn("w:pPr")).find(qn("w:jc")).get(qn("w:val"))
    for p in ps:
        tc.remove(p)
    for line in str(text).split("\n"):
        tc.append(el(cell_par(line, sz, b, jc or old_jc or "left", keep).replace("<w:p>", f"<w:p {nsdecls('w')}>", 1)))


def fill_table(tbl, rows, header=None, widths=None, sz=TAB, drop_rows_after=None, tick_center=True):
    trs = tbl.findall(qn("w:tr"))
    proto = copy.deepcopy(trs[1])
    for t in trs[1:]:
        tbl.remove(t)
    keep_all = len(rows) <= 16
    if header:
        for tc, h in zip(trs[0].findall(qn("w:tc")), header):
            set_cell(tc, h, sz, True, "center", keep_all)
    else:
        for tc in trs[0].findall(qn("w:tc")):
            for p in tc.findall(qn("w:p")):
                ppr = p.find(qn("w:pPr"))
                if ppr is not None and ppr.find(qn("w:keepNext")) is not None:
                    ppr.find(qn("w:keepNext")).set(qn("w:val"), "1" if keep_all else "0")
    for k, row in enumerate(rows):
        new = copy.deepcopy(proto)
        for j, (tc, txt) in enumerate(zip(new.findall(qn("w:tc")), row)):
            jc = "center" if (j > 0 and NUMERIC.fullmatch(str(txt))) or (tick_center and str(txt) == "✓") else "left"
            set_cell(tc, txt, sz, False, jc, keep_all and k < len(rows) - 1)
        tbl.append(new)
    if widths:
        grid = tbl.find(qn("w:tblGrid"))
        for gc, w in zip(grid.findall(qn("w:gridCol")), widths):
            gc.set(qn("w:w"), str(w))
        tbl.find(qn("w:tblPr")).find(qn("w:tblW")).set(qn("w:w"), str(sum(widths)))
        for t in tbl.findall(qn("w:tr")):
            for tc, w in zip(t.findall(qn("w:tc")), widths):
                tcw = tc.find(qn("w:tcPr")).find(qn("w:tcW"))
                if tcw is not None:
                    tcw.set(qn("w:w"), str(w)); tcw.set(qn("w:type"), "dxa")
    for t in tbl.findall(qn("w:tr")):
        trpr = t.find(qn("w:trPr"))
        if trpr is None:
            trpr = el(f"<w:trPr {nsdecls('w')}/>"); t.insert(0, trpr)
        if trpr.find(qn("w:cantSplit")) is None:
            trpr.insert(0, el(f"<w:cantSplit {nsdecls('w')}/>"))
    return tbl


# ------------------------------------------------------------------ references (IEEE, numbered by first citation)
REFS = {
    "nagy": "M. Nagy and R. Molontay, “Interpretable dropout prediction: Towards XAI-based personalized intervention,” *Int. J. Artificial Intelligence in Education*, vol. 34, pp. 274–300, 2024, doi: 10.1007/s40593-023-00331-8.",
    "ujkani": "B. Ujkani, D. Minkovska, and N. Hinov, “Course success prediction and early identification of at-risk students using explainable artificial intelligence,” *Electronics*, vol. 13, no. 21, Art. no. 4157, 2024, doi: 10.3390/electronics13214157.",
    "breiman": "L. Breiman, “Random forests,” *Machine Learning*, vol. 45, no. 1, pp. 5–32, 2001.",
    "chen": "T. Chen and C. Guestrin, “XGBoost: A scalable tree boosting system,” in *Proc. 22nd ACM SIGKDD Int. Conf. Knowledge Discovery and Data Mining*, 2016, pp. 785–794.",
    "ke": "G. Ke *et al.*, “LightGBM: A highly efficient gradient boosting decision tree,” in *Advances in Neural Information Processing Systems*, vol. 30, 2017.",
    "prok": "L. Prokhorenkova, G. Gusev, A. Vorobev, A. V. Dorogush, and A. Gulin, “CatBoost: Unbiased boosting with categorical features,” in *Advances in Neural Information Processing Systems*, vol. 31, 2018.",
    "wolpert": "D. H. Wolpert, “Stacked generalization,” *Neural Networks*, vol. 5, no. 2, pp. 241–259, 1992.",
    "akiba": "T. Akiba, S. Sano, T. Yanase, T. Ohta, and M. Koyama, “Optuna: A next-generation hyperparameter optimization framework,” in *Proc. 25th ACM SIGKDD Int. Conf. Knowledge Discovery and Data Mining*, 2019, pp. 2623–2631.",
    "vovk": "V. Vovk, A. Gammerman, and G. Shafer, *Algorithmic Learning in a Random World*. New York, NY, USA: Springer, 2005.",
    "lei": "J. Lei, M. G’Sell, A. Rinaldo, R. J. Tibshirani, and L. Wasserman, “Distribution-free predictive inference for regression,” *J. American Statistical Association*, vol. 113, no. 523, pp. 1094–1111, 2018.",
    "lundberg": "S. M. Lundberg and S.-I. Lee, “A unified approach to interpreting model predictions,” in *Advances in Neural Information Processing Systems*, vol. 30, 2017.",
    "lundberg2": "S. M. Lundberg *et al.*, “From local explanations to global understanding with explainable AI for trees,” *Nature Machine Intelligence*, vol. 2, no. 1, pp. 56–67, 2020.",
    "wachter": "S. Wachter, B. Mittelstadt, and C. Russell, “Counterfactual explanations without opening the black box: Automated decisions and the GDPR,” *Harvard J. Law & Technology*, vol. 31, no. 2, pp. 841–887, 2018.",
    "ustun": "B. Ustun, A. Spangher, and Y. Liu, “Actionable recourse in linear classification,” in *Proc. Conf. Fairness, Accountability, and Transparency (FAT\\* ’19)*, 2019, pp. 10–19, doi: 10.1145/3287560.3287566.",
    "mothilal": "R. K. Mothilal, A. Sharma, and C. Tan, “Explaining machine learning classifiers through diverse counterfactual explanations,” in *Proc. 2020 Conf. Fairness, Accountability, and Transparency*, 2020, pp. 607–617, doi: 10.1145/3351095.3372850.",
    "verma": "S. Verma, V. Boonsanong, M. Hoang, K. E. Hines, J. P. Dickerson, and C. Shah, “Counterfactual explanations and algorithmic recourses for machine learning: A review,” *ACM Computing Surveys*, vol. 56, no. 12, Art. no. 312, 2024, doi: 10.1145/3677119.",
    "nnadi": "L. C. Nnadi, Y. Watanobe, M. M. Rahman, and A. M. John-Otumu, “Prediction of students’ adaptability using explainable AI in educational machine learning models,” *Applied Sciences*, vol. 14, no. 12, Art. no. 5141, 2024, doi: 10.3390/app14125141.",
    "cavus1": "M. Çavuş and J. Kuzilek, “An effect analysis of the balancing techniques on the counterfactual explanations of student success prediction models,” *J. Measurement and Evaluation in Education and Psychology*, vol. 15, special issue, pp. 302–317, 2024, doi: 10.21031/epod.1526704.",
    "cavus2": "M. Çavuş and J. Kuzilek, “The actionable explanations for student success prediction models: A benchmark study on the quality of counterfactual methods,” in *Joint Proc. HEXED-L3MNGT 2024 Workshops*, CEUR Workshop Proceedings, vol. 3840, 2024, pp. 1–10.",
    "talamas": "J. A. Talamás-Carvajal, H. G. Ceballos, and I. Hilliger, “The facts behind the prophecy: Validating a methodology for identifying behavioural differences in higher education student subpopulations under intervention,” *J. Learning Analytics*, vol. 12, no. 2, pp. 211–223, 2025, doi: 10.18608/jla.2025.8553.",
    "afzaal": "M. Afzaal, A. Zia, J. Nouri, and U. Fors, “Informative feedback and explainable AI-based recommendations to support students’ self-regulation,” *Technology, Knowledge and Learning*, vol. 29, pp. 331–354, 2024, doi: 10.1007/s10758-023-09650-0.",
    "warren": "G. Warren, R. M. J. Byrne, and M. T. Keane, “Categorical and continuous features in counterfactual explanations of AI systems,” *ACM Trans. Interactive Intelligent Systems*, vol. 14, no. 4, Art. no. 28, 2024, doi: 10.1145/3673907.",
    "lee": "H. J. Lee, C. Belitz, N. Nasiar, and N. Bosch, “XAI reveals the causes of attention deficit hyperactivity disorder (ADHD) bias in student performance prediction,” in *Proc. 15th Int. Learning Analytics and Knowledge Conf. (LAK ’25)*, 2025, pp. 418–428, doi: 10.1145/3706468.3706521.",
    "arnold": "K. E. Arnold and M. D. Pistilli, “Course Signals at Purdue: Using learning analytics to increase student success,” in *Proc. 2nd Int. Conf. Learning Analytics and Knowledge (LAK ’12)*, 2012, pp. 267–270, doi: 10.1145/2330601.2330666.",
    "kuzilek": "J. Kuzilek, M. Hlosta, D. Herrmannova, Z. Zdrahal, J. Vaclavek, and A. Wolff, “OU Analyse: Analysing at-risk students at The Open University,” *Learning Analytics Review*, no. LAK15-1, pp. 1–16, 2015.",
    "wexler": "J. Wexler, M. Pushkarna, T. Bolukbasi, M. Wattenberg, F. Viégas, and J. Wilson, “The What-If Tool: Interactive probing of machine learning models,” *IEEE Trans. Visualization and Computer Graphics*, vol. 26, no. 1, pp. 56–65, 2020, doi: 10.1109/TVCG.2019.2934619.",
    "pawelczyk": "M. Pawelczyk, S. Bielawski, J. van den Heuvel, T. Richter, and G. Kasneci, “CARLA: A Python library to benchmark algorithmic recourse and counterfactual explanation algorithms,” in *Proc. Neural Information Processing Systems Track on Datasets and Benchmarks*, 2021.",
    "kuhn": "H. W. Kuhn, “The Hungarian method for the assignment problem,” *Naval Research Logistics Quarterly*, vol. 2, no. 1–2, pp. 83–97, 1955.",
    "breunig": "M. M. Breunig, H.-P. Kriegel, R. T. Ng, and J. Sander, “LOF: Identifying density-based local outliers,” in *Proc. 2000 ACM SIGMOD Int. Conf. Management of Data*, 2000, pp. 93–104.",
    "nadeau": "C. Nadeau and Y. Bengio, “Inference for the generalization error,” *Machine Learning*, vol. 52, no. 3, pp. 239–281, 2003.",
    "holm": "S. Holm, “A simple sequentially rejective multiple test procedure,” *Scandinavian J. Statistics*, vol. 6, no. 2, pp. 65–70, 1979.",
    "efron": "B. Efron and R. J. Tibshirani, *An Introduction to the Bootstrap*. New York, NY, USA: Chapman & Hall, 1993.",
    "pedregosa": "F. Pedregosa *et al.*, “Scikit-learn: Machine learning in Python,” *J. Machine Learning Research*, vol. 12, pp. 2825–2830, 2011.",
    "iso25010": "*Systems and Software Engineering – Systems and Software Quality Requirements and Evaluation (SQuaRE) – Product Quality Model*, ISO/IEC 25010:2023, 2nd ed., International Organization for Standardization, 2023.",
    "pep8": "G. van Rossum, B. Warsaw, and A. Coghlan, “PEP 8 – Style guide for Python code,” Python Software Foundation, 2001.",
    "json": "T. Bray, Ed., “The JavaScript Object Notation (JSON) data interchange format,” IETF, RFC 8259, Dec. 2017.",
    "http": "R. Fielding, M. Nottingham, and J. Reschke, Eds., “HTTP semantics,” IETF, RFC 9110, Jun. 2022.",
    "tls": "E. Rescorla, “The Transport Layer Security (TLS) protocol version 1.3,” IETF, RFC 8446, Aug. 2018.",
    "wcag": "World Wide Web Consortium, “Web Content Accessibility Guidelines (WCAG) 2.1,” W3C Recommendation, Jun. 2018.",
}

# ------------------------------------------------------------------ chapter content
# blocks: ("p", text[, opts]) ("h2", text, label) ("h3", text, label) ("bul", [..]) ("num", [..]) ("eq", text)
#         ("sub", text) ("fig", label, file, width_cm, caption) ("tab", label, caption, header, rows, widths[, opts])
#         ("tpl", label, caption, key, rows, opts)
low = lambda s: s[0].lower() + s[1:]
uni_rows = res[(res.Domain == "university") & ~res.Model.str.contains("own domain")].sort_values("MAE")
sch_rows = res[(res.Domain == "school") & ~res.Model.str.contains("own domain")].sort_values("MAE")
keep_boot = ["Training median", "Previous GPA only", "Ridge", "Conventional GPA/scale (CatBoost)", "XGBoost", "CatBoost", "LightGBM", "Random Forest"]
subs = ["all university", "verified in both files", "CGPA differs from previous SGPA"]
soft = T("software_versions.csv")
soft_rows = [list(r) for r in soft.values if r[0] != "DiCE"] + [["DiCE (dice-ml)", pkg_version("dice-ml", "0.12")], ["FastAPI", pkg_version("fastapi", "0.165.0")]]
acc3 = recm.loc["Accepted (3 of 5)"]
g = fgap.loc[CARE]
a_chk, b_chk = chk.loc["RF, train on first 480 records -> test on the rest"], chk.loc["RF, train on the rest -> test on first 480 records"]
n_link_low = int(link[[k for k in link.index if k <= 23]].sum())

CH1 = [
    ("p", "This chapter introduces the problem addressed by the project, the motivation behind it, the objectives, a summary of the methodology, the expected outcomes and the organization of the report.", {"before": 240}),
    ("h2", "Introduction", "c1_intro"),
    ("p", "Universities and schools collect information about attendance, study habits and grades, and machine learning can turn it into an early estimate of a student's performance {c:nagy,ujkani}. Such an estimate is useful to students and advisors only if it can be trusted and acted on. Three questions decide that: how certain is the prediction, why was it made, and which changes, if any, are worth suggesting?"),
    ("p", "**Problem statement.** Student performance models are usually judged by a single accuracy score. Their predictions are explained at best by a ranking of features, and their advice, if any, comes from one model without being checked. The survey labels are also taken as correct, so a low test error can come from duplicated or filled-in records rather than from a useful model. This project builds and evaluates a system that predicts a student's standing, states how certain the prediction is, explains it, and offers only changes that pass several checks, after auditing the data on which all of this rests."),
    ("p", "The system is called **CARE-Recourse**. The letters name the four checks behind its advice: predictions are **calibrated** with a 90% range (Section {s:c3_ranges}), recommendations must be **agreement-checked** across several models (Section {s:c3_recourse}), targets are limited to what is **reachable** for the student (Section {s:c3_recourse}), and every prediction is **explained** (Section {s:c3_explain})."),
    ("h2", "Motivation", "c1_motiv"),
    ("p", "The computational motivation comes from four observations:", {"keep": True}),
    ("bul", ["**A single number hides uncertainty.** Two students can receive the same predicted GPA although the model is far less certain about one of them.",
             "**Advice from one model can be an artefact.** A counterfactual shows what would change one model's output. Another equally accurate model may disagree.",
             "**Scores depend on data quality.** Duplicates, filled-in values and changes in how data were recorded can raise a test score without making the model more useful.",
             "**Different student groups answer different questions.** Keeping only the common questions throws away information."]),
    ("p", "Solving these problems also has a direct learning benefit. The project required learning and applying ensemble learning, conformal prediction, SHAP, counterfactual search, the statistical comparison of models and the development of a web service, which are core skills for work in applied machine learning."),
    ("h2", "Objectives", "c1_obj"),
    ("p", "The main objective is to build and evaluate a student performance system whose predictions come with a calibrated range and an explanation, and whose advice is filtered by feasibility, plausibility and agreement checks. The specific objectives are:", {"keep": True}),
    ("num", ["To audit and harmonize the survey files into a documented analysis dataset.",
             "To tune and compare five machine learning algorithms against simple references.",
             "To design and evaluate a model that combines shared and group-specific information.",
             "To attach calibrated 90% ranges to predictions and explain them with SHAP.",
             "To generate counterfactual changes and keep only those that pass feasibility, plausibility and agreement checks.",
             "To deliver the system as a web application for students and advisors."]),
    ("h2", "Methodology", "c1_meth"),
    ("p", "The work follows a protocol fixed before the final run. Records are linked and cleaned, near-duplicates are removed, and the data are split once into training, validation and test sets. Models are tuned on training data. Validation data are used only for decision thresholds, calibration of ranges and a reliability check. The test set is used for one final evaluation. Differences between models are judged with paired bootstrap intervals and repeated cross-validation rather than by rank order. The complete experiment is contained in one notebook that writes every table and figure used in this report, and the trained model is served by a web application."),
    ("h2", "Project Outcome", "c1_outcome"),
    ("p", "The project produced the following outcomes:", {"keep": True}),
    ("bul", ["A cleaned dataset with a documented record flow and data audit.",
             "One reproducible notebook containing the complete experiment.",
             "The CARE model with calibrated ranges, exact SHAP attribution and filtered recourse.",
             "A web application with prediction, explanation, options, what-if simulation, class lists and a model card.",
             "A measured account of what worked and what did not."]),
    ("h2", "Organization of the Report", "c1_org"),
    ("p", "Chapter 1 introduced the problem, the motivation, the objectives and the outcomes. Chapter 2 presents the background techniques, reviews related studies and existing solutions, and identifies the gap addressed. Chapter 3 describes the methodology: the requirements, the data and their audit, the proposed CARE model, the calibrated ranges, the explanation, the filtered recourse and the evaluation protocol, followed by the project plan, the task allocation and the risks. Chapter 4 reports the experimental setup and results, including the comparison with reference models, the ablation, the ranges, explanations, recourse and fairness results, a post-hoc audit of the university file and a demonstration of the web application. Chapter 5 discusses the relevant standards, the impact on society, the environment and sustainability, the budget and the complex engineering aspects of the work. Chapter 6 summarizes the work, its limitations and future work."),
]

CH2 = [
    ("p", "This chapter introduces the techniques used in the project, reviews related studies and existing solutions, and states the gap addressed by the project.", {"before": 240}),
    ("h2", "Introduction", "c2_intro"),
    ("p", "This section gives the background needed for the rest of the report: the prediction models, conformal prediction, SHAP and counterfactual explanations."),
    ("h3", "Prediction Models", "c2_models"),
    ("p", "Ridge regression is a regularized linear model and serves as a transparent baseline. Random Forest averages many decision trees grown on resampled data {c:breiman}. XGBoost {c:chen}, LightGBM {c:ke} and CatBoost {c:prok} are gradient boosting systems that add trees one after another to correct earlier errors. Stacking combines several models through a second-level learner {c:wolpert}. Hyper-parameters are tuned with Optuna {c:akiba}."),
    ("h3", "Conformal Prediction", "c2_conformal"),
    ("p", "Conformal prediction turns the errors observed on calibration data into ranges with a stated coverage, without assuming a particular error distribution {c:vovk,lei}. In the split version used here, a model is trained once, its absolute errors on separate calibration data are sorted, and the 90% quantile of these errors becomes the half-width of every range. Calibrating separately within groups (Mondrian conformal prediction) aims at the stated coverage inside every group."),
    ("h3", "SHAP Explanations", "c2_shap"),
    ("p", "SHAP assigns every feature a share of a prediction so that the shares sum to the difference between the prediction and a base value {c:lundberg}. For tree ensembles, TreeSHAP computes these values exactly and quickly {c:lundberg2}. SHAP describes the model and does not show that a feature causes the outcome."),
    ("h3", "Counterfactual Explanations and Recourse", "c2_cf"),
    ("p", "A counterfactual explanation states what would have to differ for a model to give another output {c:wachter}. Algorithmic recourse adds the requirement that the person can actually carry out the change, so only actionable features may change, and only within realistic limits {c:ustun}. DiCE generates several diverse counterfactuals for one model {c:mothilal}. Useful properties include validity, proximity, sparsity, plausibility and actionability {c:verma}."),
    ("h2", "Literature Review", "c2_lit"),
    ("p", "Nagy and Molontay proposed interpretable dropout prediction aimed at personalized intervention {c:nagy}. Nnadi et al. applied explainable AI to student adaptability prediction {c:nnadi}. Çavuş and Kuzilek studied how balancing techniques affect counterfactual explanations of student success models {c:cavus1} and benchmarked counterfactual methods for actionability {c:cavus2}. Ujkani et al. used explainable AI for course success prediction and early identification of at-risk students {c:ujkani}. Talamás-Carvajal et al. examined behavioural differences in student groups under intervention {c:talamas}. Afzaal et al. studied informative feedback and explainable recommendations for self-regulation {c:afzaal}. Warren et al. compared categorical and continuous features in counterfactual explanations {c:warren}. Lee et al. used explainable AI to investigate bias in student performance prediction {c:lee}. Verma et al. reviewed counterfactual explanations and algorithmic recourse {c:verma}. {t:lit} summarizes the ten studies."),
    ("tab", "lit", "Summary of the literature reviewed", ["Author(s)", "Year", "Approach", "Key Finding", "Limitation / Relevance"], [
        ["Nagy and Molontay {c:nagy}", "2024", "XAI for dropout prediction", "Explanations can support personalized intervention decisions", "Explanation in support of intervention"],
        ["Nnadi et al. {c:nnadi}", "2024", "Machine learning with explainable AI", "XAI adds information about model predictions", "Explaining educational predictions"],
        ["Çavuş and Kuzilek {c:cavus1}", "2024", "Data balancing and counterfactual analysis", "Balancing techniques affect counterfactual quality", "Data choices affect counterfactual quality"],
        ["Çavuş and Kuzilek {c:cavus2}", "2024", "Benchmark of counterfactual methods", "Methods differ in the quality and actionability of their outputs", "Actionability differs between methods"],
        ["Ujkani et al. {c:ujkani}", "2024", "Machine learning and XAI for course success", "Explainable prediction supports early identification", "Early identification of at-risk students"],
        ["Talamás-Carvajal et al. {c:talamas}", "2025", "Behavioural analysis under intervention", "Intervention effects require appropriate validation", "Differences need validation"],
        ["Afzaal et al. {c:afzaal}", "2024", "Explainable feedback and recommendations", "Explainable feedback can support self-regulation", "Presenting recommendations"],
        ["Warren et al. {c:warren}", "2024", "Categorical and continuous counterfactuals", "Feature type affects counterfactual explanations", "Mixed survey features"],
        ["Lee et al. {c:lee}", "2025", "XAI-based analysis of prediction bias", "XAI can reveal sources of bias in predictions", "Auditing student groups"],
        ["Verma et al. {c:verma}", "2024", "Review of counterfactuals and recourse", "Validity, proximity, sparsity and actionability are key properties", "Evaluation properties of recourse"]],
     [1850, 760, 1950, 2300, 2140], {"aligns": ["left", "center", "left", "left", "left"], "sz": 20}),
    ("h3", "Similar Applications/Existing Solutions", "c2_similar"),
    ("p", "Several existing systems and tools address parts of the problem. Five of them are summarized below.", {"keep": True}),
    ("bul", ["**Course Signals (Purdue University)** {c:arnold}. An early-warning system that combined course performance, effort in the learning management system, prior academic history and student characteristics into a red, yellow or green signal shown to students and instructors, who then contacted students with feedback and referrals. The signal states a risk level; the reasons and the advice come from the instructor rather than from the model.",
             "**OU Analyse (The Open University)** {c:kuzilek}. Predicts every week which students are at risk of not submitting their next assignment by combining several predictive models built on demographic data and activity in the virtual learning environment, and shows the results to tutors in dashboards. It is designed for early identification rather than for checked, student-level advice.",
             "**What-If Tool** {c:wexler}. A visual tool for probing trained models: a user can edit a data point and see how the prediction changes, find the most similar example with a different prediction, and compare performance across data slices and between two models. It is a general tool for model developers and does not restrict changes to actionable features or show calibrated ranges.",
             "**DiCE** {c:mothilal}. An open-source library that generates several diverse counterfactuals for one model under user-defined feature ranges. CARE-Recourse uses DiCE as its candidate generator, but checks every candidate further, because a counterfactual of one model may not hold for another.",
             "**CARLA** {c:pawelczyk}. A Python library for benchmarking recourse and counterfactual methods on common data sets, models and measures such as validity and cost. It is a research benchmark rather than an advising tool for students."]),
    ("p", "Compared with these solutions, CARE-Recourse is built for one setting, student performance, and combines a calibrated prediction, an exact explanation and advice that must pass feasibility, plausibility and multi-model agreement checks in one application."),
    ("h2", "Gap Analysis", "c2_gap"),
    ("p", "The studies above cover prediction, explanation, counterfactuals and feedback, usually one or two at a time. Within the reviewed work, less attention is paid to checking recourse against several models, to reporting calibrated ranges next to advice, and to auditing whether survey labels support the reported scores. {t:gap} compares selected studies with the proposed system. *Yes* means that a criterion is directly addressed, *Limited* that it is partly addressed or not the main focus, and *No* that it is not addressed in the cited work."),
    ("tab", "gap", "Gap analysis of selected related studies", ["Criterion", "Nagy and Molontay {c:nagy}", "Nnadi et al. {c:nnadi}", "Çavuş and Kuzilek {c:cavus1}, {c:cavus2}", "Afzaal et al. {c:afzaal}", "Verma et al. {c:verma}", "Proposed"], [
        ["Student performance or outcome prediction", "Yes", "Yes", "Yes", "Limited", "No", "Yes"],
        ["Explanation of individual predictions", "Yes", "Limited", "Yes", "Yes", "Yes", "Yes"],
        ["Counterfactual explanation", "Limited", "Limited", "Yes", "Limited", "Yes", "Yes"],
        ["Actionable feature changes", "Limited", "Limited", "Yes", "Limited", "Yes", "Yes"],
        ["Protected attributes kept fixed", "Limited", "Limited", "Limited", "Limited", "Limited", "Yes"],
        ["Feasibility of suggested changes", "Limited", "No", "Yes", "Yes", "Yes", "Yes"],
        ["Ranking of recommendations by gain and effort", "No", "No", "No", "Limited", "No", "Yes"],
        ["Calibrated range for each prediction", "No", "No", "No", "No", "No", "Yes"],
        ["Advice checked across several models", "No", "No", "No", "No", "Limited", "Yes"],
        ["Record-level audit of grade labels", "No", "No", "No", "No", "No", "Yes"],
        ["Prediction, explanation, recourse and interface in one system", "Limited", "Limited", "Limited", "Limited", "Limited", "Yes"]],
     [2500, 1080, 1080, 1100, 1080, 1080, 1080], {"sz": 20}),
    ("p", "The proposed system addresses the last four criteria together. This does not imply that no other work has done so; the comparison covers only the studies reviewed here."),
    ("h2", "Summary", "c2_sum"),
    ("p", "This chapter introduced the prediction models, conformal prediction, SHAP and counterfactual recourse used in the project, reviewed ten related studies and five existing solutions, and identified the gap: advice is seldom checked across models or shown with calibrated ranges, and the labels behind reported scores are seldom audited. Chapter 3 presents the methodology that addresses these points."),
]

CH3 = [
    ("p", "This chapter describes how the project was carried out. It states the requirements, the proposed methodology and the system design, gives the detailed experimental design, and presents the project plan, the task allocation and the main risks.", {"before": 240}),
    ("h2", "Methodology", "c3_meth"),
    ("h3", "Overview", "c3_overview"),
    ("p", "This is a research-oriented FYDP with a working prototype. The research question is whether a student performance model can be made trustworthy enough to advise: its predictions must state their uncertainty, its explanations must reproduce the prediction, and its advice must survive checks against other models. The methodology therefore combines a data audit, reference models and a proposed model, calibrated ranges, exact SHAP attribution, filtered counterfactual recourse and an evaluation protocol fixed in advance. The trained system is delivered as a web application."),
    ("h3", "Proposed Methodology", "c3_proposed"),
    ("p", "{f:method} shows the complete method, from the survey files to the filtered recommendations. The university and school surveys are first linked, cleaned and audited (Sections {s:c3_data}–{s:c3_audit}). The cleaned records are split once into training, validation and test sets (Section {s:c3_split}). Reference models and the CARE model are trained on the training set (Sections {s:c3_ref}–{s:c3_care}). The validation set calibrates the 90% ranges and the reliability gate (Section {s:c3_ranges}). SHAP explains each prediction (Section {s:c3_explain}), and the filtered recourse procedure proposes and checks changes (Section {s:c3_recourse}). The test set is used once, for the final evaluation (Section {s:c3_eval})."),
    ("lfig", "method", "CARE_methodology.png", 24.2, "Overall methodology of CARE-Recourse"),
    ("h3", "Requirements Analysis and Design Specification", "c3_req"),
    ("p", "The main stakeholders are students, who want to know where they stand and what may help; academic advisors and teachers, who need a ranked view of a class and the reasons behind each prediction; and the institution, which is responsible for the student data. Their needs lead to the following research requirements:", {"keep": True}),
    ("bul", ["**Data.** Survey records with a current GPA, a previous GPA and behavioural answers, each with a verifiable label. University and school records are kept apart because they use different grading scales (4.00 and 5.00).",
             "**Computational resources.** An ordinary personal computer without a GPU; the full experiment, including tuning, must run in practical time.",
             "**Experimental constraints.** One fixed split with seed 2026; validation data only for thresholds, calibration and the reliability gate; the test data used once.",
             "**Reproducibility.** One notebook writes every table and figure, dependencies are locked with uv, and the model bundle is saved for the application.",
             "**Evaluation.** A primary endpoint fixed in advance (university test MAE), paired bootstrap intervals, corrected repeated cross-validation, coverage of the ranges, recourse statistics and a group audit.",
             "**Deployment.** A local web service that loads the saved bundle, validates every input and does not store student data."]),
    ("p", "The principal use cases are: a student or advisor enters one profile and receives a prediction with its range, explanation and options; the user tries other changes in a what-if panel; an advisor uploads a class list and receives a ranked list; and any user reads the model card. {t:req} links each system requirement to the design element that meets it."),
    ("tab", "req", "System requirements and design elements", ["Type", "Requirement", "Design element"], [
        ["Functional", "Accept a profile for a university or school student", "Profile form with a domain switch (/api/schema, /api/predict)"],
        ["Functional", "Return predicted GPA, 90% range and risk status", "CARE prediction with the conformal half-width of the domain"],
        ["Functional", "Show the factors behind the prediction", "Exact SHAP values of the combined model"],
        ["Functional", "Offer filtered options and a what-if simulation", "Filtered recourse (/api/recourse) and simulation (/api/simulate)"],
        ["Functional", "Rank an uploaded class list and report rejected rows", "Batch endpoint with row-level validation (/api/batch, at most 500 rows and 2 MB)"],
        ["Functional", "Show a model card with results and limits", "Model card built from the result tables (/api/model-card)"],
        ["Non-functional", "Reject missing, non-numeric and out-of-range input with a clear message", "Server-side validation (HTTP 422 with the field name)"],
        ["Non-functional", "Work on desktop and mobile widths", "Responsive layout, tested at 375 px"],
        ["Non-functional", "Keep student data out of storage", "Inputs and uploads processed in memory only"]],
     [1500, 3650, 3850]),
    ("p", f"The application has a browser interface (HTML, CSS and JavaScript) and a FastAPI service that loads the saved model bundle ({META['bundle_mb']:g} MB). The service validates the input, builds the feature vector and returns predictions, SHAP values, options and class lists as JSON messages. DiCE keeps internal state, so recourse requests are processed one at a time. {{f:dataflow}} shows the data flow."),
    ("lfig", "dataflow", "CARE_dataflow.png", 24.2, "Data flow of the web application"),
    ("h2", "Experimental Design", "c3_exp"),
    ("p", "This section details the data preparation, the models, the calibration, the explanation, the recourse procedure and the evaluation protocol. All steps are implemented in one notebook (experiment.ipynb) with a fixed seed (2026)."),
    ("h3", "Data Sources", "c3_data"),
    ("p", "The survey data were collected for this project. [[Add: collection period, institutions, how respondents were recruited, questionnaire form, number of responses received, consent procedure, and who produced each file version.]] Three files were used ({t:files})."),
    ("tab", "files", "Survey files", ["File", "Rows", "Content", "Role"], [
        ["Students_Performance_data_set.xlsx", "1,194", "University students, 31 fields, GPA out of 4.00", "University source"],
        ["classified_dataset.csv", "894", "The same university survey with a derived category", "Label verification only"],
        ["cleaned_dataset.csv", "1,504", "School students, 20 fields, GPA out of 5.00", "School source"]],
     [3300, 800, 3100, 1800]),
    ("h3", "Record Linkage and Cleaning", "c3_link"),
    ("p", f"The two university files were linked one-to-one by the number of identical answers over 25 fields, using the Hungarian assignment algorithm {{c:kuhn}}. All 894 rows of the smaller file matched a row of the larger one with 20 to 25 equal fields ({int(link.loc[25])} pairs agreed on all 25 fields, {int(link.loc[24])} on 24 and {n_link_low} on 20 to 23), and the two files list the matched rows in almost the same order. They are therefore treated as one source, and the smaller file is used to check labels."),
    ("p", "The larger file contains 140 rows with the repeated pair previous SGPA 2.68 and CGPA 3.15. In other rows a CGPA that is blank, zero or impossible in the smaller file appears filled in the larger one, often as a copy of the previous SGPA. Such rows would give the model the answer or a wrong answer, so they are excluded. {t:flow} and {f:flow} list every step."),
    ("tab", "flow", "University record flow", ["Step", "Records left"],
     [[(a[0].upper() + a[1:]) if k else "Rows in the university file", f"{n:,}"] for k, (a, n) in enumerate(zip(flow["University records"], flow.n))],
     [7200, 1800]),
    ("p", f"In the school file, one row without valid GPAs and one row with an identical answer set were removed, leaving {NS:,} records. Range answers were converted to midpoints, so school study hours and attendance are approximate. Missing family income is replaced by the training-set median of the same source."),
    ("fig", "flow", "fig01_record_flow.png", 15.6, "University record flow"),
    ("h3", "Data Audit and Description", "c3_audit"),
    ("p", f"Consecutive yearly GPAs of a student should agree. In the school file their Spearman correlation is {f2(sch.rho_last_vs_previous_year.iloc[0])} in the first block of 250 rows and {f2(sch.rho_last_vs_previous_year.iloc[-1])} in the last block ({{f:school}}). The cause cannot be determined from the file. School results are therefore reported separately."),
    ("fig", "school", "fig02_school_audit.png", 11.0, "Agreement between yearly GPAs along the school file"),
    ("p", "{f:corr} shows the Spearman correlations between the shared fields. In the university data the current GPA is correlated with the previous GPA (0.64) and weakly with attendance (0.27). In the school data its correlation with the previous GPA is only 0.17, and no other shared field is related to it."),
    ("fig", "corr", "fig04_correlations.png", 15.6, "Spearman correlations of the shared fields (left: university, right: school)"),
    ("p", "{t:desc} describes the analysis dataset.", {"keep": True}),
    ("tab", "desc", "Description of the analysis dataset", ["Property", "University", "School"],
     [[lab] + [f"{desc.loc[z, k]:,.0f}" if k in ("rows", "disability_n", "income") else f"{desc.loc[z, k]:,.2f}" for z in ("University", "School")] for lab, k in
      (("Records", "rows"), ("Mean GPA", "gpa_mean"), ("GPA standard deviation", "gpa_std"), ("Daily study hours", "study_h"), ("Attendance (%)", "attendance"),
       ("Share in co-curricular activity", "extracurricular"), ("Share male", "male"), ("Students with a disability", "disability_n"), ("Median family income (BDT)", "income"))],
     [4400, 2300, 2300]),
    ("h3", "Target and Features", "c3_target"),
    ("p", "The two sources use different grading scales. The target is the student's percentile within the own source, computed from the empirical distribution of the training rows:", {"keep": True}),
    ("eq", "*y* = *F̂*_{*s*}(GPA),     *s* = source of the student"),
    ("p", "A student is called *at risk* when the GPA lies in the bottom 25% of the own source. Predictions are mapped back to GPA through the inverse distribution for display. {f:targets} compares the two targets. On the conventional scale (GPA divided by the scale maximum) the two sources occupy different ranges, while the percentile target places both on a common scale. Many school students share the top GPA of 5.00, and their tied percentile appears as the peak near 0.83."),
    ("fig", "targets", "fig03_targets.png", 15.0, "Conventional target (left) and within-source percentile target (right)"),
    ("p", "The features are grouped into three blocks ({t:features}). The shared block is used by every model; each domain expert also uses the block of its own source.", {"keep": True}),
    ("tab", "features", "Feature blocks", ["Block", "Features"], [
        ["Shared (7)", "Gender, disability, log family income, previous GPA (percentile), daily study hours, attendance, co-curricular activity"],
        ["University only (19)", "Age, semester, credits, scholarship, transport, study sessions, learning mode, smartphone, computer, social media hours, English level, probation, suspension, teacher consultation, skill development hours, number of skills, relationship, living with family, health"],
        ["School only (10)", "Class, parental involvement, resource access, missing resources, sleep, teaching quality, institution type, commute, physical activity, tutoring"]],
     [2100, 6900]),
    ("h3", "Data Split", "c3_split"),
    ("p", f"Records were split 70/15/15 with a fixed seed, stratified by source and GPA quintile. No validation or test university record agrees with any training record on more than {META['max_train_heldout_overlap']} of 25 fields ({{t:split}}).", {"keep": True}),
    ("tab", "split", "Data split", ["Set", "University", "School", "Total"],
     [[r.iloc[0].capitalize(), f"{r.University:,}", f"{r.School:,}", f"{r.total:,}"] for _, r in split.iterrows()], [2700, 2100, 2100, 2100]),
    ("h3", "Reference Models", "c3_ref"),
    ("p", "Two simple references show what can be achieved without machine learning: the training median, and a linear model on previous GPA only. Each of the five algorithms (Ridge, Random Forest, XGBoost, LightGBM and CatBoost) is tuned with 25 Optuna trials and three-fold cross-validation on the training set, and evaluated in two versions: trained on both sources together, and on the own source only. A conventional pipeline (GPA divided by scale, shared fields and source indicators) is also included."),
    ("h3", "Proposed CARE Model", "c3_care"),
    ("p", "The prediction for a student *x* from domain *d* is", {"keep": True}),
    ("eq", "*ŷ*(*x*) = Σ_{*m*} *w*_{*m*} *f*_{*m*}(*x*_{core}) + *λ*_{*d*} · *g*_{*d*}(*x*_{core}, *x*_{*d*})"),
    ("p", "The first term is a stacked ensemble of Random Forest, XGBoost, LightGBM and CatBoost on the shared features. The weights *w* are non-negative and learned from out-of-fold predictions. The second term is a LightGBM residual expert for each domain, which learns from that domain's own features what the shared model misses. The factor *λ* is chosen per domain on out-of-fold training predictions."),
    ("p", f"In the final run the learned weights were concentrated on XGBoost and CatBoost, and *λ* was {META['lambda']['university']:g} for the university and {META['lambda']['school']:g} for the school domain. {{f:lambda}} shows the choice: for university students the out-of-fold error falls steadily up to *λ* = {META['lambda']['university']:g}, while for school students the expert hardly changes the error."),
    ("fig", "lambda", "fig05_lambda_selection.png", 10.0, "Choice of the expert factor λ on out-of-fold training predictions"),
    ("h3", "Prediction Ranges and Reliability Gate", "c3_ranges"),
    ("p", "For each domain *d*, the 90% half-width *q̂*_{*d*} is the corresponding quantile of absolute errors on the validation set. The range is", {"keep": True}),
    ("eq", "[*ŷ* − *q̂*_{*d*}, *ŷ* + *q̂*_{*d*}] ∩ [0, 1]"),
    ("p", "that is, the prediction plus or minus the half-width, limited to the percentile scale. A domain is called reliable, and recommendations are offered for it, only if the bootstrap 95% lower bound of validation R² is above zero."),
    ("h3", "Explanation", "c3_explain"),
    ("p", "Because the stacking weights are linear, the SHAP values of CARE are the weighted sum of the base learners' TreeSHAP values plus *λ* times those of the expert. An additivity check confirms that they reproduce the model output."),
    ("h3", "Filtered Recourse", "c3_recourse"),
    ("p", "Recommendations are produced in seven steps:", {"keep": True}),
    ("num", ["**Feasible target.** The largest gain reachable inside realistic ranges is estimated first. The requested gain is the smaller of 0.10 and 60% of the reachable gain. Below 0.02, no recommendation is made.",
             "**Generation.** DiCE proposes changes to actionable features only. Each feature has an allowed direction and a maximum step. Gender, disability, income, previous GPA and history are fixed.",
             "**Validity.** CARE must reach the target.",
             "**Plausibility.** A Local Outlier Factor model {c:breunig} must accept the changed profile.",
             "**Agreement.** At least three of the five tuned models must predict a gain above 0.02. Four of five is reported as a stricter variant.",
             "**Gain check.** The mean gain of the five models minus one standard deviation must be positive.",
             "**Ranking.** Accepted changes are ordered by gain divided by effort, a weighted and step-normalized distance."]),
    ("p", "The five models learned from the same data. Agreement is a robustness check and not evidence that a change would raise a real grade."),
    ("h3", "Evaluation Protocol", "c3_eval"),
    ("p", "The primary endpoint is the university test MAE on the percentile scale. RMSE and R², the MAE in GPA points (GPA-MAE), and the AUC and F1 score for the at-risk class are also reported. CARE is called better than a model only if the 95% paired-bootstrap interval {c:efron} of the MAE difference excludes zero. Repeated five-fold cross-validation (two repeats) on training and validation rows is tested with the Nadeau–Bengio correction {c:nadeau} and the Holm adjustment for multiple comparisons {c:holm}. Groups with fewer than 30 test students are listed but not interpreted."),
    ("p", "**Disclosure.** Earlier exploratory runs used a faulty cleaning that left copies of training students in the test set. Three design choices were informed by those runs: tuning the experts, adapting the recourse target, and lowering the agreement rule from four to three of five. The test rows were drawn again after the cleaning was corrected, but most of these students had been seen in the earlier runs, so the test set is not fully untouched."),
    ("h2", "Project Plan", "c3_plan"),
    ("p", "The project was carried out in two phases. Phase-I covered the literature review, data collection and an initial pipeline with baseline models, SHAP and DiCE. That pipeline was later replaced, after a record-level audit showed that its cleaning had left copies of training students in the test set and that some grades were filled in. Phase-II produced the audited data, the final experiment, the web application and this report. {t:plan} lists the milestones. [[Add the week ranges of the approved Phase-II plan.]]", {"keep": True}),
    ("tpl", "plan", "Project plan and milestones", "plan", [
        ["Literature review and dataset selection", "Phase-I (Weeks 6–23)", "Completed", "Ch. 2"],
        ["Questionnaire and primary data collection", "Phase-I (Weeks 6–23)", "Completed", "Section {s:c3_data}"],
        ["Initial pipeline: preprocessing, baseline models, SHAP, DiCE", "Phase-I (Weeks 6–23)", "Completed; replaced in Phase-II", "Section {s:c3_eval}"],
        ["Record linkage, cleaning and data audit", "Phase-II", "Completed", "Sections {s:c3_link}–{s:c3_audit}"],
        ["CARE model, conformal ranges and SHAP", "Phase-II", "Completed", "Sections {s:c3_care}–{s:c3_explain}"],
        ["Filtered recourse", "Phase-II", "Completed", "Sections {s:c3_recourse}, {s:c4_recourse}"],
        ["Final experiment and statistical evaluation", "Phase-II", "Completed", "Sections {s:c4_perf}–{s:c4_res}"],
        ["Post-hoc audit of the university file", "Phase-II", "Completed", "Section {s:c4_posthoc}"],
        ["Web application and functional tests", "Phase-II", "Completed", "Section {s:c4_demo}"],
        ["Final report and presentation", "Phase-II", "Report completed; presentation pending", "This report"]],
     {"header": ["Milestone", "Planned Period", "Actual Status", "Evidence"], "widths": [3500, 1900, 1900, 1700]}),
    ("h2", "Task Allocation", "c3_task"),
    ("p", "This is an individual project, so every work package was carried out by the author. {t:task} lists the work packages, their main tasks and the evidence in this report.", {"keep": True}),
    ("tpl", "task", "Task allocation by work package", "task", [
        ["Data collection and audit", "Questionnaire, record linkage, cleaning rules, data audit", STUDENTS[0][0], "Sections {s:c3_data}–{s:c3_audit}"],
        ["Modelling", "Reference models, tuning, CARE stack and residual experts", STUDENTS[0][0], "Sections {s:c3_ref}–{s:c3_care}"],
        ["Calibration and explanation", "Conformal ranges, reliability gate, SHAP", STUDENTS[0][0], "Sections {s:c3_ranges}–{s:c3_explain}"],
        ["Recourse", "Feasible target, DiCE generation, filters, ranking", STUDENTS[0][0], "Sections {s:c3_recourse}, {s:c4_recourse}"],
        ["Evaluation", "Bootstrap, repeated cross-validation, ablation, fairness, post-hoc audit", STUDENTS[0][0], "Sections {s:c4_perf}–{s:c4_res}"],
        ["Web application", "FastAPI service, interface, functional tests", STUDENTS[0][0], "Section {s:c4_demo}"],
        ["Documentation", "Report, figures and presentation", STUDENTS[0][0], "Chapters 1–6"]],
     {"header": ["Work package", "Main tasks", "Responsible", "Evidence"], "widths": [2100, 3500, 1700, 1700]}),
    ("h2", "Risk, Challenges and Mitigation", "c3_risk"),
    ("p", "{t:risk} lists the main risks met during the project, their impact, the mitigation applied and the outcome.", {"keep": True}),
    ("tpl", "risk", "Risks, challenges and mitigation", "risk", [
        ["Copies of training students in the test set (early cleaning)", "Inflated test scores", "Record linkage and near-duplicate removal before splitting; overlap check (at most 20 of 25 equal fields)", "Test set drawn again; limitation disclosed"],
        ["Filled-in grades (2.68/3.15 pair, CGPA copied from SGPA)", "Model learns the answer or a wrong label", "Labels checked against the linked file; placeholder and unconfirmed values removed", f"1,194 → {NU:,} university records"],
        ["Change part-way through the university file", "Scores do not carry over to new students", "Post-hoc audit in file order; limits stated in the report and model card", "Limitation reported"],
        ["Weak school data", "Unreliable school predictions", "Separate reporting, group-wise ranges, warning in the application", f"School R² {f2(SS.R2)} reported"],
        ["Advice that reflects one model's artefacts", "Misleading recommendations", "Agreement of at least three of five models, gain check, plausibility filter", f"{n_acc} of {n_all} candidates accepted"],
        ["Over-interpretation of predictions", "Students wrongly labelled", "Ranges, cautious wording, usage rules, no storage of uploads", "Advising use only"],
        ["Very small groups (disability, n = 2 in test)", "Fairness cannot be assessed", "Groups below 30 listed but not interpreted", "Gap reported as unknown"]],
     {"header": ["Risk / Challenge", "Impact", "Mitigation", "Outcome"], "widths": [2300, 1800, 2900, 2000]}),
    ("h2", "Summary", "c3_sum"),
    ("p", "This chapter defined the requirements, the proposed methodology and the design of the application, detailed the data audit, the CARE model, the calibrated ranges, the explanation and the filtered recourse, and fixed the evaluation protocol. It also presented the project plan, the task allocation and the main risks. Chapter 4 reports the results."),
]

CH4 = [
    ("p", "This chapter reports the implementation and the results of the final run. It describes the experimental setup, compares CARE with the reference models, examines the ranges, explanations, recourse and fairness, reports a post-hoc audit of the university file, and demonstrates the web application.", {"before": 240}),
    ("h2", "Experimental Setup", "c4_setup"),
    ("p", "The experiment was implemented in Python with scikit-learn {c:pedregosa} and the gradient boosting libraries described in Chapter 2. It runs as one Jupyter notebook (experiment.ipynb) on a personal computer with Windows 11 and no GPU. The notebook writes every table and figure and the shared module care_core.py, which the web application imports. Dependencies are locked with uv (uv.lock), and all random steps use the seed 2026. The complete run took about 20 minutes. {t:soft} lists the software versions.", {"keep": True}),
    ("tab", "soft", "Software used", ["Software", "Version"], soft_rows, [4500, 3000], {"aligns": ["left", "left"]}),
    ("p", "The run is reproduced with the command *uv run jupyter nbconvert --to notebook --execute experiment.ipynb --inplace*, and the post-hoc audit with *uv run python posthoc_audit.py*. The trained models, calibration values and metadata are saved in one bundle that the web application loads."),
    ("h2", "Performance and Comparative Analysis", "c4_perf"),
    ("p", "Performance is measured on the percentile scale (MAE, RMSE, R²), in GPA points (GPA-MAE) and for the at-risk class (AUC, F1). Lower MAE is better."),
    ("h3", "University Test Set", "c4_uni"),
    ("tab", "uni", "University test results (n = 142)", ["Model", "MAE", "RMSE", "R²", "GPA-MAE", "AUC", "F1"],
     [[r.Model, f3(r.MAE), f3(r.RMSE), f3(r.R2), f3(r["GPA-MAE"]), f3(r.AUC), f3(r.F1)] for _, r in uni_rows.iterrows()],
     [3240, 960, 960, 960, 960, 960, 960]),
    ("p", f"Random Forest has the lowest MAE ({f3(RF.MAE)}). CARE reaches {f3(S.MAE)}, which corresponds to {f2(S['GPA-MAE'])} GPA points. Previous GPA alone reaches {f3(PREV.MAE)}. CatBoost has the highest F1 score, closely followed by CARE ({f3(S.F1)}). {{f:comparison}} shows the main measures, and {{f:fit}} the CARE predictions against the actual percentiles and the at-risk ROC curves."),
    ("fig", "comparison", "fig06_model_comparison.png", 15.8, "University test results"),
    ("fig", "fit", "fig07_care_fit_and_roc.png", 15.8, "CARE predictions against actual percentiles (university and school) and at-risk ROC curves (university)"),
    ("tab", "boot", "Paired bootstrap on the university test set (negative values favour CARE)", ["CARE compared with", "MAE difference", "95% interval", "Conclusion"],
     [[k, f"{BU.loc[k, 'MAE diff']:+.3f}", f"[{BU.loc[k, 'CI low']:+.3f}, {BU.loc[k, 'CI high']:+.3f}]", BU.loc[k, "Verdict"]] for k in keep_boot],
     [3400, 1600, 2000, 2000]),
    ("p", "CARE is clearly better than the simple references, Ridge and the conventional pipeline. It is not clearly different from any tuned tree model, and the point estimates favour Random Forest and LightGBM. The claim that CARE is more accurate than standard models is therefore not supported."),
    ("tab", "cv", "Repeated cross-validation, university MAE", ["Model", "Mean MAE", "SD", "Mean rank"],
     [[m, f3(r["Mean MAE"]), f3(r.SD), f"{r['Mean rank']:.1f}"] for m, r in CV.iterrows()], [3600, 1800, 1800, 1800]),
    ("p", f"Repeated cross-validation gives the same picture ({{f:cv}}). None of the differences between CARE and the four tree models is significant after the Nadeau–Bengio correction and the Holm adjustment (all adjusted p ≥ {int(min_holm * 100) / 100:.2f}), while the differences from Ridge and previous GPA alone are."),
    ("fig", "cv", "fig16_repeated_cv.png", 11.0, "University MAE in repeated cross-validation"),
    ("h3", "School Test Set", "c4_school"),
    ("tab", "school", "School test results (n = 227)", ["Model", "MAE", "R²", "AUC", "F1"],
     [[r.Model, f3(r.MAE), f3(r.R2), f3(r.AUC), f3(r.F1)] for _, r in sch_rows.iterrows()], [3800, 1300, 1300, 1300, 1300]),
    ("p", f"No model predicts school performance well. CARE has the lowest MAE, but its R² is only {f2(SS.R2)}, and no difference from the tree models is clear."),
    ("h3", "Sensitivity Subsets", "c4_sens"),
    ("p", "Two subsets check whether the result depends on questionable labels: students whose grades were confirmed in both files, and students whose CGPA differs from the previous SGPA ({t:sens}).", {"keep": True}),
    ("tab", "sens", "University MAE in sensitivity subsets", ["Model"] + [f"{s[0].upper() + s[1:]} (n = {int(SE(s, CARE).n)})" for s in subs],
     [[m] + [f3(SE(s, m).MAE) for s in subs] for m in ("Previous GPA only", "Ridge", "Random Forest", "XGBoost", "LightGBM", "CatBoost", CARE)],
     [2700, 2100, 2100, 2100]),
    ("p", "The ordering of the models is stable across the subsets."),
    ("h3", "Ablation Study", "c4_abl"),
    ("tab", "abl", "Ablation on the university test set", ["Variant", "MAE", "R²", "AUC", "CARE minus variant, 95% interval"],
     [[m.replace("- ", "Without ", 1) if m.startswith("- ") else m, f3(r.MAE), f3(r.R2), f3(r.AUC), r["CARE minus variant: CI"] if isinstance(r["CARE minus variant: CI"], str) else "–"] for m, r in AU.iterrows()],
     [3500, 1000, 1000, 1000, 2500]),
    ("p", f"Removing the residual experts raises the MAE from {f3(S.MAE)} to {f3(ncore.MAE)}, and the interval excludes zero ({{f:abl}}). Stacking, the percentile target and the additional school data show no clear effect on university accuracy; the point estimates without them are slightly better."),
    ("fig", "abl", "fig15_ablation.png", 12.5, "University test MAE of the ablation variants"),
    ("h3", "Cross-Domain Transfer", "c4_transfer"),
    ("p", "To test whether the sources share structure, models trained on one source were evaluated on the other ({t:transfer}).", {"keep": True}),
    ("tab", "transfer", "Transfer between domains (mean of five algorithms)", ["Trained on", "Tested on", "Target", "Spearman", "AUC"],
     [[r.Train.capitalize(), r.Test.capitalize(), r.Setting, f3(r.Spearman), f3(r.AUC)] for _, r in tr.iterrows()], [1700, 1700, 2800, 1400, 1400]),
    ("p", "Transfer between domains is weak. The percentile target gives higher rank metrics than GPA/scale in both directions, but the values remain low in three of the four settings."),
    ("h2", "Results and Discussion", "c4_res"),
    ("h3", "Prediction Ranges", "c4_ranges"),
    ("tab", "coverage", "Coverage of the 90% ranges on the test set", ["Group", "n", "Coverage", "95% interval", "Mean width", "Coverage, one common width"],
     [[gname.capitalize(), str(int(r.n)), pc(r["Mondrian coverage"]), f"[{pc(r['CI low'])}, {pc(r['CI high'])}]", f2(r["Mondrian width"]), pc(r["Global coverage"])] for gname, r in conf.iterrows()],
     [1500, 800, 1400, 2200, 1400, 1700]),
    ("p", f"The group-specific ranges are close to the 90% target in both domains. A common width would cover {pc(conf.loc['university', 'Global coverage'])} of university and {pc(conf.loc['school', 'Global coverage'])} of school students. School ranges span {f2(conf.loc['school', 'Mondrian width'])} of the percentile scale on average, which is too wide to guide decisions ({{f:conformal}})."),
    ("fig", "conformal", "fig09_conformal.png", 15.8, "Prediction ranges on the test set (left: university, right: school)"),
    ("p", f"The reliability gate passed the university domain (lower bound {f2(gate.loc['university', '95% lower bound'])}). The school domain also passed, by a very narrow margin ({gate.loc['school', '95% lower bound']:.4f}), although its test R² is {f2(SS.R2)}. A stricter gate would be needed in practice."),
    ("h3", "SHAP Explanations", "c4_shap"),
    ("p", f"Previous GPA is the strongest factor for university students, followed by credits completed and attendance ({{f:shapglobal}}). Actionable features carry {pc(META['care_actionable_shap_share']['university'])} of the total attribution for university students and {pc(META['care_actionable_shap_share']['school'])} for school students. In the conventional pipeline, the source indicators carry {pc(META['conventional_source_shap_share'])}, which shows that a pooled model partly learns which source a record comes from."),
    ("fig", "shapglobal", "fig10_shap_global.png", 15.8, "Global feature importance (left: conventional pipeline; middle and right: CARE for university and school students)"),
    ("p", "{f:beeswarm} shows how the value of each feature moves the predictions of university test students, and {f:shaplocal} explains a single student. For this student, a very low previous GPA accounts for most of the difference between the base value and the prediction; the contributions sum exactly to the prediction."),
    ("fig", "beeswarm", "fig11_shap_beeswarm_university.png", 12.0, "SHAP summary for university test students"),
    ("fig", "shaplocal", "fig12_shap_local.png", 12.0, "SHAP explanation of one university test student"),
    ("h3", "Recourse Results", "c4_recourse"),
    ("p", f"Recourse was requested for {cov['students_queried']} test students. For {cov['method']['none']} of them the reachable gain was below 0.02, so no recommendation was made. For the other {cov['method']['dice']}, DiCE generated {n_all} candidates, which were filtered as shown in {{t:funnel}}.", {"keep": True}),
    ("tab", "funnel", "Recourse filtering, both domains", ["Stage", "Counterfactuals left"],
     [["Generated by DiCE", str(n_all)], ["Valid", str(n_val)], ["Plausible", str(n_pl)], ["Agreement of at least 3 of 5 models", str(n_ag)], ["Gain check (accepted)", str(n_acc)]], [6000, 3000]),
    ("tab", "recdomain", "Recourse by domain", ["Measure", "University", "School"],
     [[k, (f"{ru[k]:.0f}" if j < 5 else f"{ru[k]:.3f}"), (f"{rs[k]:.0f}" if j < 5 else f"{rs[k]:.3f}")] for j, k in enumerate(rec.columns)], [5400, 1800, 1800]),
    ("p", f"Of {int(ru['Students queried'])} university students, {int(ru['With an accepted option (3/5)'])} received at least one accepted option, or {int(ru['With an accepted option (4/5)'])} under the stricter rule. Agreement between models is the filter that removes most candidates. The plausibility filter removed no valid candidate and added nothing in this run. Accepted options change {acc3['Features changed']:.1f} features on average. The average gain predicted by the five models ({f3(ru['Mean gain 5 models (accepted)'])}) is smaller than the gain predicted by CARE ({f3(ru['Mean gain CARE (accepted)'])})."),
    ("p", f"Some predicted gains are implausibly large, up to {f2(ru['Largest gain CARE'])} on the percentile scale. They reflect associations in the data and must not be presented to students as expected improvements. {{f:funnel}} shows the filtering and the actions used in accepted options; raising attendance appears in {pc(ru['Accepted options that raise attendance'])} of the accepted university options."),
    ("fig", "funnel", "fig13_recourse_funnel.png", 15.8, "Recourse filtering and actions used in accepted options"),
    ("h3", "Fairness Audit", "c4_fair"),
    ("tab", "fair", "CARE on groups of the university test set", ["Group", "n", "At risk", "MAE", "At-risk recall", "Interpreted"],
     [[r.Group, str(r.n), str(r["n at risk"]), f3(r.MAE), f3(r["At-risk recall"]), "Yes" if r.Interpretable else "No"] for _, r in fg[fg.Model == CARE].iterrows()],
     [2300, 1000, 1200, 1300, 1600, 1600]),
    ("p", f"The MAE difference between male and female students is {g.iloc[1]:+.3f} (95% interval {g['CI low']:+.3f} to {g['CI high']:+.3f}), so no clear gap is found. With two test students the disability group cannot be assessed, and the absence of evidence must not be read as fairness."),
    ("h3", "Post-hoc Audit of the University File", "c4_posthoc"),
    ("p", "The gap between previous GPA alone and the tree models is unusually large. An audit was therefore carried out after the test results were known. Nothing in the experiment was changed.", {"keep": True}),
    ("tab", "blocks", "University records in file order", ["Records", "Mean previous GPA", "Mean CGPA", "Correlation", "CGPA equals previous"],
     [[f"{int(r.block) * 96 + 1}–{int(r.block) * 96 + int(r.n)}", f2(r.previous_gpa_mean), f2(r.cgpa_mean), f2(r.pearson_prev_cgpa), pc(r.cgpa_equals_previous)] for _, r in blocks.iterrows()],
     [1800, 1900, 1700, 1700, 1900]),
    ("p", "From about record 500 the mean previous GPA falls by about one point while the mean CGPA does not change. In the original spreadsheet the change is located near row 746. Before it, the median difference between CGPA and previous SGPA is 0.00. From that row on it is 1.08, with half of the students between 1.05 and 1.14. The files do not show the reason. [[Add an explanation if the original responses provide one.]]"),
    ("tab", "checks", "Post-hoc checks on university records", ["Check", "n", "MAE", "R²"],
     [[k, str(int(r.n)), f3(r.MAE), f3(r.R2)] for k, r in chk.iterrows()], [5700, 1000, 1150, 1150]),
    ("p", f"The high scores are not caused by repeated GPA pairs. Part of them comes from the model recognizing which part of the file a record belongs to: a linear model on previous GPA improves from R² {f2(chk.loc['Linear, previous GPA only'].R2)} to {f2(chk.loc['Linear, previous GPA + which part of the file'].R2)} when it is told the part. Trained on the first part and tested on the second, a Random Forest reaches R² {f2(a_chk.R2)}; in the other direction {f2(b_chk.R2)}. The reported test scores describe interpolation inside this file and not accuracy on new students."),
    ("h3", "Discussion", "c4_disc"),
    ("p", "Four findings stand out. First, a careful audit changed the conclusions more than any modelling choice: what looked like two university cohorts was one, and many grades were filled in. Second, the domain-specific experts help, while the added complexity of stacking and pooling does not pay off here. Third, group-wise calibrated ranges and agreement filtering are useful because they show when a model should not be trusted. Fourth, a high test score on one survey file says little about new students."),
    ("h2", "Final System Demonstration", "c4_demo"),
    ("p", "The trained system is delivered as a web application with three views: Student, Class list and Model card. It is started with *uv run python -m uvicorn app.main:app --port 8000* and opened in a browser at http://127.0.0.1:8000."),
    ("p", "In the Student view the user selects the student type, enters the profile and receives the predicted GPA with its percentile, the 90% range and the risk status, followed by the answers that drive the prediction ({f:appprediction}). Answers that a student can change are marked.", {"keep": True}),
    ("fig", "appprediction", "app/app_prediction.png", 15.4, "Prediction and explanation page"),
    ("p", "The options panel lists the accepted changes with the predicted percentile, the change predicted by CARE and by the five models, the agreement count and the effort. Each option can be loaded into the what-if panel, where sliders show the effect of other changes ({f:appoptions}). The page states that gains are changes in the model's prediction and do not guarantee a change in real grades.", {"keep": True}),
    ("fig", "appoptions", "app/app_options.png", 10.5, "Options and what-if simulation"),
    ("p", "The Class list view accepts a CSV file, for which a template can be downloaded, ranks the students from the lowest to the highest predicted percentile and lists the rows that could not be processed, with the reason ({f:appbatch}).", {"keep": True}),
    ("fig", "appbatch", "app/app_batch.png", 15.4, "Class list with demonstration records"),
    ("p", "{t:tests} lists the functional tests of the application. They were run with an automated browser script. No user study was carried out.", {"keep": True}),
    ("tab", "tests", "Functional tests of the application", ["Test", "Result"],
     [["University and school prediction", "Passed"], ["SHAP values sum to the prediction", "Passed"], ["Options, what-if and reset", "Passed"],
      ["Missing, non-numeric and out-of-range input rejected", "Passed"], ["Class list with one invalid row: valid rows ranked, invalid row reported", "Passed"],
      ["Warning shown for school predictions", "Passed"], ["No horizontal overflow at 375 px width", "Passed"]], [7000, 2000]),
    ("p", "The Model card view reports the test results, the coverage of the ranges, the group audit, the robustness checks and the limits of use ({f:appcard}).", {"keep": True}),
    ("fig", "appcard", "app/app_model_card.png", 10.8, "Model card"),
    ("h2", "Summary", "c4_sum"),
    ("p", f"On the university test set CARE was clearly better than the simple references, Ridge and the conventional pipeline, but not distinguishable from the tuned tree models; the residual experts were the one component with a clear benefit. The 90% ranges were close to their target in both domains, the SHAP values reproduce every prediction, and only {n_acc} of {n_all} candidate changes passed all filters. School data support almost no prediction, and the post-hoc audit showed that the university scores describe interpolation within one file. The web application delivers prediction, explanation, options, class lists and a model card."),
]

CH5 = [
    ("p", "This chapter discusses the standards that apply to the project, its impact on society, the environment and sustainability, its ethical aspects, the budget, and its character as a complex engineering problem. It ends with the PO-wise evidence matrix.", {"before": 240}),
    ("h2", "Compliance with the Standards", "c5_std"),
    ("p", "CARE-Recourse is a software system that processes student data, so the relevant standards concern software quality, coding practice, data exchange, secure communication and accessibility. {t:standards} lists the standards and guidelines considered, the alternatives and the reason for each choice.", {"keep": True}),
    ("tab", "standards", "Standards and guidelines considered", ["Area", "Standard or guideline", "Alternative", "Reason for selection"], [
        ["Software quality", "ISO/IEC 25010:2023 {c:iso25010}", "ISO/IEC 25010:2011 (previous edition)", "Current quality model; covers functional suitability, reliability, usability and security"],
        ["Coding style", "PEP 8 {c:pep8}", "Project-specific style", "Standard for Python; familiar to other developers"],
        ["Reproducibility", "Locked environment (uv.lock), fixed seed", "Unpinned requirements file", "Exact versions and repeatable results"],
        ["Data exchange", "JSON {c:json} over HTTP {c:http}", "XML or binary formats", "Native to browsers and FastAPI; human-readable"],
        ["Secure communication", "HTTPS with TLS 1.3 {c:tls} for any deployment", "Plain HTTP", "Required before real student data leave the computer"],
        ["Accessibility", "WCAG 2.1 {c:wcag} as guidance", "No guideline", "Users on many devices; formal audit not yet done"]],
     [1650, 2300, 2050, 3000]),
    ("h3", "Software Standards", "c5_sw"),
    ("p", "The code follows the PEP 8 style guide where practical. PEP 8 was preferred to a project-specific style because the code is written in Python and the style is familiar to other Python developers; its cost is a small formatting effort. ISO/IEC 25010:2023 was used as a checklist rather than for certification: functional suitability is checked by the functional tests ({t:tests}), reliability by input validation and fixed seeds, usability by a simple three-view interface, and maintainability by the shared module care_core.py used by both the notebook and the application. No formal certification was performed."),
    ("h3", "Hardware Standards", "c5_hw"),
    ("p", "No special hardware is required. The experiment and the application run on an ordinary personal computer with Windows 11 and no dedicated accelerator; the complete experiment takes about 20 minutes. The Phase-I work used a cloud notebook service (Kaggle). The final work moved to a local computer, so that the student data stay on that machine and the environment can be locked exactly. The drawback, a limit to the computing power of one laptop, did not matter for data of this size."),
    ("h3", "Communication Standards", "c5_comm"),
    ("p", "The interface and the service communicate over HTTP with JSON messages through a small API (/api/predict, /api/recourse, /api/simulate, /api/batch and /api/model-card), which FastAPI documents automatically in the OpenAPI format. Alternatives such as WebSockets or gRPC were not needed, because each request is a short, independent exchange. A public deployment would need HTTPS and user authentication, which are not part of this prototype."),
    ("h2", "Impact on Society, Environment and Sustainability", "c5_impact"),
    ("h3", "Impact on Life", "c5_life"),
    ("p", "For a student, the system can turn a vague worry into concrete information: an expected range for the result, the answers that drive it and a small number of checked options. For an advisor, the class list helps to decide whom to contact first. Early identification can help students receive support sooner. A wrong label can also discourage a student, which is why the system always shows ranges, uses cautious wording and is limited to advising."),
    ("h3", "Impact on Society & Environment", "c5_soc"),
    ("p", "For institutions, earlier and better-targeted support can reduce failure and dropout, provided that predictions are used to offer help rather than to sort students. The environmental footprint is small: the complete experiment ran in about 20 minutes on a personal computer, and no GPU or cloud training was needed."),
    ("h3", "Ethical Aspects", "c5_eth"),
    ("p", "The following rules apply to the use of the system and its data:", {"keep": True}),
    ("bul", ["The system must not be used for grading, admission or disciplinary decisions.",
             "Protected attributes are never proposed for change, but gender and disability are model inputs; their effect needs continued auditing.",
             "Options are described as changes in predictions, not as promised improvements.",
             "Class lists are processed in memory and not stored.",
             "The project's Google Forms questionnaire told respondents that their answers are confidential and used only for academic research, that their grades are not affected and that their identity is not shared.",
             "The limits of the results, including the disclosure in Section {s:c3_eval} and the post-hoc audit, are reported openly.",
             "[[Confirm the consent statement and ethics approval that apply to the collected data.]]"]),
    ("h3", "Sustainability Plan", "c5_sus"),
    ("p", "The notebook, the locked dependencies and the shared module make the work reproducible. Maintenance follows four rules: new data pass the same linkage and audit steps before retraining; coverage and the reliability gate are rechecked for each domain before a new model bundle is released; the model card is kept current; and software versions are recorded with every run."),
    ("h2", "Project Management and Financial Analysis", "c5_pm"),
    ("p", "The project was managed in two phases with milestones (Section {s:c3_plan}), a work-package allocation (Section {s:c3_task}) and a risk register (Section {s:c3_risk}). Its costs are low because all software is free and open source and the computations run on a personal computer. {t:budget} compares a local prototype (Option A) with a basic online deployment (Option B).", {"keep": True}),
    ("tpl", "budget", "Project budget comparison", "budget", [
        ["Software (Python and open-source libraries)", "BDT 0", "BDT 0", "A", "Free and open source in both options"],
        ["Computing", "BDT 0 (own computer)", "BDT 2,500 (cloud notebook credits)", "A", "Full run takes about 20 minutes on a laptop"],
        ["Data collection", "BDT 1,000", "BDT 2,000", "A", "Sufficient for the current scale"],
        ["Domain name", "–", "BDT 1,500/year", "A", "Not needed for a local prototype"],
        ["Hosting", "–", "BDT 3,000/year", "A", "Demonstration runs on a local computer"],
        ["Storage and backup", "–", "BDT 1,000/year", "A", "Student data kept on a local computer"],
        ["Miscellaneous", "BDT 500", "BDT 1,000", "A", "Contingency"],
        ["**Total**", "**BDT 1,500** (one-time)", "**BDT 11,000** in the first year (BDT 5,500 one-time + BDT 5,500/year)", "**A**", "Lower cost; sufficient for development and demonstration"]],
     {"header": ["Cost Item", "Option A", "Option B", "Selected", "Rationale"], "widths": [2250, 1500, 2050, 1000, 2200]}),
    ("p", "Option A was selected. It costs BDT 1,500 in total, all of it one-time, and is sufficient for development, evaluation and demonstration. Option B would cost BDT 5,500 one-time plus BDT 5,500 per year for the domain, hosting and storage. It becomes useful only after authentication, HTTPS and an ethics review are in place. No revenue model is proposed for this academic prototype; if the system were later offered to institutions, an institutional licence could cover the recurring costs."),
    ("h2", "Complex Engineering Problem", "c5_cep"),
    ("p", "The project combines data auditing, machine learning, uncertainty quantification, explanation, counterfactual search and software development, and decisions at one stage constrain the later ones."),
    ("h3", "Complex Problem Solving", "c5_cps"),
    ("p", "{t:ep} maps the project to the attributes of a complex engineering problem. The rationale for each selected attribute follows.", {"keep": True}),
    ("tpl", "ep", "Mapping with complex engineering problem attributes", "ep", [["✓"] * 7], {}),
    ("bul", ["**EP1 Depth of knowledge:** ensemble learning, stacking, conformal prediction, Shapley values, counterfactual search and statistical testing (Chapters 2 and 3); the knowledge profile is mapped below.",
             f"**EP2 Range of conflicting requirements:** accuracy against interpretability, helpful advice against cautious filtering (only {n_acc} of {n_all} candidates kept), and the usefulness of student data against privacy.",
             "**EP3 Depth of analysis:** no obvious single solution existed; record linkage, ablation, paired bootstrap, corrected repeated cross-validation and a post-hoc audit were needed to interpret the results (Sections {s:c3_link}, {s:c4_perf} and {s:c4_posthoc}).",
             "**EP4 Familiarity of issues:** the main problems were not routine: filled-in grades, one cohort spread over two files, a change part-way through the university file, and advice that depends on the model (Sections {s:c3_audit} and {s:c4_posthoc}).",
             "**EP5 Extent of applicable codes:** research-ethics and data-protection rules for student data, the software quality model and coding guidelines (Section {s:c5_std}).",
             "**EP6 Extent of stakeholder involvement:** students, advisors and the institution have different needs, and survey respondents provided the data; a user study is still needed (Section {s:c3_req}).",
             "**EP7 Interdependence:** cleaning, modelling, calibration, explanation, recourse and the interface depend on one another ({f:method})."]),
    ("sub", "Mapping with Knowledge Profile"),
    ("p", "{t:kp} links the knowledge required for EP1 to the knowledge profile. K1 (natural science) is not required by this project.", {"keep": True}),
    ("tpl", "kp", "Mapping with knowledge profile", "kp", [[" ", "✓", "✓", "✓", "✓", "✓", "✓", "✓"]], {}),
    ("bul", ["**K2 Mathematics:** empirical distributions, quantiles for the conformal ranges, Shapley values, bootstrap intervals and the corrected t-test.",
             "**K3 Engineering fundamentals:** programming, data structures and algorithms, such as the Hungarian assignment used for record linkage.",
             "**K4 Specialist knowledge:** gradient boosting, stacking, conformal prediction, SHAP and counterfactual recourse.",
             "**K5 Engineering design:** design of the CARE model, the recourse filters and the web application against stated requirements ({t:req}).",
             "**K6 Engineering practice:** a reproducible notebook, a locked environment, recorded versions and automated functional tests.",
             "**K7 Comprehension:** the consequences of labelling students and the limits of the results (Sections {s:c5_impact} and {s:c6_lim}).",
             "**K8 Research literature:** recent studies on explainable student models and counterfactual recourse (Section {s:c2_lit})."]),
    ("h3", "Engineering Activities", "c5_ea"),
    ("p", "{t:ea} maps the project to the complex engineering activities, followed by the justification.", {"keep": True}),
    ("tpl", "ea", "Mapping with complex engineering activities", "ea", [["✓"] * 5], {}),
    ("bul", ["**EA1 Range of resources:** survey data from two sources, open-source libraries (scikit-learn, XGBoost, LightGBM, CatBoost, SHAP, DiCE, Optuna, FastAPI), a personal computer and supervision.",
             "**EA2 Level of interaction:** the data, modelling and interface work had to be coordinated; the application imports the same module and model bundle as the experiment.",
             "**EA3 Innovation:** feasible-target recourse with multi-model agreement and gain checks on top of calibrated, exactly explained predictions, and a record-level audit of the labels.",
             "**EA4 Consequences for society and environment:** the risk of mislabelling students is limited by ranges, warnings, usage rules and no storage of uploaded data; energy use is low.",
             "**EA5 Familiarity:** the work goes beyond a standard prediction pipeline by adding audit, calibration and reliability steps, which required principles-based reasoning rather than routine procedures."]),
    ("h2", "PO-Wise Evidence Traceability Matrix", "c5_po"),
    ("p", "{t:po} links each programme outcome (PO) to the course outcome (CO), the claim, the evidence in this report and the assessment method.", {"keep": True}),
    ("tpl", "po", "PO-wise evidence traceability matrix", "po", [
        ["PO1", "CO1", "Identification of a real-life complex engineering problem", "Problem statement, objectives, reviewed literature", "{s:c1_intro}, {s:c1_obj}, {s:c2_lit}–{s:c2_gap}", "Report + Presentation"],
        ["PO2", "CO2", "Analysis of design goals, problem aspects and alternatives", "Gap analysis, reference models, ablation", "{s:c2_gap}, {s:c3_ref}, {s:c4_abl}", "Report + Presentation"],
        ["PO3", "CO5", "Design and development of a solution meeting specified needs", "Requirements, CARE model, recourse filters, web application", "{s:c3_req}, {s:c3_care}–{s:c3_recourse}, {s:c4_demo}", "Report + Presentation + Project"],
        ["PO4", "CO3", "Investigation of problem domains through literature and goal definition", "Literature review, data audit, evaluation protocol, post-hoc audit", "{s:c2_lit}, {s:c3_audit}, {s:c3_eval}, {s:c4_posthoc}", "Report + Presentation"],
        ["PO5", "CO6", "Use of appropriate methods, resources and engineering/IT tools", "Python ML stack, Optuna, SHAP, DiCE, FastAPI, uv; functional tests", "{s:c4_setup}, {s:c4_demo}", "Report + Presentation + Project"],
        ["PO6", "CO7", "Assessment of relevant professional, safety, legal and societal responsibilities", "Standards, impact and usage rules", "{s:c5_std}–{s:c5_impact}", "Report + Project"],
        ["PO7", "CO8", "Evaluation of sustainability and broader impacts", "Environmental impact and sustainability plan", "{s:c5_soc}, {s:c5_sus}", "Report + Project"],
        ["PO8", "CO9", "Application of ethical principles and professional norms", "Usage rules, disclosure of the protocol, fairness audit", "{s:c5_eth}, {s:c3_eval}, {s:c4_fair}", "Report"],
        ["PO9", "CO10", "Individual/team collaboration and professional execution", "Plan, task allocation and demonstrated system", "{s:c3_plan}–{s:c3_task}, {s:c4_demo}", "Project"],
        ["PO10", "CO11", "Engineering communication and presentation of work", "This report, model card and application demonstration", "{s:c4_demo}, {s:c5_ea}", "Report + Presentation + Project"],
        ["PO11", "CO4", "Economic analysis, cost estimation and project management", "Plan, risk register and budget comparison", "{s:c3_plan}–{s:c3_risk}, {s:c5_pm}", "Report + Presentation"],
        ["PO12", "CO12", "Evidence of self-directed learning and readiness for further development", "Learning reflection, limitations and future work", "{s:c6_lim}–{s:c6_future}", "Report + Project"]],
     {"header": ["PO", "CO", "Activity / Claim", "Evidence Artifact", "Relevant Section", "Assessment Evidence"], "sz": 19}),
    ("h2", "Summary", "c5_sum"),
    ("p", "This chapter related the project to software, hardware and communication standards, discussed its impact, ethics and sustainability, compared two budget options, mapped the work to the attributes of complex engineering problems and activities, and traced each programme outcome to evidence in this report."),
]

CH6 = [
    ("p", "This chapter summarizes the work, states its limitations and the lessons learned, and outlines future work.", {"before": 240}),
    ("h2", "Summary", "c6_sum"),
    ("p", f"This project built CARE-Recourse, a system that predicts student standing, explains it, attaches 90% ranges and filters recommendations. After auditing the files, {NU:,} university and {NS:,} school records were analysed. CARE reached a university test MAE of {f3(S.MAE)} and R² of {f2(S.R2)}, clearly better than simple references and not clearly different from tuned tree models. The residual experts are the component with a demonstrated benefit. The ranges cover {pc(conf.loc['university', 'Mondrian coverage'])} and {pc(conf.loc['school', 'Mondrian coverage'])} of students. The web application delivers prediction, explanation, options, class lists and a model card."),
    ("p", "The main contribution is therefore not higher accuracy but a more trustworthy pipeline: audited labels, calibrated ranges, exact explanations and advice that must pass checks across several models."),
    ("h2", "Limitation", "c6_lim"),
    ("p", "The results are subject to the following limitations:", {"keep": True}),
    ("bul", ["The university file changes part-way through, and models transfer poorly between its parts. Accuracy on new students is unknown.",
             "Some grades in the source file were filled in. Rows that could be identified were excluded; 137 of the 956 university records could not be verified against the second file.",
             "School GPAs show little agreement between years in most of the file, and school behaviour is recorded in ranges.",
             "The test set is not fully untouched, because earlier runs informed three design choices.",
             "Hyper-parameters were tuned once on the training rows and kept fixed in cross-validation.",
             "Recommendations are associations learned by models and were not tested with students.",
             "The disability group is too small to audit, and no user study was carried out.",
             "[[Add limits of the sampling when the collection details are known.]]"]),
    ("p", "**Learning.** Several skills were learned independently during the project: record linkage with the Hungarian algorithm, conformal prediction, SHAP for a stacked model, counterfactual generation with DiCE, the statistical comparison of models with the paired bootstrap and corrected cross-validation, and building a web service with FastAPI. Learning to audit the data changed the project most: it revealed the problems of the Phase-I pipeline and led to the corrected final experiment."),
    ("h2", "Future Work", "c6_future"),
    ("p", "The work described in this report is complete. The following activities are planned or recommended and have not yet been carried out:", {"keep": True}),
    ("bul", ["Compare the files with the original responses and rerun the notebook on confirmed records.",
             "Collect a new cohort and use it once as an external test set.",
             "Use a stricter reliability gate and a plausibility check that can reject unrealistic profiles.",
             "Study recommended changes in a supervised pilot with advisors.",
             "Add authentication and secure deployment."]),
]

CHAPTERS = [(1, CH1), (2, CH2), (3, CH3), (4, CH4), (5, CH5), (6, CH6)]

ABSTRACT = (f"Student performance models are often judged by a single accuracy score, and their advice is rarely checked. This project presents CARE-Recourse, a system that predicts a student's standing, explains the prediction, attaches a 90% range to it, and proposes only those behavioural changes that pass several checks. Five algorithms (Ridge, Random Forest, XGBoost, LightGBM and CatBoost) were tuned and compared with the proposed model, which combines a shared stacked ensemble with a residual expert for each student group. A record-level audit linked the two university files and removed filled-in and unconfirmed grades, leaving {NU:,} university and {NS:,} school records. On the held-out university test set (n = 142), CARE reached a mean absolute error of {f3(S.MAE)} on the percentile scale, R² {f2(S.R2)} and an at-risk AUC of {f3(S.AUC)}. It was clearly better than previous GPA alone, Ridge and a conventional GPA/scale pipeline, but not distinguishable from the tuned tree models; Random Forest had the lowest error ({f3(RF.MAE)}). The residual experts were the one component with a clear benefit. The 90% ranges covered {pc(conf.loc['university', 'Mondrian coverage'])} of university and {pc(conf.loc['school', 'Mondrian coverage'])} of school students. School performance was barely predictable (R² {f2(SS.R2)}). Of {n_all} generated changes, {n_acc} passed all filters. A later audit showed that the university file changes part-way through and that a model trained on one part transfers poorly to the other, so the scores do not represent accuracy on new students. The main lessons are the value of label auditing, calibrated ranges and filtered advice, and the limits of high scores on a single survey file.")
KEYWORDS = "**Keywords:** student performance, explainable AI, SHAP, counterfactual explanations, conformal prediction, data quality."


# ------------------------------------------------------------------ numbering pre-pass (figures, tables, sections, citations)
def prepass():
    for chap, blks in CHAPTERS:
        sec = sub = nf = nt = 0
        for b in blks:
            k = b[0]
            if k == "h2":
                sec += 1; sub = 0; SECNUM[b[2]] = f"{chap}.{sec}"
            elif k == "h3":
                sub += 1; SECNUM[b[2]] = f"{chap}.{sec}.{sub}"
            elif k in ("fig", "lfig"):
                nf += 1; FIGNUM[b[1]] = f"{chap}.{nf}"
            elif k in ("tab", "tpl"):
                nt += 1; TABNUM[b[1]] = f"{chap}.{nt}"


def strings_in_order():
    for _, blks in CHAPTERS:
        for b in blks:
            k = b[0]
            if k in ("p", "eq", "sub"):
                yield b[1]
            elif k in ("bul", "num"):
                yield from b[1]
            elif k in ("fig", "lfig"):
                yield b[4]
            elif k == "tab":
                yield b[2]; yield from b[3]
                for r in b[4]:
                    yield from map(str, r)
            elif k == "tpl":
                yield b[2]
                opts = b[5] if len(b) > 5 else {}
                yield from opts.get("header", [])
                for r in b[4]:
                    yield from map(str, r)


# ------------------------------------------------------------------ build
doc = Document(TEMPLATE)
body = doc.element.body
ORIG = list(body)
TXT = lambda e: "".join(t.text or "" for t in e.iter(qn("w:t")))


def has_sect(e):
    return e.tag == qn("w:p") and e.find(qn("w:pPr")) is not None and e.find(qn("w:pPr")).find(qn("w:sectPr")) is not None


# template tables by their position, checked against their first header cell
TPL = {"lit": (210, "Author(s)"), "gap": (227, "Criterion"), "plan": (275, "Milestone"), "task": (283, "Student"),
       "risk": (288, "Risk / Challenge"), "budget": (363, "Cost Item"), "ep": (375, "EP1"), "kp": (384, "K1"),
       "ea": (395, "EA1"), "po": (400, "PO")}
TPL_EL = {}
for key, (idx, head) in TPL.items():
    t = ORIG[idx]
    assert t.tag == qn("w:tbl") and TXT(t.find(qn("w:tr")).find(qn("w:tc"))).strip().startswith(head), key
    TPL_EL[key] = t

# --- numbering: decimal level 2 for chapter 4 headings, a numbered-list definition, Times New Roman bullets
numbering = doc.part.numbering_part.element
abstracts = {a.get(qn("w:abstractNumId")): a for a in numbering.findall(qn("w:abstractNum"))}
lvl2_src = [l for l in abstracts["3"].findall(qn("w:lvl")) if l.get(qn("w:ilvl")) == "2"][0]
for aid in ("4", "7", "2"):
    for l in abstracts[aid].findall(qn("w:lvl")):
        if l.get(qn("w:ilvl")) == "2":
            abstracts[aid].replace(l, copy.deepcopy(lvl2_src))
num_abs = el(f"<w:abstractNum {nsdecls('w')} w:abstractNumId=\"90\"><w:multiLevelType w:val=\"hybridMultilevel\"/>"
             f"<w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/><w:lvlJc w:val=\"left\"/>"
             f"<w:pPr><w:ind w:left=\"820\" w:hanging=\"360\"/></w:pPr>{rpr(BODY)}</w:lvl></w:abstractNum>")
list(numbering.findall(qn("w:abstractNum")))[-1].addnext(num_abs)
NEXT_NUM = [90]


def new_numbered_list():
    NEXT_NUM[0] += 1
    numbering.append(el(f"<w:num {nsdecls('w')} w:numId=\"{NEXT_NUM[0]}\"><w:abstractNumId w:val=\"90\"/>"
                        f"<w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"1\"/></w:lvlOverride></w:num>"))
    return NEXT_NUM[0]


def render(chap, blk):
    k = blk[0]
    o = blk[2] if k == "p" and len(blk) > 2 else {}
    if k == "p":
        return [para(blk[1], before=o.get("before", 0), keep=o.get("keep", False))]
    if k == "h2":
        return [heading(2, blk[1], chap)]
    if k == "h3":
        return [heading(3, blk[1], chap)]
    if k == "sub":
        return [para(f"**{blk[1]}**", jc="left", before=200, after=100, keep=True)]
    if k == "eq":
        return [para(blk[1], jc="center", before=60, after=120, left=0, right=0)]
    if k == "bul":
        return [para(t, numpr=(0, 8), left=820, hanging=360, after=60, keep=False) for t in blk[1]][:-1] + \
               [para(blk[1][-1], numpr=(0, 8), left=820, hanging=360, after=120)]
    if k == "num":
        nid = new_numbered_list()
        ps = [para(t, numpr=(0, nid), left=820, hanging=360, after=60) for t in blk[1]]
        ps[-1] = para(blk[1][-1], numpr=(0, nid), left=820, hanging=360, after=120)
        return ps
    if k == "fig":
        _, label, file, width, cap = blk
        p = para("", jc="center", before=120, after=60, line=240, left=0, right=0, keep=True)
        Paragraph(p, doc._body).add_run().add_picture(FIG(file), width=Cm(width))
        num = FIGNUM[label]
        return [p, caption("Figure", num, num.endswith(".1"), cap, False)]
    if k == "lfig":                                      # wide diagram on its own landscape page
        _, label, file, width, cap = blk
        before = el(f"<w:p {nsdecls('w')}><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/>"
                    f"<w:rPr><w:sz w:val=\"2\"/><w:szCs w:val=\"2\"/></w:rPr></w:pPr></w:p>")
        before.find(qn("w:pPr")).append(section_copy(landscape=False))
        p = para("", jc="center", before=0, after=60, line=240, left=0, right=0, keep=True)
        Paragraph(p, doc._body).add_run().add_picture(figure_crop(file), width=Cm(width))
        num = FIGNUM[label]
        cap_p = caption("Figure", num, num.endswith(".1"), cap, False)
        cap_p.find(qn("w:pPr")).append(section_copy(landscape=True))
        return [before, p, cap_p]
    if k == "tab":
        _, label, cap, header, rows, widths = blk[:6]
        opts = blk[6] if len(blk) > 6 else {}
        num = TABNUM[label]
        return [caption("Table", num, label == FIRST_TAB[chap], cap, True),
                new_table(header, rows, widths, sz=opts.get("sz", TAB), aligns=opts.get("aligns")), el(SPACER)]
    if k == "tpl":
        _, label, cap, key, rows, opts = blk
        tbl = TPL_EL[key]
        if key == "kp":                                  # keep the label and name rows, fill the tick row
            trs = tbl.findall(qn("w:tr"))
            for tc, v in zip(trs[2].findall(qn("w:tc")), rows[0]):
                set_cell(tc, v, 24, False, "center")
            tbl.remove(trs[3])
        elif key in ("ep", "ea"):
            trs = tbl.findall(qn("w:tr"))
            for tc, v in zip(trs[1].findall(qn("w:tc")), rows[0]):
                set_cell(tc, v, 24, False, "center")
        else:
            fill_table(tbl, rows, opts.get("header"), opts.get("widths"), opts.get("sz", TAB))
        num = TABNUM[label]
        return [caption("Table", num, label == FIRST_TAB[chap], cap, True), tbl, el(SPACER)]
    raise ValueError(k)


prepass()
FIRST_TAB = {chap: next((b[1] for b in blks if b[0] in ("tab", "tpl")), None) for chap, blks in CHAPTERS}
for s in strings_in_order():                             # fixes the citation order (IEEE: order of first use)
    for tok in TOK.findall(s):
        if tok.startswith("{c:"):
            resolve(tok)

dropped_sect_rids = []
CUR = {}
EXTRA_SECTS = []                                         # sections added around landscape figures


def section_copy(landscape):
    sp = copy.deepcopy(CUR["sect"])
    for x in sp.findall(qn("w:pgNumType")):
        sp.remove(x)
    if landscape:
        sz = sp.find(qn("w:pgSz"))
        sz.set(qn("w:w"), "16838"); sz.set(qn("w:h"), "11906"); sz.set(qn("w:orient"), "landscape")
    EXTRA_SECTS.append(sp)
    return sp


def figure_crop(file):
    """Cut the slide title off a diagram exported from PowerPoint and trim the white border."""
    from PIL import Image, ImageChops
    src = os.path.join(HERE, "figures", file)
    im = Image.open(src).convert("RGB")
    top = int(im.height * 1.18 / 7.5)                    # below the slide title and subtitle
    body_im = im.crop((0, top, im.width, im.height))
    box = ImageChops.difference(body_im, Image.new("RGB", body_im.size, "white")).getbbox()
    pad = 12
    out = body_im.crop((max(box[0] - pad, 0), max(box[1] - pad, 0), min(box[2] + pad, body_im.width), min(box[3] + pad, body_im.height)))
    path = os.path.join(HERE, "figures", file.replace(".png", "_report.png"))
    out.save(path)
    return path


def rebuild_chapter(chap, blks):
    kids = list(body)
    label = next(i for i, e in enumerate(kids) if e.tag == qn("w:p") and TXT(e).strip() == f"Chapter {chap}")
    h1 = next(i for i in range(label + 1, len(kids)) if kids[i].tag == qn("w:p") and "Heading1" in
              [s.get(qn("w:val")) for s in kids[i].iter(qn("w:pStyle"))])
    stop = next(i for i in range(h1 + 1, len(kids)) if kids[i].tag == qn("w:p") and (
        TXT(kids[i]).strip() == f"Chapter {chap + 1}" or (TXT(kids[i]).strip() == "References" and
                                                          "Heading1" in [s.get(qn("w:val")) for s in kids[i].iter(qn("w:pStyle"))])))
    sects = [i for i in range(h1 + 1, stop) if has_sect(kids[i])]
    last = sects[-1]
    final_sect = kids[last].find(qn("w:pPr")).find(qn("w:sectPr"))
    CUR["sect"] = final_sect
    for i in sects[:-1]:                                 # merge sections that split a chapter in the template
        sp = kids[i].find(qn("w:pPr")).find(qn("w:sectPr"))
        dropped_sect_rids.extend(fr.get(qn("r:id")) for fr in sp.findall(qn("w:footerReference")))
    for i in range(h1 + 1, last + 1):
        body.remove(kids[i])
    anchor = kids[h1]
    for blk in blks:
        for e in render(chap, blk):
            anchor.addnext(e); anchor = e
    end = el(f"<w:p {nsdecls('w')}><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/>"
             f"<w:rPr><w:sz w:val=\"2\"/><w:szCs w:val=\"2\"/></w:rPr></w:pPr></w:p>")
    end.find(qn("w:pPr")).append(final_sect)
    anchor.addnext(end)


for chap, blks in CHAPTERS:
    rebuild_chapter(chap, blks)

# --- references
kids = list(body)
ref_h = next(i for i, e in enumerate(kids) if e.tag == qn("w:p") and TXT(e).strip() == "References")
for e in kids[ref_h + 1:]:
    if e.tag == qn("w:p"):
        body.remove(e)
anchor = kids[ref_h]
spacer = para("", after=120, line=240); anchor.addnext(spacer); anchor = spacer
for key in CITES:
    p = para(REFS[key], jc="left", sz=22, after=100, line=252, left=500, right=0, hanging=500, numpr=(0, 1))
    anchor.addnext(p); anchor = p
unused = [k for k in REFS if k not in CITES]
assert not unused, f"references never cited: {unused}"


# --- front matter
def set_runs(p, text, sz=BODY, b=False, keep_ppr=True):
    for r in list(p):
        if r.tag in (qn("w:r"), qn("w:hyperlink")):
            p.remove(r)
    for r in el(f"<w:p {nsdecls('w')}>{runs(text, sz, b)}</w:p>"):
        p.append(r)


def cover_line(i, text, sz, b=True):
    set_runs(ORIG[i], text, sz, b)


cover_line(0, "CARE-Recourse", 44)
cover_line(1, "Calibrated, Agreement-Checked, Reachable and Explained Recourse for Student Performance", 32)
cover_line(4, STUDENTS[0][0], 24); cover_line(5, f"ID: {STUDENTS[0][1]}", 24)
for i in (6, 7, 8):                                       # second student block of the template
    ORIG[i].getparent().remove(ORIG[i])
cover_line(16, SUPERVISOR[0], 24, False); cover_line(17, SUPERVISOR[1], 24, False)
cover_line(23, CO_SUPERVISOR[0], 24, False); cover_line(24, CO_SUPERVISOR[1], 24, False)
cover_line(32, "[[Month Year]]", 24)

set_runs(ORIG[38], f"This project titled “{TITLE}”, submitted by {STUDENTS[0][0]} (ID: {STUDENTS[0][1]}) to the Department of Computer Science and Engineering, Daffodil International University, has been accepted as satisfactory for the partial fulfillment of the requirements for the degree of B.Sc. in Computer Science and Engineering and approved as to its style and contents. The final presentation/defense was held on [[DD Month YYYY]].")
set_runs(ORIG[80], f"I hereby declare that this project has been done by me under the supervision of **{SUPERVISOR[0]}**, **{SUPERVISOR[1]}**, Department of Computer Science and Engineering, Daffodil International University. I also declare that neither this project nor any part of this project has been submitted elsewhere for the award of any degree or diploma.")
set_runs(ORIG[86], f"**{SUPERVISOR[0]}**"); set_runs(ORIG[87], SUPERVISOR[1])
set_runs(ORIG[95], f"**{CO_SUPERVISOR[0]}**"); set_runs(ORIG[96], CO_SUPERVISOR[1])
set_runs(ORIG[103], f"**{STUDENTS[0][0]}**"); set_runs(ORIG[104], f"Student ID: {STUDENTS[0][1]}")
for i in range(107, 113):                                # second team-member block of the template
    ORIG[i].getparent().remove(ORIG[i])
set_runs(ORIG[113], "")                                  # keeps the section break
set_runs(ORIG[123], f"I am grateful and wish my profound indebtedness to **{SUPERVISOR[0]}**, **{SUPERVISOR[1]}**, Department of Computer Science and Engineering, Daffodil International University, Dhaka, Bangladesh. Deep knowledge and keen interest of my supervisor in the field of Artificial Intelligence and Machine Learning to carry out this project. His endless patience, scholarly guidance, continual encouragement, constant and energetic supervision, constructive criticism, valuable advice, reading many inferior drafts, and correcting them at all stages have made it possible to complete this project.")
def clone(e):
    c = copy.deepcopy(e)
    for b in list(c.iter(qn("w:bookmarkStart"), qn("w:bookmarkEnd"))):
        b.getparent().remove(b)
    return c


set_runs(ORIG[119], "This work would not have been possible without the support and contributions of many individuals over the past two semesters. I am deeply grateful to everyone who has assisted me in one way or another.")
set_runs(ORIG[121], "First, I express my heartfelt thanks and gratefulness to the almighty for His divine blessing making it possible for me to complete the **Final Year Design Project (FYDP)** successfully.")
set_runs(ORIG[125], "I would like to express my heartfelt gratitude to the Head of the Department of Computer Science and Engineering, for his kind help in finishing my project and also to other faculty members and the staff of the Department of Computer Science and Engineering, Daffodil International University.")
set_runs(ORIG[127], "I would like to thank my entire course-mates at Daffodil International University, who took part in this discussion while completing the coursework.")
set_runs(ORIG[129], "Finally, I must acknowledge with due respect the constant support and patience of my parents.")
co_par = clone(ORIG[123])
set_runs(co_par, f"I am also grateful to my co-supervisor, **{CO_SUPERVISOR[0]}**, **{CO_SUPERVISOR[1]}**, Department of Computer Science and Engineering, Daffodil International University, for valuable guidance and helpful feedback throughout the project.")
ORIG[123].addnext(co_par); ORIG[123].addnext(clone(ORIG[124]))
FRONT = list(range(35, 130))                              # approval, declaration and acknowledgements: 12 pt text
for e in [ORIG[i] for i in FRONT] + [co_par]:
    for sz in e.iter(qn("w:sz"), qn("w:szCs")):
        if sz.get(qn("w:val")) == "22":
            sz.set(qn("w:val"), "24")

abstract_p = clone(ORIG[134])
abstract_p.find(qn("w:pPr")).remove(abstract_p.find(qn("w:pPr")).find(qn("w:sectPr")))
set_runs(abstract_p, ABSTRACT)
ORIG[134].addprevious(abstract_p)
spacing = abstract_p.find(qn("w:pPr")).find(qn("w:spacing"))
if spacing is not None:
    spacing.set(qn("w:after"), "200")
set_runs(ORIG[134], KEYWORDS)
n_words = len(ABSTRACT.split())

# --- front-matter headings in the table of contents
styles = doc.styles.element
styles.append(el(f"<w:style {nsdecls('w')} w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"FrontMatterHeading\">"
                 f"<w:name w:val=\"Front Matter Heading\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/><w:qFormat/>"
                 f"<w:rPr><w:b/><w:bCs/></w:rPr></w:style>"))
for i in (35, 77, 116, 132, 141, 147):
    ppr = ORIG[i].find(qn("w:pPr"))
    ppr.insert(0, el(f"<w:pStyle {nsdecls('w')} w:val=\"FrontMatterHeading\"/>"))
    # bold comes from the style, so the table of contents does not copy it into its entries
    for rp in ORIG[i].iter(qn("w:rPr")):
        for tag in ("w:b", "w:bCs"):
            for x in rp.findall(qn(tag)):
                rp.remove(x)
        if i in (141, 147):                               # "List of Figures/Tables" headings stay regular
            fonts = rp.find(qn("w:rFonts"))
            pos = list(rp).index(fonts) + 1 if fonts is not None else 0
            rp.insert(pos, el(f"<w:b {nsdecls('w')} w:val=\"0\"/>"))
            rp.insert(pos + 1, el(f"<w:bCs {nsdecls('w')} w:val=\"0\"/>"))
for it in body.iter(qn("w:instrText")):
    if it.text and it.text.strip().startswith("TOC \\h \\u"):
        it.text = ' TOC \\h \\z \\t "Front Matter Heading,1,Heading 1,1,Heading 3,2,Heading 4,3" '

# --- remove the template's example figure (already gone if Chapter 3 was rebuilt)
ex = ORIG[253]
if ex.getparent() is not None:
    ex.getparent().remove(ex)

# --- page numbers: one footer layout per section with a PAGE field; roman front matter, arabic from Chapter 1
FOOT = (f"<w:p {nsdecls('w')}><w:pPr>"
        f"<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/><w:ind w:left=\"230\" w:right=\"0\"/></w:pPr>"
        f"<w:r>{rpr(20, i=True)}<w:t xml:space=\"preserve\">©Daffodil International University</w:t></w:r><w:r>{rpr(22)}<w:ptab w:relativeTo=\"margin\" w:alignment=\"right\" w:leader=\"none\"/></w:r>"
        f"<w:fldSimple w:instr=\" PAGE \"><w:r>{rpr(22)}<w:t>1</w:t></w:r></w:fldSimple></w:p>")
all_sects = [e.find(qn("w:pPr")).find(qn("w:sectPr")) for e in body if has_sect(e)] + [body.find(qn("w:sectPr"))]
sect_list = [sp for sp in all_sects if not any(sp is x for x in EXTRA_SECTS)]
for sp in EXTRA_SECTS:                                  # landscape figure pages continue the arabic numbering
    sp.find(qn("w:pgMar")).addnext(el(f"<w:pgNumType {nsdecls('w')} w:fmt=\"decimal\"/>"))
ORDER = ["cover", "approval", "declaration", "ack", "abstract", "toc", "lof", "lot", "ch1", "ch2", "ch3", "ch4", "ch5", "ch6", "refs"]
assert len(sect_list) == len(ORDER), len(sect_list)
SECT_CHILD_ORDER = ["headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc",
                    "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg"]
rewritten = set()
for name, sp in zip(ORDER, sect_list):
    old = sp.find(qn("w:pgNumType"))
    if old is not None:
        sp.remove(old)
    if name == "cover":
        continue
    start = name in ("approval", "ch1")
    pg = el(f"<w:pgNumType {nsdecls('w')} w:fmt=\"{'lowerRoman' if name in ORDER[1:8] else 'decimal'}\"{' w:start=\"1\"' if start else ''}/>")
    pos = SECT_CHILD_ORDER.index("pgNumType")
    after = [c for c in sp if c.tag.split("}")[1] in SECT_CHILD_ORDER[:pos]]
    (after[-1].addnext(pg) if after else sp.insert(0, pg))
    for fr in sp.findall(qn("w:footerReference")):
        if fr.get(qn("w:type")) != "default":
            continue
        part = doc.part.related_parts[fr.get(qn("r:id"))]
        if id(part) in rewritten:
            continue
        rewritten.add(id(part))
        root = part.element
        for c in list(root):
            root.remove(c)
        root.append(el(FOOT))
        for rid, rel in list(part.rels.items()):
            if rel.reltype.endswith("/image"):
                part.drop_rel(rid)

for rid in set(dropped_sect_rids):
    doc.part.drop_rel(rid)
for rid, rel in list(doc.part.rels.items()):
    if rel.reltype.endswith("/image") and not body.xpath(f".//*[@r:embed='{rid}']"):
        doc.part.drop_rel(rid)

# --- Times New Roman everywhere (symbol fonts for ticks and the second-level bullet are kept)
KEEP_FONTS = {TICK_FONT, "Courier New"}
parts = [doc.element, styles, numbering] + [r.target_part.element for r in doc.part.rels.values() if r.reltype.endswith("/footer")]
for root in parts:
    for rf in root.iter(qn("w:rFonts")):
        cur = rf.get(qn("w:ascii"))
        if cur in KEEP_FONTS:
            continue
        for a in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
            rf.attrib.pop(qn("w:" + a), None)
        for a in ("ascii", "hAnsi", "cs", "eastAsia"):
            rf.set(qn("w:" + a), FONT)
theme = doc.part.part_related_by("http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme")
theme._blob = re.sub(r'(<a:(?:major|minor)Font>\s*<a:latin typeface=")[^"]*(")', r"\g<1>" + FONT + r"\g<2>",
                     theme.blob.decode("utf-8")).encode("utf-8")
settings = doc.settings.element
for tag in ("embedTrueTypeFonts", "embedSystemFonts", "saveSubsetFonts"):
    for x in settings.findall(qn("w:" + tag)):
        settings.remove(x)

# --- clean-up: revision-style grid changes, unmatched bookmarks, duplicate paragraph ids
for x in list(doc.element.iter(qn("w:tblGridChange"))):
    x.getparent().remove(x)
starts = {b.get(qn("w:id")): b for b in doc.element.iter(qn("w:bookmarkStart"))}
ends = {b.get(qn("w:id")): b for b in doc.element.iter(qn("w:bookmarkEnd"))}
for i in set(starts) ^ set(ends):
    b = starts.get(i) if i in starts else ends.get(i)
    b.getparent().remove(b)
W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"
seen = set()
for p in doc.element.iter(qn("w:p")):
    pid = p.get(W14 + "paraId")
    if pid is not None:
        if pid in seen:
            del p.attrib[W14 + "paraId"]
            p.attrib.pop(W14 + "textId", None)
        seen.add(pid)

cp = doc.core_properties
cp.title, cp.author, cp.subject = TITLE, ", ".join(s[0] for s in STUDENTS), "Final Year Design Project Report"
cp.last_modified_by, cp.comments, cp.keywords = "", "", "student performance, explainable AI, conformal prediction, counterfactual recourse"
doc.save(OUT)
print("saved", os.path.abspath(OUT))
print("abstract words:", n_words, "| references:", len(CITES), "| figures:", len(FIGNUM), "| tables:", len(TABNUM))
