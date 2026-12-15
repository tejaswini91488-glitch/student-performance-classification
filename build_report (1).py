"""
Builds the Machine Learning Case Study report (.docx) in the college format.
Usage: python build_report.py [results_dir] [output.docx]
If results_dir/results.json (from analysis.py) exists, all numbers/figures are filled in.
Otherwise yellow-highlighted «placeholders» are left for those items.
Yellow-highlighted text = something you must fill/verify before submission.
"""
import sys, os, json, re
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX, WD_BREAK
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

RDIR = sys.argv[1] if len(sys.argv) > 1 else "output"
OUTFILE = sys.argv[2] if len(sys.argv) > 2 else "ML_Case_Study_Report.docx"
RJ = os.path.join(RDIR, "results.json")
R = json.load(open(RJ)) if os.path.exists(RJ) else None
FIGDIR = os.path.join(RDIR, "figures")

TITLE = "Student Academic Performance Classification"
FONT = "Times New Roman"
doc = Document()

# ------------------------------------------------------------------ styles
def set_font(style, size, bold=False):
    style.font.name = FONT; style.font.size = Pt(size); style.font.bold = bold
    style.font.color.rgb = RGBColor(0, 0, 0)
    rpr = style.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rpr.append(rf)
    for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rf.set(qn(a), FONT)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rf.get(qn(a)) is not None:
            del rf.attrib[qn(a)]

normal = doc.styles["Normal"]; set_font(normal, 12)
normal.paragraph_format.line_spacing = 1.5
normal.paragraph_format.space_after = Pt(6)
normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
for name, size in (("Heading 1", 16), ("Heading 2", 14), ("Heading 3", 12)):
    st = doc.styles[name]; set_font(st, size, True)
    st.paragraph_format.space_before = Pt(12); st.paragraph_format.space_after = Pt(6)
    st.paragraph_format.keep_with_next = True
    st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_font(doc.styles["Caption"], 11, True)

def page_setup(sec):
    sec.page_width = Inches(8.27); sec.page_height = Inches(11.69)
    sec.left_margin = Inches(1.0)
    sec.right_margin = sec.top_margin = sec.bottom_margin = Inches(0.8)

page_setup(doc.sections[0])

# ------------------------------------------------------------------ helpers
def add_runs(p, text, bold=False, italic=False, size=None):
    """text with «...» segments is highlighted yellow (to be filled / verified)."""
    for part in re.split(r"(«[^»]*»)", text):
        if not part:
            continue
        hl = part.startswith("«")
        r = p.add_run(part[1:-1] if hl else part)
        r.bold = bold; r.italic = italic
        r.font.name = FONT
        if size: r.font.size = Pt(size)
        if hl: r.font.highlight_color = WD_COLOR_INDEX.YELLOW
    return p

def P(text="", bold=False, italic=False, align=None, size=None, space_after=None):
    p = doc.add_paragraph()
    add_runs(p, text, bold, italic, size)
    if align == "center": p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "left": p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    if space_after is not None: p.paragraph_format.space_after = Pt(space_after)
    return p

def H1(t, newpage=True):
    if newpage: doc.add_page_break()
    return doc.add_heading(t.upper(), level=1)
def H2(t): return doc.add_heading(t, level=2)
def H3(t): return doc.add_heading(t, level=3)

def bullets(items):
    for it in items:
        p = doc.add_paragraph(style="List Bullet"); add_runs(p, it)
        p.paragraph_format.line_spacing = 1.5

def shade(cell, color):
    tcPr = cell._tc.get_or_add_tcPr(); sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), color); tcPr.append(sh)

def table(caption, headers, rows, widths=None, size=10.5):
    c = P(caption, bold=True, align="center", size=11, space_after=3)
    c.paragraph_format.keep_with_next = True
    t = doc.add_table(rows=1, cols=len(headers)); t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        cell = t.rows[0].cells[i]; cell.text = ""; add_runs(cell.paragraphs[0], h, bold=True, size=size); shade(cell, "D9E2F3")
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""; pp = cells[i].paragraphs[0]; add_runs(pp, str(v), size=size)
            pp.alignment = WD_ALIGN_PARAGRAPH.LEFT; pp.paragraph_format.line_spacing = 1.0; pp.paragraph_format.space_after = Pt(2)
    if widths:
        t.autofit = False
        for i, w in enumerate(widths): t.columns[i].width = Inches(w)
        for row in t.rows:
            for i, w in enumerate(widths): row.cells[i].width = Inches(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)
    return t

def figure(fname, caption, width=5.6):
    path = os.path.join(FIGDIR, fname)
    if os.path.exists(path):
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.keep_with_next = True; p.add_run().add_picture(path, width=Inches(width))
    else:
        P(f"«[Insert figure: figures/{fname} - generated by analysis.py]»", align="center")
    P(caption, bold=True, align="center", size=11)

def fld(paragraph, instr):
    r = paragraph.add_run()
    for kind, txt in (("begin", None), (None, instr), ("separate", None), (None, "1"), ("end", None)):
        if kind:
            e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), kind)
        elif txt == instr:
            e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = instr
        else:
            e = OxmlElement("w:t"); e.text = txt
        r._r.append(e)

def footer_pagenum(sec, fmt):
    sec.footer.is_linked_to_previous = False
    p = sec.footer.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in list(p.runs): r._r.getparent().remove(r._r)
    fld(p, "PAGE")
    for r in p.runs: r.font.name = FONT; r.font.size = Pt(11)
    pg = sec._sectPr.find(qn("w:pgNumType"))
    if pg is None:
        pg = OxmlElement("w:pgNumType"); sec._sectPr.append(pg)
    pg.set(qn("w:fmt"), fmt); pg.set(qn("w:start"), "1")

def new_section():
    s = doc.add_section(WD_SECTION.NEW_PAGE); page_setup(s); return s

def pct(x): return f"{x * 100:.2f}%"
def f3(x): return f"{x:.3f}"

# ------------------------------------------------------------------ result accessors
EXP = R["experiments"] if R else None
A = EXP["without_g1_g2"] if R else None   # Scenario A: no G1/G2
B = EXP["with_g1_g2"] if R else None      # Scenario B: with G1/G2
DS = R["dataset"] if R else None
def ph(label): return f"«{label}»"
def best_of(E, key="f1"):
    return max(E["models"].items(), key=lambda kv: kv[1][key])[0]
def n_rows(): return DS["rows"] if R else 395

# ================================================================== COVER PAGE
P("[COLLEGE NAME]".replace("[", "«").replace("]", "»"), bold=True, align="center", size=18)
P("«Department of Artificial Intelligence and Machine Learning»", bold=True, align="center", size=14)
for _ in range(2): P("")
P("MACHINE LEARNING CASE STUDY REPORT", bold=True, align="center", size=18)
P("")
P(TITLE.upper(), bold=True, align="center", size=16)
for _ in range(2): P("")
P("Submitted in partial fulfilment of the requirements for the", align="center")
P("V Semester Bachelor of Engineering", align="center")
P("in", align="center")
P("Artificial Intelligence and Machine Learning", bold=True, align="center")
P("")
P("Submitted by", bold=True, align="center")
for _ in range(4): P("«Student Name - USN»", align="center", space_after=0)
P("")
P("Under the guidance of", bold=True, align="center")
P("«Guide Name and Designation»", align="center")
P("")
P("«Academic Year»", bold=True, align="center")

# ================================================================== PRELIMINARY PAGES
s = new_section(); footer_pagenum(s, "lowerRoman")
P("CERTIFICATE", bold=True, align="center", size=16)
P(f"This is to certify that the Machine Learning Case Study report entitled “{TITLE}” is a bonafide work carried out by «Student Names and USNs», students of the Department of Artificial Intelligence and Machine Learning, «College Name», during the «Semester/Academic Year», in partial fulfilment of the requirements for the award of the Bachelor of Engineering degree.")
for _ in range(4): P("")
P("Guide Signature: ____________________          HOD Signature: ____________________", align="left")
P("Date: ____________________          Place: ____________________", align="left")

doc.add_page_break()
P("DECLARATION", bold=True, align="center", size=16)
P(f"We hereby declare that the work presented in this report entitled “{TITLE}” is carried out by us under the guidance of «Guide Name». The work is original to the best of our knowledge. All external sources, datasets, libraries and references used have been appropriately acknowledged. This report has not been submitted elsewhere for the award of any degree or diploma.")
P("Names and USNs:", bold=True, align="left")
for i in range(1, 5): P(f"{i}. ______________________________", align="left", space_after=2)

doc.add_page_break()
P("ACKNOWLEDGEMENT", bold=True, align="center", size=16)
P("We express our sincere gratitude to our project guide, «Guide Name», for the constant guidance, encouragement and valuable suggestions throughout this case study. We are thankful to «HOD Name», Head of the Department of Artificial Intelligence and Machine Learning, and to the Principal of «College Name» for providing the facilities and an encouraging academic environment.")
P("We also thank the faculty members of the department for their support, and the creators of the UCI Student Performance dataset, P. Cortez and A. Silva, whose openly shared data made this study possible. Finally, we thank our families and friends for their continued motivation.")

# ---- Abstract
doc.add_page_break()
P("ABSTRACT", bold=True, align="center", size=16)
if R:
    bA, bB = best_of(A), best_of(B)
    abs_res = (f"Two experimental scenarios were studied: one using only demographic, social, family and school attributes (best model: {bA}, "
               f"test accuracy {pct(A['models'][bA]['accuracy'])}, macro F1 {f3(A['models'][bA]['f1'])}) and one that additionally uses the earlier period grades G1 and G2 "
               f"(best model: {bB}, test accuracy {pct(B['models'][bB]['accuracy'])}, macro F1 {f3(B['models'][bB]['f1'])}).")
else:
    abs_res = ("Two experimental scenarios were studied: one using only demographic, social, family and school attributes and one that additionally uses the earlier period grades G1 and G2. "
               "«Insert best model, test accuracy and macro F1 for each scenario after running analysis.py»")
P(f"Early identification of students who are likely to perform poorly allows schools to provide timely academic support. This case study builds a multi-class classification system that predicts the academic performance level of secondary-school students as Low (final grade 0-9), Average (10-14) or High (15-20). "
  f"The study uses the UCI Student Performance dataset collected from two Portuguese secondary schools, which contains {n_rows()} records and 33 attributes describing student demographics, family background, social habits, school-related factors and period grades. "
  "Exploratory data analysis was carried out to understand the grade distribution and its relationship with factors such as past failures, absences and study time. The data were cleaned, categorical attributes were one-hot encoded, numeric attributes were standardised, and the data were split into 80% training and 20% test sets using stratified sampling, with all preprocessing fitted on the training data only to avoid leakage. "
  "Four classifiers - Decision Tree, Random Forest, Naive Bayes and K-Nearest Neighbours - were tuned with five-fold stratified cross-validated grid search and evaluated using accuracy, macro precision, recall, F1-score and confusion matrices. "
  + abs_res +
  " Permutation importance from the Random Forest was used to identify the factors that most influence performance. The report also discusses limitations such as class imbalance, small sample size and the strong dependence on earlier grades.")
P("Keywords: Student performance, classification, Decision Tree, Random Forest, Naive Bayes, K-Nearest Neighbours, educational data mining.", bold=False, align="left")

# ---- TOC, LoF, LoT, abbreviations
doc.add_page_break()
P("TABLE OF CONTENTS", bold=True, align="center", size=16)
p = doc.add_paragraph(); fld(p, 'TOC \\o "1-3" \\h \\z \\u')
P("«Open in Microsoft Word, right-click this area and choose Update Field > Update entire table before submission.»", italic=True, align="left", size=10)
doc.add_page_break()
P("LIST OF FIGURES", bold=True, align="center", size=16)
FIGS = [("Fig. 3.1", "Distribution of the final grade (G3) with class boundaries"), ("Fig. 3.2", "Class distribution of Low, Average and High performance"),
        ("Fig. 3.3", "Histograms of age, absences, study time and past failures"), ("Fig. 3.4", "Final grade versus number of past class failures"),
        ("Fig. 3.5", "Correlation matrix of numeric attributes"), ("Fig. 5.1", "Workflow of the proposed classification system"),
        ("Fig. 6.1", "Confusion matrices of the four classifiers (Scenario A)"), ("Fig. 6.2", "Test-set metric comparison of the classifiers (Scenario A)"),
        ("Fig. 6.3", "Top 10 influencing factors from Random Forest permutation importance")]
table("", ["Figure", "Title", "Page"], [[a, b, "«page»"] for a, b in FIGS], widths=[0.9, 4.6, 0.7])
P("LIST OF TABLES", bold=True, align="center", size=16)
TABS = [("Table 2.1", "Summary of literature survey"), ("Table 3.1", "Dataset overview"), ("Table 3.2", "Attribute description"),
        ("Table 3.3", "Descriptive statistics of selected numeric attributes"), ("Table 3.4", "Grade bands used to define performance classes"),
        ("Table 4.1", "Training and test split"), ("Table 5.1", "Hyperparameter search ranges and selected values"),
        ("Table 6.1", "Test results - Scenario A (without G1 and G2)"), ("Table 6.2", "Test results - Scenario B (with G1 and G2)"),
        ("Table 6.3", "Top influencing factors"), ("Table 6.4", "Sample predictions")]
table("", ["Table", "Title", "Page"], [[a, b, "«page»"] for a, b in TABS], widths=[0.9, 4.6, 0.7])
doc.add_page_break()
P("LIST OF ABBREVIATIONS", bold=True, align="center", size=16)
table("", ["Abbreviation", "Expansion"], [["ML", "Machine Learning"], ["EDA", "Exploratory Data Analysis"], ["UCI", "University of California, Irvine"],
      ["KNN", "K-Nearest Neighbours"], ["DT", "Decision Tree"], ["RF", "Random Forest"], ["NB", "Naive Bayes"], ["CV", "Cross-Validation"],
      ["ROC", "Receiver Operating Characteristic"], ["USN", "University Seat Number"]], widths=[1.5, 4.5])

# ================================================================== MAIN REPORT
s = new_section(); footer_pagenum(s, "decimal")
doc.add_heading("CHAPTER 1 – INTRODUCTION", level=1)
H2("1.1 Background")
P("Education is one of the most important drivers of individual and national development, and schools collect large amounts of data about their students: demographic details, family background, study habits, attendance and examination grades. Educational Data Mining applies machine learning techniques to such data in order to understand how students learn and to support better decisions. One of the most practical applications is predicting academic performance, because teachers and counsellors can then identify at-risk students early and provide timely help such as extra classes, mentoring or parental involvement.")
P("In secondary education in Portugal, the final grade is given on a scale of 0 to 20. Many factors can influence this grade, including the education level of the parents, the time the student spends studying, past failures, school absences, alcohol consumption and access to the internet. Machine learning classifiers can learn the relationship between these factors and the outcome from historical records and then predict the performance category of new students.")
H2("1.2 Problem Statement")
P("Predict students' academic performance using demographic, social, family and academic attributes. Categorize students into Low, Average and High performance levels based on final grades, identify influencing factors and compare classifiers.")
P("The proposed system takes the attributes of a student as input and classifies the student into one of three performance classes derived from the final grade G3: Low (0-9), Average (10-14) and High (15-20).")
H2("1.3 Objectives")
bullets(["To understand and analyse the UCI Student Performance dataset and derive the Low, Average and High performance classes from the final grade.",
         "To perform data preprocessing and exploratory data analysis to understand the data and its quality.",
         "To implement Decision Tree, Random Forest, Naive Bayes and K-Nearest Neighbours classifiers with tuned hyperparameters.",
         "To compare the classifiers using accuracy, macro precision, recall, F1-score and confusion matrices.",
         "To identify the factors that most influence student performance.",
         "To discuss limitations of the study and suggest possible improvements."])
H2("1.4 Scope of the Work")
P("The study uses only the UCI Student Performance dataset and the algorithms listed above. The prediction target is the three-class performance level derived from the final grade G3. Two scenarios are considered: Scenario A uses only demographic, social, family and school attributes, while Scenario B also uses the earlier period grades G1 and G2. The work is an academic demonstration; it has not been validated on other schools or deployed in a real institution, and the predictions should not be used for decisions about individual students without further validation.")
H2("1.5 Organization of the Report")
P("Chapter 2 reviews related work. Chapter 3 describes the dataset and presents the exploratory data analysis. Chapter 4 explains data preprocessing and feature engineering. Chapter 5 describes the model development, algorithms and implementation. Chapter 6 presents the results and performance evaluation. Chapter 7 concludes the report with limitations and future enhancements. References and appendices follow.")

# ---------------- Chapter 2
H1("CHAPTER 2 – LITERATURE SURVEY")
P("The following papers and sources relate to student performance prediction and to the algorithms used in this study.")
table("Table 2.1: Summary of literature survey", ["Sl. No.", "Author(s) and Year", "Title / Source", "Method Used", "Key Findings / Limitations"], [
    ["1", "P. Cortez and A. Silva, 2008", "Using data mining to predict secondary school student performance, Proc. FUBUTEC", "Decision Tree, Random Forest, Neural Network and SVM on the same Portuguese school data (the dataset used here)",
     "Showed that student grades can be predicted from school, demographic and social attributes, and that the earlier period grades G1 and G2 greatly improve prediction. Limited to two schools in one region."],
    ["2", "C. Romero and S. Ventura, 2010", "Educational data mining: a review of the state of the art, IEEE Trans. SMC Part C", "Survey of data mining methods applied to educational data",
     "Describes common tasks such as predicting performance and grouping students, and the main techniques used. A general survey, not a specific experiment."],
    ["3", "S. Kotsiantis, C. Pierrakeas and P. Pintelas, 2004", "Predicting students' performance in distance learning using machine learning techniques, Applied Artificial Intelligence", "Comparison of several supervised learners including Naive Bayes",
     "Showed that simple classifiers can predict student outcomes reasonably well and support early intervention. Used a distance-learning context, which differs from regular schools."],
    ["4", "L. Breiman, 2001", "Random forests, Machine Learning", "Ensemble of randomised decision trees with bagging",
     "Introduced Random Forest; shows that averaging many decorrelated trees reduces variance and gives robust accuracy and feature-importance estimates."],
    ["5", "J. R. Quinlan, 1986", "Induction of decision trees, Machine Learning", "Information-gain based decision tree learning",
     "Introduced the ID3 family of decision trees that are easy to interpret but prone to overfitting without pruning."]],
    widths=[0.4, 1.0, 1.6, 1.4, 2.0], size=9.5)
P("«Verify the details of each source against the original papers and add more sources if your guide requires more than five.»", italic=True, align="left", size=10)
H2("2.1 Research Gap / Motivation")
P("Earlier studies show that period grades are very strong predictors of the final grade, but in practice a school would like to identify at-risk students before many grades are available. This case study therefore compares the four classifiers in two scenarios - with and without G1 and G2 - and uses a simple three-level performance class that is easier for teachers to act on than the raw 0-20 grade. No claim of novelty is made; the work is a comparative study on a public dataset.")

# ---------------- Chapter 3
H1("CHAPTER 3 – DATASET DESCRIPTION AND EXPLORATORY DATA ANALYSIS")
H2("3.1 Dataset Source")
P("The UCI Student Performance dataset was created by P. Cortez and A. Silva (University of Minho, Portugal) and is available from the UCI Machine Learning Repository at https://archive.ics.uci.edu/dataset/320/student+performance. It describes student achievement in secondary education at two Portuguese schools (Gabriel Pereira and Mousinho da Silveira). The data were collected from school reports and questionnaires. The repository provides two CSV files with semicolon separators: student-mat.csv (Mathematics) and student-por.csv (Portuguese language). This study uses «student-mat.csv / student-por.csv - state which one». Date accessed: «15 December 2026». Licence: «verify the licence/usage conditions shown on the dataset page (the repository lists a Creative Commons licence)».")
H2("3.2 Dataset Overview")
rows_ = n_rows()
table("Table 3.1: Dataset overview", ["Property", "Details"], [
    ["Dataset name", "Student Performance (UCI Machine Learning Repository)"],
    ["Source / URL", "https://archive.ics.uci.edu/dataset/320/student+performance"],
    ["Number of records", f"{rows_}" + ("" if R else " «confirm for the file you use: 395 for Mathematics, 649 for Portuguese»")],
    ["Number of features", "32 attributes excluding the target (30 demographic/social/family/school attributes plus period grades G1 and G2); G3 is the final grade"],
    ["Target variable", "Performance class derived from G3 (Low / Average / High)"],
    ["Task type", "Multi-class classification"],
    ["File format", "CSV (semicolon separated)"]], widths=[1.7, 4.5])
H2("3.3 Attribute Description")
ATTR = [("school", "Categorical", "Student's school (GP or MS)", "Input"), ("sex", "Categorical", "Student's sex (F or M)", "Input"),
 ("age", "Numeric", "Age in years (15 to 22)", "Input"), ("address", "Categorical", "Home address type (urban or rural)", "Input"),
 ("famsize", "Categorical", "Family size (LE3 or GT3)", "Input"), ("Pstatus", "Categorical", "Parents' cohabitation status (together or apart)", "Input"),
 ("Medu", "Numeric (ordinal)", "Mother's education (0 none to 4 higher education)", "Input"), ("Fedu", "Numeric (ordinal)", "Father's education (0 to 4)", "Input"),
 ("Mjob", "Categorical", "Mother's job (teacher, health, services, at_home, other)", "Input"), ("Fjob", "Categorical", "Father's job", "Input"),
 ("reason", "Categorical", "Reason for choosing the school (home, reputation, course, other)", "Input"), ("guardian", "Categorical", "Student's guardian (mother, father, other)", "Input"),
 ("traveltime", "Numeric (ordinal)", "Home-to-school travel time (1 to 4)", "Input"), ("studytime", "Numeric (ordinal)", "Weekly study time (1 to 4)", "Input"),
 ("failures", "Numeric", "Number of past class failures", "Input"), ("schoolsup", "Categorical", "Extra educational support from school", "Input"),
 ("famsup", "Categorical", "Family educational support", "Input"), ("paid", "Categorical", "Extra paid classes in the subject", "Input"),
 ("activities", "Categorical", "Extra-curricular activities", "Input"), ("nursery", "Categorical", "Attended nursery school", "Input"),
 ("higher", "Categorical", "Wants to take higher education", "Input"), ("internet", "Categorical", "Internet access at home", "Input"),
 ("romantic", "Categorical", "In a romantic relationship", "Input"), ("famrel", "Numeric (ordinal)", "Quality of family relationships (1 to 5)", "Input"),
 ("freetime", "Numeric (ordinal)", "Free time after school (1 to 5)", "Input"), ("goout", "Numeric (ordinal)", "Going out with friends (1 to 5)", "Input"),
 ("Dalc", "Numeric (ordinal)", "Workday alcohol consumption (1 to 5)", "Input"), ("Walc", "Numeric (ordinal)", "Weekend alcohol consumption (1 to 5)", "Input"),
 ("health", "Numeric (ordinal)", "Current health status (1 to 5)", "Input"), ("absences", "Numeric", "Number of school absences", "Input"),
 ("G1", "Numeric", "First period grade (0 to 20)", "Input (Scenario B only)"), ("G2", "Numeric", "Second period grade (0 to 20)", "Input (Scenario B only)"),
 ("G3", "Numeric", "Final grade (0 to 20)", "Target (converted to classes)")]
table("Table 3.2: Attribute description", ["Sl. No.", "Attribute", "Data Type", "Description", "Role"], [[i + 1, *a] for i, a in enumerate(ATTR)], widths=[0.5, 0.9, 1.1, 2.7, 1.0], size=9.5)
P("The final grade G3 is converted into three performance classes as shown below.")
table("Table 3.4: Grade bands used to define performance classes", ["Class", "Final grade (G3)", "Meaning"],
      [["Low", "0 - 9", "Failing / at risk"], ["Average", "10 - 14", "Passing with moderate marks"], ["High", "15 - 20", "Good to excellent"]], widths=[1.3, 1.6, 3.2])
P("These cut-offs follow the commonly used Portuguese grading interpretation (below 10 is failing) and the grouping of higher grades as good performance. They are a design choice of this study and can be changed.")
H2("3.4 Exploratory Data Analysis")
if R:
    c = DS["class_counts"]
    P(f"The dataset file used has {DS['rows']} rows and {DS['cols']} columns before adding the derived class. It contains {DS['missing']} missing values and {DS['duplicates']} fully duplicated rows. The final grade G3 ranges from {DS['g3_min']} to {DS['g3_max']} with a mean of {DS['g3_mean']:.2f}. After applying the grade bands, the classes contain {c['Low']} Low, {c['Average']} Average and {c['High']} High students.")
    P("The first five records are shown below (selected columns).")
    table("Sample records (first five rows)", ["sex", "age", "studytime", "failures", "absences", "G1", "G2", "G3", "class"], DS["head"], size=9.5)
    table("Table 3.3: Descriptive statistics of selected numeric attributes", ["Attribute", "Count", "Mean", "Std", "Min", "Max"],
          [[r[0], int(r[1]), f"{r[2]:.2f}", f"{r[3]:.2f}", f"{r[4]:.0f}", f"{r[5]:.0f}"] for r in R["describe"]])
else:
    P("«Run analysis.py and rebuild this report to insert the dataset shape, missing-value count, class counts and sample records here.»")
    table("Table 3.3: Descriptive statistics of selected numeric attributes", ["Attribute", "Count", "Mean", "Std", "Min", "Max"], [["«run analysis.py»", "", "", "", "", ""]])
figure("fig3_1_g3_distribution.png", "Fig. 3.1: Distribution of the final grade (G3) with class boundaries")
P("Fig. 3.1 shows how the final grades are spread across the 0-20 scale and where the Low/Average and Average/High boundaries lie. Grades of zero usually correspond to students who did not complete the course; they form a separate small group at the left of the histogram" + (f" ({DS['g3_zero']} students in this file)" if R else "") + ".")
figure("fig3_2_class_distribution.png", "Fig. 3.2: Class distribution of Low, Average and High performance", 4.4)
P("Fig. 3.2 shows the number of students in each class. Unequal bars indicate class imbalance, which is why macro-averaged metrics are used in addition to accuracy.")
figure("fig3_3_feature_histograms.png", "Fig. 3.3: Histograms of age, absences, study time and past failures", 5.8)
P("Fig. 3.3 shows that most students are of typical secondary-school age, that absences are right-skewed with a few students having many absences, and that most students have no past failures.")
figure("fig3_4_g3_vs_failures.png", "Fig. 3.4: Final grade versus number of past class failures")
P("Fig. 3.4 compares the final grade for students with different numbers of past failures; a downward shift in the box plots indicates that past failures are associated with lower final grades.")
figure("fig3_5_correlation.png", "Fig. 3.5: Correlation matrix of numeric attributes", 5.8)
P("Fig. 3.5 shows the pairwise correlations. The period grades G1 and G2 are expected to be very strongly correlated with G3.")
H2("3.5 Observations from EDA")
if R:
    tc = ", ".join(f"{k} ({v:+.2f})" for k, v in R["top_corr_g3"][:5])
    P(f"The numeric attributes with the largest absolute correlation with G3 are: {tc}.")
else:
    P("«After running analysis.py, the strongest correlations with G3 are listed here.»")
bullets(["The period grades G1 and G2 are strongly related to G3, so including them makes the task much easier and can hide the effect of other factors. This is why two scenarios (without and with G1/G2) are evaluated.",
         "The classes are not perfectly balanced, so accuracy alone can be misleading; macro precision, recall and F1-score are also reported and the train/test split is stratified.",
         "Past failures show a visible relationship with the final grade, while the relationship of other attributes (for example absences) may be weaker; their influence is examined with the models in Chapter 6.",
         "Categorical attributes need encoding and numeric attributes have different ranges, which motivates one-hot encoding and standardisation (needed especially for KNN)."])

# ---------------- Chapter 4
H1("CHAPTER 4 – DATA PREPROCESSING AND FEATURE ENGINEERING")
H2("4.1 Data Cleaning")
if R:
    P(f"The data were inspected for missing values and duplicates. The file contains {DS['missing']} missing values and {DS['duplicates']} duplicated rows, so " + ("no imputation or removal of rows was necessary." if DS['missing'] == 0 and DS['duplicates'] == 0 else "these were handled as described in the code."))
else:
    P("The data were inspected for missing values and duplicates. «State the counts found by analysis.py (the original UCI files are documented to have no missing values).»")
P("Extreme values of absences were examined with histograms and box plots. They were retained because they represent real students and tree-based models are not sensitive to outliers; the scaling of numeric attributes limits their effect on KNN. Zero final grades were also retained because they are genuine outcomes (students who failed or dropped the course) that belong to the Low class.")
H2("4.2 Encoding and Feature Scaling")
P("The 17 categorical attributes (school, sex, address, famsize, Pstatus, Mjob, Fjob, reason, guardian, schoolsup, famsup, paid, activities, nursery, higher, internet and romantic) were converted using one-hot encoding, which avoids imposing an artificial order on nominal values. Numeric and ordinal attributes were standardised to zero mean and unit variance. Scaling is essential for KNN because it is distance-based, and it is harmless for the tree-based models; Gaussian Naive Bayes works on the encoded features. The same preprocessing pipeline is used for all models so that the comparison is fair.")
H2("4.3 Feature Selection / Feature Engineering")
P("No attribute was removed except for the target G3 and, in Scenario A, the period grades G1 and G2. The reasoning is that G1 and G2 are earlier grades in the same course; they make the prediction easier but are not available when we want to predict performance early. Two scenarios were therefore studied:")
bullets(["Scenario A: all attributes except G1, G2 and G3 (demographic, social, family and school attributes only).",
         "Scenario B: all attributes except G3 (includes G1 and G2)."])
P("The importance of the individual attributes is analysed after training using permutation importance on the Random Forest model (Chapter 6).")
H2("4.4 Training, Validation and Test Split")
P("The data were split into 80% training and 20% test sets using stratified sampling with random_state = 42, so that the class proportions are preserved in both subsets. A separate validation set was not used; instead, hyperparameters were selected with five-fold stratified cross-validation on the training set only. The one-hot encoder and the scaler are part of a scikit-learn Pipeline, so they are fitted only on the training folds and never on the test data, which prevents data leakage. The test set was used once, for the final evaluation.")
if R:
    tn, te = A["n_train"], A["n_test"]; tot = tn + te
    table("Table 4.1: Training and test split", ["Subset", "Number of Records", "Percentage"],
          [["Training", tn, pct(tn / tot)], ["Validation (5-fold CV inside training set)", "-", "-"], ["Testing", te, pct(te / tot)]], widths=[3.0, 1.7, 1.5])
    P(f"Class counts in the training set: Low {A['train_counts']['Low']}, Average {A['train_counts']['Average']}, High {A['train_counts']['High']}. Class counts in the test set: Low {A['test_counts']['Low']}, Average {A['test_counts']['Average']}, High {A['test_counts']['High']}.")
else:
    table("Table 4.1: Training and test split", ["Subset", "Number of Records", "Percentage"],
          [["Training", "«N»", "80%"], ["Validation (5-fold CV inside training set)", "-", "-"], ["Testing", "«N»", "20%"]], widths=[3.0, 1.7, 1.5])

# ---------------- Chapter 5
H1("CHAPTER 5 – MACHINE LEARNING MODEL DEVELOPMENT")
H2("5.1 Workflow / System Architecture")
P("Fig. 5.1 shows the workflow followed in this case study, from the raw dataset to the final prediction.")
figure("fig5_1_workflow.png", "Fig. 5.1: Workflow of the proposed classification system", 6.0)
H2("5.2 Algorithms Selected")
H3("5.2.1 Algorithm 1: Decision Tree")
P("A Decision Tree repeatedly splits the data using the attribute and threshold that best separate the classes, measured by Gini impurity, G = 1 - sum(p_k^2), or by entropy, H = -sum(p_k log2 p_k). Each leaf predicts the majority class of the training samples that reach it. It was selected because it is easy to interpret - a teacher can read the rules - and handles mixed attribute types. Important hyperparameters are the splitting criterion, max_depth and min_samples_leaf. A fully grown tree tends to overfit, so depth and leaf size are tuned.")
H3("5.2.2 Algorithm 2: Random Forest")
P("A Random Forest builds many decision trees on bootstrap samples of the training data, using a random subset of attributes at each split, and predicts by majority vote. Averaging many decorrelated trees reduces variance and usually generalises better than a single tree. It was selected for its strong accuracy on tabular data with mixed attributes and because it provides a measure of attribute importance. Key hyperparameters are n_estimators, max_depth and min_samples_leaf. It is less interpretable than a single tree.")
H3("5.2.3 Algorithm 3: Naive Bayes")
P("Naive Bayes applies Bayes' theorem, P(c | x) proportional to P(c) * product of P(x_i | c), assuming that the attributes are conditionally independent given the class. The Gaussian variant models each numeric feature with a normal distribution per class. It is fast, works with small datasets and is a useful baseline. The independence assumption is not true for correlated attributes such as the two parental education levels or the grades, which limits its accuracy. The main hyperparameter is var_smoothing, which adds a small value to the variances for stability.")
H3("5.2.4 Algorithm 4: K-Nearest Neighbours")
P("KNN classifies a student by the majority class among the k most similar training students, using Euclidean distance d(x, y) = sqrt(sum (x_i - y_i)^2) on the scaled features. It makes no assumption about the data distribution and is simple to understand. Its performance depends on the value of k, on the weighting of neighbours (uniform or distance-based) and on feature scaling; with many one-hot encoded features distances become less informative, which can limit accuracy.")
H2("5.3 Implementation Details")
vs = DS["versions"] if R else None
P(f"The implementation was done in Python " + (vs["python"] if vs else "«version»") + " using pandas " + (vs["pandas"] if vs else "«version»") + ", NumPy " + (vs["numpy"] if vs else "«version»") + ", scikit-learn " + (vs["sklearn"] if vs else "«version»") + ", Matplotlib and Seaborn. Development environment: «Jupyter Notebook / VS Code / Google Colab». Hardware: «processor, RAM».")
P("The main steps in the code (analysis.py) are: (1) read the CSV file and derive the performance class with pandas.cut; (2) create the figures for exploratory analysis; (3) build a ColumnTransformer that standardises numeric columns and one-hot encodes categorical columns; (4) wrap the preprocessing and each classifier in a Pipeline; (5) tune each pipeline with GridSearchCV (five-fold stratified, scoring = macro F1) on the training set; (6) evaluate the best pipeline on the test set; (7) compute permutation importance for the Random Forest. A short excerpt is shown below; the full code is in Appendix A.")
for line in ["pre = ColumnTransformer([('num', StandardScaler(), num),",
             "                        ('cat', OneHotEncoder(handle_unknown='ignore'), cat)])",
             "gs = GridSearchCV(Pipeline([('pre', pre), ('clf', clf)]), grid,",
             "                  cv=StratifiedKFold(5, shuffle=True, random_state=42), scoring='f1_macro')",
             "gs.fit(X_train, y_train)"]:
    p = doc.add_paragraph(); r = p.add_run(line); r.font.name = "Courier New"; r.font.size = Pt(9.5)
    p.paragraph_format.line_spacing = 1.0; p.paragraph_format.space_after = Pt(0); p.alignment = WD_ALIGN_PARAGRAPH.LEFT
P("")
H2("5.4 Hyperparameter Settings")
GR = {"Decision Tree": [("criterion", "gini, entropy"), ("max_depth", "3, 5, 7, None"), ("min_samples_leaf", "1, 5, 10")],
      "Random Forest": [("n_estimators", "100, 300"), ("max_depth", "None, 5, 10"), ("min_samples_leaf", "1, 3")],
      "Naive Bayes": [("var_smoothing", "1e-9, 1e-7, 1e-5, 1e-3, 1e-1")],
      "KNN": [("n_neighbors", "3, 5, 7, 9, 11, 15"), ("weights", "uniform, distance")]}
def chosen(name, par):
    if not R: return "«run analysis.py»"
    v = A["models"][name]["best_params"].get(par)
    if isinstance(v, float) and v == int(v) and par != "var_smoothing": v = int(v)
    return str(v)
rows = []
for m, lst in GR.items():
    for par, rng in lst: rows.append([m, par, rng, "Grid search (5-fold CV)", chosen(m, par)])
table("Table 5.1: Hyperparameter search ranges and values selected in Scenario A", ["Model", "Hyperparameter", "Search Range", "Selection Method", "Selected Value"], rows, widths=[1.2, 1.3, 1.6, 1.3, 0.9], size=9.5)

# ---------------- Chapter 6
H1("CHAPTER 6 – RESULTS AND PERFORMANCE EVALUATION")
H2("6.1 Evaluation Metrics")
P("The following metrics were used on the test set. Accuracy is the fraction of correctly classified students. Precision is the fraction of students predicted in a class that truly belong to it, recall is the fraction of students of a class that were found, and the F1-score is their harmonic mean, F1 = 2PR / (P + R). Because the classes are imbalanced, precision, recall and F1 are macro-averaged, which gives each class equal weight. The confusion matrix shows which classes are confused with each other. Five-fold cross-validated accuracy on the training set is also reported to show stability.")
H2("6.2 Experimental Results")
def result_table(E, cap):
    rows = []
    for n, m in E["models"].items():
        rows.append([n, pct(m["accuracy"]), f3(m["precision"]), f3(m["recall"]), f3(m["f1"]), pct(m["cv_accuracy"])])
    table(cap, ["Model", "Accuracy", "Precision (macro)", "Recall (macro)", "F1 (macro)", "CV accuracy"], rows, widths=[1.5, 0.9, 1.0, 1.0, 0.9, 0.9], size=10)
if R:
    result_table(A, "Table 6.1: Test results - Scenario A (without G1 and G2)")
    result_table(B, "Table 6.2: Test results - Scenario B (with G1 and G2)")
else:
    for cap in ("Table 6.1: Test results - Scenario A (without G1 and G2)", "Table 6.2: Test results - Scenario B (with G1 and G2)"):
        table(cap, ["Model", "Accuracy", "Precision (macro)", "Recall (macro)", "F1 (macro)", "CV accuracy"],
              [[n, "«val»", "«val»", "«val»", "«val»", "«val»"] for n in ["Decision Tree", "Random Forest", "Naive Bayes", "KNN"]], widths=[1.5, 0.9, 1.0, 1.0, 0.9, 0.9], size=10)
H2("6.3 Visual Results")
figure("fig6_1_confusion_matrices.png", "Fig. 6.1: Confusion matrices of the four classifiers (Scenario A)", 5.8)
P("Fig. 6.1 shows, for each classifier, how many test students of each actual class were assigned to each predicted class. Values on the diagonal are correct predictions; values off the diagonal show which classes are confused.")
figure("fig6_2_model_comparison.png", "Fig. 6.2: Test-set metric comparison of the classifiers (Scenario A)", 5.6)
figure("fig6_3_feature_importance.png", "Fig. 6.3: Top 10 influencing factors from Random Forest permutation importance (Scenario A)", 5.2)
H2("6.4 Model Comparison and Discussion")
if R:
    ra = sorted(A["models"].items(), key=lambda kv: -kv[1]["f1"]); rb = sorted(B["models"].items(), key=lambda kv: -kv[1]["f1"])
    P(f"Scenario A (without G1 and G2): {ra[0][0]} obtained the highest macro F1 of {f3(ra[0][1]['f1'])} (accuracy {pct(ra[0][1]['accuracy'])}), followed by {ra[1][0]} ({f3(ra[1][1]['f1'])}), {ra[2][0]} ({f3(ra[2][1]['f1'])}) and {ra[3][0]} ({f3(ra[3][1]['f1'])}). "
      f"Scenario B (with G1 and G2): {rb[0][0]} was best with macro F1 {f3(rb[0][1]['f1'])} (accuracy {pct(rb[0][1]['accuracy'])}), followed by {rb[1][0]} ({f3(rb[1][1]['f1'])}), {rb[2][0]} ({f3(rb[2][1]['f1'])}) and {rb[3][0]} ({f3(rb[3][1]['f1'])}).")
    gain = B["models"][rb[0][0]]["f1"] - A["models"][ra[0][0]]["f1"]
    P(f"Adding G1 and G2 changes the best macro F1 by {gain:+.3f}. This shows how strongly the earlier grades determine the final class, and that predictions made without them are necessarily less reliable. Models should be compared on more than one metric: the confusion matrices in Fig. 6.1 show whether the weaker class(es) are predicted poorly even when overall accuracy looks acceptable.")
    spread = ra[0][1]["f1"] - ra[2][1]["f1"]
    n_te = A["n_test"]; base = max(DS["class_counts"].values()) / DS["rows"]
    if spread < 0.02:
        P(f"In Scenario A the top three models ({ra[0][0]}, {ra[1][0]}, {ra[2][0]}) differ in macro F1 by only {spread:.3f}. Because the test set contains just {n_te} students, such small differences are within normal random variation, so this study does not claim that any one of these models is truly better in Scenario A; the order could change with a different split.")
    else:
        P(f"In Scenario A, {ra[0][0]} is ahead of the next models by a visible margin in macro F1, but with only {n_te} test students this should still be treated as indicative rather than conclusive.")
    P(f"Scenario A is a hard problem. Always predicting the largest class (Average) would give an accuracy of about {pct(base)}, and the Scenario A models achieve accuracies of {pct(min(m['accuracy'] for m in A['models'].values()))} to {pct(max(m['accuracy'] for m in A['models'].values()))}, which is close to that baseline. Macro F1 is therefore a more informative measure here. This agrees with the original study by Cortez and Silva, who also found that prediction without earlier grades is much weaker.")
    rfH = A["models"]["Random Forest"]["report"]["High"]["recall"]
    rfL = A["models"]["Random Forest"]["report"]["Low"]["recall"]
    P(f"The confusion matrices in Fig. 6.1 show that the Average class, which is the largest, is predicted most often, and that the High class is the hardest to detect (for example, the Random Forest recalls only {pct(rfH)} of High students, against {pct(rfL)} of Low students). The minority classes are therefore under-predicted, which is typical for imbalanced data.")
    bestB = rb[0][0]
    P(f"In Scenario B all models improve strongly, because G1 and G2 are very strongly correlated with G3. The best result comes from {bestB}, and a shallow Decision Tree performs as well as or better than the Random Forest here, which suggests that once G2 is known a few simple splits are enough. Naive Bayes and KNN are lower; a likely reason is that Naive Bayes assumes independent attributes while the grades are strongly correlated, and KNN distances are diluted by the many one-hot encoded attributes. These are plausible explanations and were not tested separately.")
else:
    P("«After running analysis.py and rebuilding, this section is filled automatically with the ranking of the models in both scenarios. Then add your own interpretation of why the best model performed better and which classes were confused.»")
H2("6.5 Sample Predictions / Demonstration")
P("Table 6.3 lists the most influential factors found by permutation importance, and Table 6.4 shows sample test students with their actual and predicted class using the Random Forest model of Scenario A.")
if R:
    table("Table 6.3: Top influencing factors (Random Forest, permutation importance)", ["Rank", "Attribute", "Mean decrease in accuracy", "Std"],
          [[i + 1, a, f"{b:.4f}", f"{c:.4f}"] for i, (a, b, c) in enumerate(R["importance"])], widths=[0.7, 2.0, 2.2, 1.0])
    table("Table 6.4: Sample predictions", ["Test row"] + R["sample_cols"] + ["Actual", "Predicted"], R["samples"], size=10)
else:
    table("Table 6.3: Top influencing factors (Random Forest, permutation importance)", ["Rank", "Attribute", "Mean decrease in accuracy", "Std"], [["1", "«run analysis.py»", "", ""]], widths=[0.7, 2.0, 2.2, 1.0])
    table("Table 6.4: Sample predictions", ["Test row", "Inputs", "Actual", "Predicted"], [["«run analysis.py»", "", "", ""]])
if R:
    top = [x[0] for x in R["importance"][:5]]
    P(f"According to Table 6.3, the factors whose shuffling reduces the Random Forest accuracy most are {', '.join(top)}. Past failures and absences matter most, which is consistent with the boxplot in Fig. 3.4 and with common sense: students who have failed before or miss many classes tend to score lower. Study time and school support also appear. However, the standard deviations in Table 6.3 are of similar size to the means, and the test set is small, so the ranking of the lower factors is uncertain and the importance values show association, not cause. Importance in Scenario A should not be compared with Scenario B, where G1 and G2 would dominate.")
else:
    P("«Explain in 3-4 sentences which factors matter most according to Table 6.3.»", align="left")

# ---------------- Chapter 7
H1("CHAPTER 7 – CONCLUSION AND FUTURE ENHANCEMENTS")
H2("7.1 Conclusion")
if R:
    bA, bB = best_of(A), best_of(B)
    P(f"In this case study, students of the UCI Student Performance dataset were classified into Low, Average and High performance levels using Decision Tree, Random Forest, Naive Bayes and KNN classifiers. Without the period grades, the best model was {bA} with a macro F1 of {f3(A['models'][bA]['f1'])}; with G1 and G2 included, the best model was {bB} with a macro F1 of {f3(B['models'][bB]['f1'])}. Permutation importance identified {', '.join(x[0] for x in R['importance'][:3])} among the most influential attributes. The objectives of understanding the data, preprocessing, implementing and comparing four classifiers, and identifying influencing factors were achieved. These results apply to this dataset and test split and should not be generalised without further validation.")
else:
    P("«After running analysis.py and rebuilding, the conclusion summarises the best model in each scenario and the most influential factors. Write the final statement that the objectives were achieved only if your results support it.»")
H2("7.2 Limitations")
bullets(["The dataset is small and comes from two schools in one region, so the results may not generalise to other schools or countries.",
         "The classes are imbalanced, and the small number of Low or High students makes the per-class results less stable.",
         "A single stratified train/test split was used for the final evaluation; results can vary with a different split.",
         "The class boundaries (0-9, 10-14, 15-20) are a design choice; other cut-offs would change the results.",
         "Without earlier grades the predictions are much less accurate, and many influential factors (motivation, teaching quality) are not recorded in the data.",
         "The model shows association, not causation, and it should not be used to make decisions about individual students."])
H2("7.3 Future Enhancements")
bullets(["Combine the Mathematics and Portuguese datasets and collect data from more schools for external validation.",
         "Try additional algorithms such as Gradient Boosting, Support Vector Machines or neural networks, and use repeated cross-validation for more reliable comparison.",
         "Handle class imbalance with class weights or resampling methods such as SMOTE applied only to the training data.",
         "Add explainability using SHAP or LIME to explain individual predictions.",
         "Build a simple web interface in which a teacher can enter student details and view the predicted class."])

# ---------------- References
H1("REFERENCES")
REFS = ["P. Cortez and A. Silva, “Using data mining to predict secondary school student performance,” in Proc. 5th Future Business Technology Conf. (FUBUTEC), Porto, Portugal, 2008, pp. 5–12.",
        "P. Cortez, “Student Performance,” UCI Machine Learning Repository. https://archive.ics.uci.edu/dataset/320/student+performance. Accessed: «15 December 2026».",
        "C. Romero and S. Ventura, “Educational data mining: A review of the state of the art,” IEEE Trans. Syst., Man, Cybern. C, Appl. Rev., vol. 40, no. 6, pp. 601–618, Nov. 2010.",
        "S. B. Kotsiantis, C. J. Pierrakeas, and P. E. Pintelas, “Predicting students’ performance in distance learning using machine learning techniques,” Appl. Artif. Intell., vol. 18, no. 5, pp. 411–426, 2004.",
        "L. Breiman, “Random forests,” Mach. Learn., vol. 45, no. 1, pp. 5–32, 2001.",
        "J. R. Quinlan, “Induction of decision trees,” Mach. Learn., vol. 1, no. 1, pp. 81–106, 1986.",
        "T. Cover and P. Hart, “Nearest neighbor pattern classification,” IEEE Trans. Inf. Theory, vol. 13, no. 1, pp. 21–27, Jan. 1967.",
        "F. Pedregosa et al., “Scikit-learn: Machine learning in Python,” J. Mach. Learn. Res., vol. 12, pp. 2825–2830, 2011.",
        "W. McKinney, “Data structures for statistical computing in Python,” in Proc. 9th Python in Science Conf., 2010, pp. 56–61.",
        "J. D. Hunter, “Matplotlib: A 2D graphics environment,” Comput. Sci. Eng., vol. 9, no. 3, pp. 90–95, 2007."]
for i, r in enumerate(REFS, 1):
    p = P(f"[{i}] {r}", align="left"); p.paragraph_format.left_indent = Inches(0.4); p.paragraph_format.first_line_indent = Inches(-0.4)
P("«Check each reference against the original source before submission.»", italic=True, align="left", size=10)

# ---------------- Appendices
H1("APPENDIX A – SOURCE CODE AND REPRODUCIBILITY")
P("The complete code is in the file analysis.py submitted with this report. Repository link: «GitHub link of your group». To reproduce the results:")
for line in ["1. Install the dependencies: pip install pandas numpy scikit-learn matplotlib seaborn python-docx",
             "2. Download the dataset zip from the UCI link in Section 3.1 and extract student-mat.csv (or student-por.csv) into a folder named data.",
             "3. Run: python analysis.py data/student-mat.csv output",
             "4. Results are written to output/results.json and the figures to output/figures.",
             "5. Run: python build_report.py output ML_Case_Study_Report.docx to rebuild this report with the results."]:
    P(line, align="left", space_after=2)
P("The random seed is fixed (random_state = 42), so the same split and results are obtained on the same library versions. No passwords or private data are used.")
H1("APPENDIX B – ADDITIONAL RESULTS")
if R:
    for name, m in A["models"].items():
        rows = [[k, f3(v["precision"]), f3(v["recall"]), f3(v["f1-score"]), int(v["support"])] for k, v in m["report"].items() if k in ("Low", "Average", "High")]
        table(f"Per-class report - {name} (Scenario A)", ["Class", "Precision", "Recall", "F1", "Support"], rows, widths=[1.4, 1.1, 1.1, 1.1, 1.1])
    table("Best hyperparameters found - Scenario B", ["Model", "Selected hyperparameters"], [[n, ", ".join(f"{k}={v}" for k, v in m["best_params"].items())] for n, m in B["models"].items()], widths=[1.5, 4.5])
else:
    P("«Per-class precision/recall/F1 tables and Scenario B hyperparameters are inserted here after running analysis.py and rebuilding.»")

# update fields when opened in Word
st = doc.settings.element
uf = OxmlElement("w:updateFields"); uf.set(qn("w:val"), "true"); st.append(uf)
doc.save(OUTFILE)
print("Saved", OUTFILE, "| results used:", bool(R))
