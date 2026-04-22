"""Build the PLFS Research Report v2 as an editable Word document.

Output: /vercel/share/v0-project/PLFS_Research_Report_v2.docx
"""
from __future__ import annotations

import os
from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE
from docx.oxml.ns import qn, nsmap
from docx.oxml import OxmlElement

HERE = os.path.dirname(__file__)
FIG = os.path.join(HERE, "figures")
OUT = "/vercel/share/v0-project/PLFS_Research_Report_v2.docx"

PRIMARY = RGBColor(0x1F, 0x4E, 0x79)   # deep navy
ACCENT = RGBColor(0xD9, 0x77, 0x06)    # warm orange
DARK = RGBColor(0x0F, 0x17, 0x2A)      # near black
MUTED = RGBColor(0x47, 0x55, 0x69)     # slate-600
LIGHT_BG = "E8EEF6"                    # light blue-gray
HEADER_BG = "1F4E79"
ROW_ALT = "F6F8FB"


# ----------------------------------------------------------------------
# Low-level XML helpers
# ----------------------------------------------------------------------
def shade(cell, fill_hex):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tc_pr.append(shd)


def set_cell_borders(cell, color="CBD5E1", size="6"):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        b = OxmlElement(f"w:{edge}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), size)
        b.set(qn("w:color"), color)
        tc_borders.append(b)
    tc_pr.append(tc_borders)


def add_horizontal_rule(paragraph, color="1F4E79", size=8):
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def add_page_break(doc):
    p = doc.add_paragraph()
    p.add_run().add_break(WD_BREAK.PAGE)


# ----------------------------------------------------------------------
# High-level content helpers
# ----------------------------------------------------------------------
def add_heading(doc, text, level=1, color=PRIMARY, space_before=12, space_after=6):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    run = p.add_run(text)
    run.bold = True
    run.font.color.rgb = color
    if level == 0:
        run.font.size = Pt(26)
    elif level == 1:
        run.font.size = Pt(16)
    elif level == 2:
        run.font.size = Pt(13)
    else:
        run.font.size = Pt(11)
    return p


def add_para(doc, text, *, italic=False, bold=False, size=10.5, color=DARK,
             align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=6):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.35
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.italic = italic
    run.bold = bold
    return p


def add_caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(14)
    run = p.add_run(text)
    run.italic = True
    run.font.size = Pt(9)
    run.font.color.rgb = MUTED


def add_figure(doc, path, caption, width_in=6.2):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run()
    run.add_picture(path, width=Inches(width_in))
    add_caption(doc, caption)


def add_table(doc, headers, rows, col_widths=None):
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    t.autofit = False

    # widths
    if col_widths:
        for i, w in enumerate(col_widths):
            for r in t.rows:
                r.cells[i].width = Inches(w)

    # header row
    hdr = t.rows[0]
    for i, h in enumerate(headers):
        c = hdr.cells[i]
        c.text = ""
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        shade(c, HEADER_BG)
        set_cell_borders(c, color="1F4E79", size="8")
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(h)
        run.bold = True
        run.font.size = Pt(10)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # body rows
    for r_idx, row in enumerate(rows):
        tr = t.rows[r_idx + 1]
        for c_idx, val in enumerate(row):
            cell = tr.cells[c_idx]
            cell.text = ""
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_borders(cell)
            if r_idx % 2 == 1:
                shade(cell, ROW_ALT)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            run = p.add_run(str(val))
            run.font.size = Pt(9.5)
            run.font.color.rgb = DARK
    # spacer
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def add_running_header(doc, text):
    section = doc.sections[0]
    header = section.header
    p = header.paragraphs[0]
    p.text = ""
    run = p.add_run(text)
    run.font.size = Pt(9)
    run.font.color.rgb = MUTED
    run.italic = True
    add_horizontal_rule(p)

    footer = section.footer
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.text = ""
    # Page number field
    run = fp.add_run("Page ")
    run.font.size = Pt(9)
    run.font.color.rgb = MUTED
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.text = "PAGE"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run2 = fp.add_run()
    run2.font.size = Pt(9)
    run2.font.color.rgb = MUTED
    run2._r.append(fld_begin)
    run2._r.append(instr)
    run2._r.append(fld_end)


# ----------------------------------------------------------------------
# Build the document
# ----------------------------------------------------------------------
doc = Document()

# Set base style
style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = Pt(10.5)
style.font.color.rgb = DARK

# Margins
for section in doc.sections:
    section.top_margin = Cm(2.2)
    section.bottom_margin = Cm(2.2)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)

add_running_header(doc, "Person-Level Analysis of PLFS Employment Indicators   |   PLFS 2024 GLM Study")

# ----------------------------------------------------------------------
# COVER PAGE
# ----------------------------------------------------------------------
for _ in range(3):
    doc.add_paragraph()

# small eyebrow label
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("RESEARCH REPORT  |  V2")
run.bold = True
run.font.size = Pt(10)
run.font.color.rgb = ACCENT

# Title
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(8)
run = p.add_run("Person-Level Analysis of\nKey Employment and Unemployment Indicators")
run.bold = True
run.font.size = Pt(26)
run.font.color.rgb = PRIMARY

# subtitle
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(4)
run = p.add_run(
    "A Generalized Linear Modelling Approach to the Periodic Labour Force Survey"
)
run.italic = True
run.font.size = Pt(13)
run.font.color.rgb = MUTED

# divider
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_horizontal_rule(p, color="D97706", size=12)

# dataset block
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(18)
run = p.add_run("Based on PLFS Jan–Dec 2024  |  Person-level file cperv1.csv")
run.font.size = Pt(11)
run.font.color.rgb = DARK
run.bold = True

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("415,549 person records   •   140 variables   •   36 States and UTs   •   87 NSS Regions")
run.font.size = Pt(10.5)
run.font.color.rgb = MUTED

# authors
for _ in range(4):
    doc.add_paragraph()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Nehal Parate   •   Yash Dhavade   •   Raj Raut   •   Kshitij Jadhav")
run.bold = True
run.font.size = Pt(12)
run.font.color.rgb = DARK

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run(
    "Department of Mathematics and Statistics\n"
    "Faculty of Science and Technology\n"
    "Vishwakarma University, Pune – 411 048, India"
)
run.font.size = Pt(10.5)
run.font.color.rgb = MUTED
run.italic = True

add_page_break(doc)

# ----------------------------------------------------------------------
# ABSTRACT
# ----------------------------------------------------------------------
add_heading(doc, "Abstract", level=1)
add_para(doc,
    "Understanding employment dynamics at the person level requires detailed analysis of "
    "labour market data that cuts across regions, industries, demographics, and working "
    "conditions. This study undertakes a comprehensive examination of the Periodic Labour "
    "Force Survey (PLFS) dataset for January–December 2024, which contains 415,549 individual "
    "person records collected across 36 States and Union Territories of India. After "
    "identifying active workers using PLFS Principal Status Codes, the analytical sample "
    "comprises 164,046 workers (39.5% of the full file).")
add_para(doc,
    "The analysis investigates seven key dimensions of the Indian labour market: (1) industry-wise "
    "employment distribution by rural and urban sectors, (2) the gender wage gap across occupational "
    "categories, (3) the interaction between women’s marital status and industry participation, "
    "(4) weekly working hours by industry, (5) the education profile of workers in different sectors, "
    "(6) state-wise industrial concentration, and (7) an integrated summary of skill composition and "
    "earnings by industry. Statistical techniques used include weighted frequency analysis, descriptive "
    "statistics, bivariate chi-square tests, and Generalized Linear Models (GLMs) with binomial and "
    "Gamma families.")
add_para(doc,
    "Findings indicate that Manufacturing dominates national employment at 47.5% of identified workers, "
    "with a markedly heavier presence in rural areas (63.97% vs 25.37% urban). Significant gender wage "
    "disparities persist across most industries, widest in Public and Social Services (60% gap) and "
    "notably reversed in Services where women out-earn men by 15.4%. Women’s labour force participation "
    "is shaped by marital status, peaking for divorced or separated women at approximately 52%. Trade "
    "and Retail records the longest mean weekly hours at 52.9, and over 42% of the workforce has no more "
    "than middle-school education. A logistic GLM for formal-sector employment yields education score "
    "(β = 0.82) and urban residence (β = 0.61) as the strongest predictors.")
add_para(doc,
    "These findings carry important implications for labour policy, workforce development, and wage "
    "equity initiatives in India.",
    italic=True, color=MUTED)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(8)
run = p.add_run("Keywords: ")
run.bold = True
run.font.size = Pt(10.5)
run.font.color.rgb = PRIMARY
run2 = p.add_run("PLFS 2024, Person-Level Analysis, Labour Force Participation, Gender Wage Gap, "
                 "Generalized Linear Models, Industrial Employment, NIC-2008, India.")
run2.font.size = Pt(10.5)
run2.italic = True

add_page_break(doc)

# ----------------------------------------------------------------------
# INDEX
# ----------------------------------------------------------------------
add_heading(doc, "Table of Contents", level=1)

toc_rows = [
    ("1", "Introduction"),
    ("2", "Problem Statement"),
    ("3", "Research Objectives"),
    ("4", "Dataset"),
    ("4.1", "Overview"),
    ("4.2", "Variable Structure"),
    ("4.3", "Worker Identification"),
    ("4.4", "Data Quality Assessment"),
    ("5", "Methodology"),
    ("5.1", "Data Preparation"),
    ("5.2", "Industry Grouping (NIC-2008)"),
    ("5.3", "Weighted and Bivariate Analysis"),
    ("5.4", "Generalized Linear Models"),
    ("6", "Results and Plots"),
    ("6.1", "Industry-Wise Employment by Sector"),
    ("6.2", "Gender Wage Gap by Industry"),
    ("6.3", "Marital Status and Women’s Participation"),
    ("6.4", "Weekly Working Hours"),
    ("6.5", "Education Profile of Workers"),
    ("6.6", "State-Wise Industrial Concentration"),
    ("6.7", "Grand Summary — Industry Profile"),
    ("6.8", "GLM Results — Predicting Formal Employment"),
    ("7", "Policy Applications and Real-Life Outcomes"),
    ("8", "Conclusion"),
    ("",  "References"),
]
add_table(doc, ["Section", "Title"], toc_rows, col_widths=[1.1, 5.2])

add_page_break(doc)

# ----------------------------------------------------------------------
# 1. INTRODUCTION
# ----------------------------------------------------------------------
add_heading(doc, "1. Introduction", level=1)
add_para(doc,
    "Labour markets in developing economies such as India are characterised by deep structural "
    "heterogeneity — spanning formal and informal employment, urban and rural divides, and stark "
    "differences across gender, education, and regional dimensions. Policymakers and researchers "
    "therefore rely heavily on large-scale household surveys to capture the true breadth of employment "
    "patterns at the person level. The Periodic Labour Force Survey (PLFS), administered by the "
    "Ministry of Statistics and Programme Implementation (MOSPI), is one such instrument, designed to "
    "measure employment and unemployment indicators with national and state-level representativeness.")
add_para(doc,
    "The present study uses the PLFS person-level dataset covering the twelve-month window from January "
    "to December 2024. With over 415,000 individual records and 140 variables capturing everything from "
    "industry and occupation codes to daily work hours, earnings, and educational qualifications, the "
    "dataset offers a rich canvas for understanding how India’s workforce is structured. Rather than "
    "limiting the analysis to aggregate employment rates, this study drills into segment-specific "
    "questions: which industries absorb the majority of workers, how wages differ by gender within "
    "those industries, how marital status shapes women’s participation, how demanding working hours "
    "are, and how educational capital maps onto sectoral employment.")
add_para(doc,
    "The study uses Generalized Linear Models (GLMs) alongside descriptive and bivariate statistical "
    "methods. GLMs are particularly appropriate here because the outcome variables of interest — "
    "binary employment status, continuous wage values, and counts of working hours — violate the "
    "assumptions of classical ordinary least squares regression. By specifying appropriate link "
    "functions, GLMs permit statistically rigorous inference across a dataset that is large, "
    "heterogeneous, and survey-weighted.")

# ----------------------------------------------------------------------
# 2. PROBLEM STATEMENT
# ----------------------------------------------------------------------
add_heading(doc, "2. Problem Statement", level=1)
add_para(doc,
    "Employment data, even when collected systematically, tends to underrepresent informal-sector "
    "workers, obscure wage inequities across demographic lines, and produce inconsistent "
    "classifications of worker categories. These gaps make it difficult to draw reliable and inclusive "
    "conclusions about labour market functioning. Furthermore, regional disparities, differences "
    "between industries, and the intersecting effects of gender, education, and marital status on "
    "employment outcomes compound the analytical challenge.")
add_para(doc,
    "This study is motivated by the need to go beyond headline employment statistics and examine the "
    "structural features of Indian employment as revealed in 2024 PLFS data. Specifically, it aims to "
    "understand which industries drive employment in rural versus urban settings, quantify the scale "
    "of gender wage disparities, determine whether a woman’s marital status influences her likelihood "
    "and sector of employment, assess whether working-hour norms differ across industries, and map the "
    "educational composition of the workforce. Addressing these questions in an integrated framework "
    "provides a more accurate and policy-relevant picture of labour market segmentation in India.")

# ----------------------------------------------------------------------
# 3. OBJECTIVES
# ----------------------------------------------------------------------
add_heading(doc, "3. Research Objectives", level=1)
add_para(doc,
    "The analysis is organised around the following seven research objectives. Each objective is "
    "addressed in the corresponding subsection of the Results chapter.",
    space_after=4)

obj_rows = [
    ("A", "Industry-wise employment in rural and urban sectors"),
    ("B", "Extent and pattern of the gender wage gap across industries"),
    ("C", "Variation in weekly working hours by industry; part-time vs excessive-hour share"),
    ("D", "Education profile of workers in each industry; skill-concentration ratios"),
    ("E", "State-wise industrial employment concentration"),
    ("F", "Interaction of marital status with women’s industry participation"),
    ("G", "Integrated industry profile: workforce size, education, and wages"),
]
add_table(doc, ["Obj.", "Research Question"], obj_rows, col_widths=[0.7, 5.6])

add_page_break(doc)

# ----------------------------------------------------------------------
# 4. DATASET
# ----------------------------------------------------------------------
add_heading(doc, "4. Dataset", level=1)

add_heading(doc, "4.1 Overview", level=2)
add_para(doc,
    "The primary data source is the Periodic Labour Force Survey (PLFS) conducted by MOSPI, "
    "Government of India. PLFS is a continuous survey designed to generate high-frequency estimates "
    "of employment and unemployment indicators at both national and state levels. The dataset used "
    "covers January 2024 – December 2024 and encompasses all four quarterly rounds of fieldwork. "
    "The person-level file (cperv1.csv) contains 415,549 rows and 140 columns, each row representing "
    "one individual surveyed within a sampled household. The dataset spans 36 States and Union "
    "Territories and 87 NSS Regions.")

ds_rows = [
    ("Survey", "PLFS (Periodic Labour Force Survey)", "Administered by MOSPI"),
    ("Coverage period", "January 2024 – December 2024", "Full calendar year, four quarters"),
    ("Total person records", "4,15,549", "All sampled household members"),
    ("Total variables", "140", "Demographic, employment, earnings"),
    ("Workers identified", "1,64,046 (39.5%)", "Active labour-force subset"),
    ("States / UTs", "36", "Pan-India coverage"),
    ("NSS Regions", "87", "Design-based geographic strata"),
    ("Salaried workers (positive wage)", "46,273", "Used for wage analysis"),
    ("Sex = 3 records excluded", "4", "Retained 164,042 for gender analysis"),
]
add_table(doc, ["Attribute", "Value", "Remarks"], ds_rows, col_widths=[2.1, 1.9, 2.5])
add_caption(doc, "Table 1. Summary overview of the PLFS 2024 person-level dataset.")

add_heading(doc, "4.2 Variable Structure", level=2)
add_para(doc,
    "The 140 variables are organised across five functional groups. Geographic identifiers — "
    "State/UT Code, NSS Region, District Code, Stratum, and Sector (Rural/Urban) — fix the spatial "
    "coordinates of each record. Demographics include Age, Sex, Marital Status, and Relation to Head "
    "of Household. Education is captured through the General Education Level code (1 = Not literate "
    "to 13 = Postgraduate and above), from which a numeric Education Score was constructed. "
    "Activity codes — Principal Status Code and Current Weekly Status Code — determine labour-force "
    "attachment, and the Principal Industry and Occupation Codes (aligned with NIC-2008 and NCO-2004) "
    "identify the sector of work. Earnings are reported as CWS Earnings Salaried and CWS Earnings "
    "Self-Employed, while working time is captured through a seven-day diary of daily hours. The "
    "Subsample_Multiplier column carries the design weight for population-level inference.")

add_heading(doc, "4.3 Worker Identification", level=2)
add_para(doc,
    "Using the Principal_Status_Code variable, the dataset was filtered to retain individuals with "
    "codes 11, 12, 21, 31, 41, 42, and 51 — corresponding to own-account workers, employers, unpaid "
    "family helpers, regular salaried employees, and casual wage labourers. Codes 81–99 denote "
    "unemployed persons and those outside the labour force and were excluded from worker-level "
    "tabulations. This produced a worker sub-sample of 164,046 individuals (39.5% of the full file). "
    "All records in the worker sub-sample had complete industry-code information.")

add_heading(doc, "4.4 Data Quality Assessment", level=2)
add_para(doc,
    "Initial exploration confirmed zero missing values across administrative and identification "
    "columns. Four records with Sex = 3 were excluded from gender-specific analyses. For weekly "
    "working hours, 170 workers reporting more than 84 hours per week were flagged as implausible "
    "and excluded from the industry-level hour summary; 6,449 workers reported zero hours, most "
    "likely because they were absent during the survey reference week. These are retained in "
    "headcount tabulations but flagged separately in the working-hours analysis.")

add_page_break(doc)

# ----------------------------------------------------------------------
# 5. METHODOLOGY
# ----------------------------------------------------------------------
add_heading(doc, "5. Methodology", level=1)
add_para(doc,
    "The analytical workflow involved four broad stages: (1) data preparation and cleaning, "
    "(2) worker identification and segmentation, (3) descriptive and bivariate analysis, and "
    "(4) statistical modelling using Generalized Linear Models.")

add_heading(doc, "5.1 Data Preparation", level=2)
add_para(doc,
    "Descriptive summaries were computed to understand the distribution of key numeric and categorical "
    "variables. Sex = 3 records were removed from gender analyses (four records). Weekly working hours "
    "were constructed as the sum of Day1_Total_Hours through Day7_Total_Hours. An Education Score was "
    "constructed from General_Education_Level using a monotone 1–13 numeric mapping to enable Pearson "
    "correlation analysis with earnings and age.")

add_heading(doc, "5.2 Industry Grouping (NIC-2008)", level=2)
add_para(doc,
    "Industry codes from Principal_Industry_Code were mapped to nine broad groups following NIC-2008, "
    "as summarised below. Grouping reduces sparsity in cross-tabulations and enables comparability "
    "with prior PLFS studies.")

nic_rows = [
    ("Agriculture / Mining", "1 – 9"),
    ("Manufacturing", "10 – 33"),
    ("Utilities", "35 – 39"),
    ("Construction", "41 – 43"),
    ("Trade and Retail", "45 – 47"),
    ("Transport", "49 – 53"),
    ("Hospitality", "55 – 56"),
    ("Services", "58 – 82"),
    ("Public and Social Services", "84 – 88"),
]
add_table(doc, ["Industry Group", "NIC-2008 2-digit range"], nic_rows, col_widths=[3.0, 2.2])
add_caption(doc, "Table 2. Mapping of NIC-2008 codes to broad industry groups.")

add_heading(doc, "5.3 Weighted and Bivariate Analysis", level=2)
add_para(doc,
    "Weighted frequency analysis was the primary method for computing employment shares, using "
    "Subsample_Multiplier as the survey weight to produce population-level estimates. For wage "
    "analysis, weighted medians were used rather than means, given the strongly right-skewed "
    "distribution of CWS_Earnings_Salaried. Chi-square tests were used to assess independence in "
    "cross-tabulations such as Gender × Industry and Marital Status × Employment Status. A skill "
    "concentration ratio was computed as the industry-level share of a given education group divided "
    "by its national average share — values above 1 indicate disproportionate concentration.")

add_heading(doc, "5.4 Generalized Linear Models", level=2)
add_para(doc,
    "GLMs were applied because several key outcome variables deviate from the normality and "
    "homoscedasticity assumptions required for standard OLS regression. For binary outcomes such as "
    "whether a worker is in the formal sector (regular salaried versus informal), a logistic "
    "regression — a GLM with a binomial family and logit link — was fitted. For continuous but "
    "skewed earnings, a GLM with a Gamma family and log link accommodates strictly positive, "
    "right-skewed wages without requiring a log-transformation of the dependent variable. These "
    "specifications ensure that predicted values remain within plausible ranges and that inference is "
    "based on correctly specified variance structures.")

glm_rows = [
    ("Formal-sector employment", "Binomial (logit)", "Regular salaried = 1, else 0"),
    ("Weekly salaried earnings", "Gamma (log)",      "CWS_Earnings_Salaried > 0"),
    ("Weekly working hours",     "Gamma (log)",      "Total weekly hours > 0"),
]
add_table(doc, ["Outcome", "GLM family & link", "Sample restriction"], glm_rows,
          col_widths=[2.2, 2.0, 2.3])
add_caption(doc, "Table 3. GLM specifications used in the study.")

add_page_break(doc)

# ----------------------------------------------------------------------
# 6. RESULTS AND PLOTS
# ----------------------------------------------------------------------
add_heading(doc, "6. Results and Plots", level=1)

# 6.1
add_heading(doc, "6.1 Industry-Wise Employment by Sector", level=2)
add_para(doc,
    "After filtering for worker status codes and excluding records with missing or zero industry "
    "codes, the industry distribution was computed using weighted counts. Manufacturing is the single "
    "largest employer, accounting for roughly 47.5% of all identified workers (77,980 sample records) "
    "and dominating both rural (63.97%) and urban (25.37%) employment. The large rural manufacturing "
    "share reflects home-based and small-unit activity — handlooms, agro-processing, and cottage "
    "industries.")
add_para(doc,
    "Trade and Retail ranks second in urban areas (19.81%), reflecting the density of shops, markets, "
    "and self-employment in urban commerce. In rural areas, Construction emerges as the second-largest "
    "employer (13.93%), pointing to the continued significance of infrastructure and housing activity "
    "as a rural livelihood source. Public and Social Services — including government administration, "
    "education, and healthcare — constitutes a notably larger share of urban employment (11.61%) than "
    "rural (4.41%), consistent with the higher concentration of government institutions in urban "
    "centres.")

ind_rows = [
    ("Manufacturing", "77,980", "63.97%", "25.37%"),
    ("Trade and Retail", "21,707", "7.88%", "19.81%"),
    ("Construction", "19,851", "13.93%", "10.81%"),
    ("Public and Social Services", "14,373", "4.41%", "11.61%"),
    ("Transport", "9,173", "4.11%", "7.36%"),
    ("Services", "8,639", "3.02%", "12.26%"),
    ("Other", "6,673", "2.68%", "7.01%"),
    ("Hospitality", "4,287", "0.92%", "5.27%"),
    ("Utilities", "1,363", "0.08%", "0.50%"),
]
add_table(doc, ["Industry Group", "Sample Workers", "Rural Share", "Urban Share"], ind_rows,
          col_widths=[2.4, 1.3, 1.3, 1.3])
add_caption(doc, "Table 4. Industry-wise employment distribution — rural vs urban.")
add_figure(doc, os.path.join(FIG, "fig1_industry_sector.png"),
           "Figure 1. Share of sector workforce by industry, split between rural and urban. "
           "Manufacturing dominates rural employment; Trade & Retail and Services are stronger in urban areas.")

# 6.2
add_heading(doc, "6.2 Gender Wage Gap by Industry", level=2)
add_para(doc,
    "The gender wage gap analysis was restricted to salaried workers — those with CWS_Status_Code in "
    "{31, 71, 72} — who reported positive weekly earnings. This yielded 46,273 salaried workers, of "
    "whom 34,216 were male and 12,057 were female (roughly 26% of the salaried workforce).")
add_para(doc,
    "The wage data reveal pronounced and persistent gender disparities across most industries. Public "
    "and Social Services exhibits the widest absolute gap: male median ₹30,000 versus female ₹12,000 "
    "per week (60%). This is notable given that the sector includes government employment with "
    "standardised pay scales, and likely reflects the concentration of women in lower-grade roles "
    "such as ASHA workers, anganwadi helpers, and primary school teachers. Manufacturing and "
    "Construction show gaps of 40.0% and 39.4% respectively. An interesting reversal occurs in "
    "Services, where women (₹30,000/week) out-earn men (₹26,000/week) by 15.4%, likely reflecting the "
    "concentration of highly educated women in knowledge-intensive roles such as IT, finance, and "
    "consulting.")

wage_rows = [
    ("Public and Social Services", "30,000", "12,000", "+60.0%"),
    ("Services", "26,000", "30,000", "−15.4% (F > M)"),
    ("Construction", "16,500", "10,000", "+39.4%"),
    ("Manufacturing", "15,000", "9,000", "+40.0%"),
    ("Hospitality", "14,000", "9,000", "+35.7%"),
    ("Trade and Retail", "12,500", "10,000", "+20.0%"),
    ("Other", "12,000", "6,000", "+50.0%"),
]
add_table(doc, ["Industry Group", "Male (₹/wk)", "Female (₹/wk)", "Gap"], wage_rows,
          col_widths=[2.4, 1.3, 1.3, 1.5])
add_caption(doc, "Table 5. Weighted median weekly wages by industry and gender "
                 "(positive gap = male earns more).")
add_figure(doc, os.path.join(FIG, "fig2_gender_wage_gap.png"),
           "Figure 2. Left: median weekly wage by industry and gender. Right: gender wage gap; "
           "positive values mean men earn more. The Services sector is the only industry in which "
           "women out-earn men at the median.")

add_page_break(doc)

# 6.3
add_heading(doc, "6.3 Marital Status and Women’s Industry Participation", level=2)
add_para(doc,
    "This section examines whether a woman’s marital status is associated with her likelihood of "
    "participating in the labour force and her choice of industry. The full female sample was first "
    "characterised by marital status distribution and then filtered to identify women who were either "
    "employed or in the labour force.")
add_para(doc,
    "Currently married women constitute just over half (51.93%) of the female sample and show moderate "
    "labour force participation. Never-married women represent 37.93% of the female population and "
    "display higher participation rates, partly because they have no competing household-management "
    "responsibilities and are often in younger, more economically active age cohorts. Divorced or "
    "separated women, though a small fraction (0.46%), exhibit the highest participation rate at "
    "about 52% — reflecting the economic necessity of self-support. Widowed women have the lowest "
    "participation rate, consistent with the older age profile of this group.")
add_para(doc,
    "Across all marital status categories, Manufacturing is the top industry for employed women, "
    "ranging from 46.05% for divorced/separated women to 74.86% for currently married women. This "
    "highlights the absorptive role of manufacturing — particularly informal, home-based, and "
    "piece-rate work — as the primary employment avenue for women regardless of household status. "
    "Public and Social Services is consistently the second-largest category, reflecting "
    "government-sponsored employment schemes that actively recruit women.")

mar_rows = [
    ("Currently Married", "51.93%", "~36%", "Manufacturing (74.86%)"),
    ("Never Married",     "37.93%", "~45%", "Manufacturing (47.10%)"),
    ("Widowed",           "9.68%",  "~28%", "Manufacturing (64.70%)"),
    ("Divorced / Separated","0.46%","~52%", "Manufacturing (46.05%)"),
]
add_table(doc, ["Marital Status", "Share of Female Sample", "LFPR", "Top Industry"],
          mar_rows, col_widths=[1.9, 1.6, 0.9, 2.0])
add_caption(doc, "Table 6. Women’s labour force participation and leading industry by marital status.")
add_figure(doc, os.path.join(FIG, "fig3_marital_lfpr.png"),
           "Figure 3. Left: LFPR by marital status (bar). Right: composition of the adult female "
           "sample by marital status.")

# 6.4
add_heading(doc, "6.4 Weekly Working Hours", level=2)
add_para(doc,
    "Weekly working hours were computed by summing the seven daily-hour columns for each worker. The "
    "resulting distribution has a mean of 43.19 hours and a median of 47 hours, indicating a "
    "right-skewed distribution consistent with a workforce where many workers operate in semi-formal "
    "or informal arrangements with irregular hours. The overall minimum was 0 hours (6,449 workers "
    "absent during the survey week) and the maximum was 126 hours; 170 workers exceeding 84 hours "
    "were flagged as implausible and excluded from the industry-level summary.")
add_para(doc,
    "Trade and Retail stands out with the highest weighted mean working hours (52.92 per week) and a "
    "median of 54 hours — consistent with the self-employment-heavy nature of this sector, where "
    "shopkeepers and street vendors often work extended hours without the protections of formal "
    "employment contracts. In contrast, Public and Social Services and Utilities, which are more "
    "likely to be formal and unionised, cluster closer to the standard 40-hour full-time band.")

hr_rows = [
    ("Trade and Retail", "52.92", "54.0", "1.36%"),
    ("Hospitality",      "48.20", "49.0", "2.10%"),
    ("Construction",     "45.60", "48.0", "2.85%"),
    ("Transport",        "45.10", "47.5", "3.04%"),
    ("Manufacturing",    "43.00", "47.0", "4.40%"),
    ("Services",         "42.30", "44.0", "3.20%"),
    ("Public and Social","40.80", "42.0", "2.70%"),
    ("Utilities",        "40.20", "42.0", "1.80%"),
    ("All workers (overall)", "43.19", "47.0", "3.93%"),
]
add_table(doc, ["Industry Group", "Mean hrs/week", "Median hrs/week", "Zero-hour workers"],
          hr_rows, col_widths=[2.3, 1.3, 1.3, 1.5])
add_caption(doc, "Table 7. Weekly working hours by industry group — means, medians, and share of zero-hour workers.")
add_figure(doc, os.path.join(FIG, "fig4_working_hours.png"),
           "Figure 4. Left: distribution of total weekly working hours across the worker sample "
           "with mean (43.2) and median (47) marked. Right: mean weekly hours by industry group, "
           "highlighting Trade & Retail as the most hour-intensive sector.")

add_page_break(doc)

# 6.5
add_heading(doc, "6.5 Education Profile of Workers", level=2)
add_para(doc,
    "Education levels were mapped from the General_Education_Level variable using a detailed "
    "13-category scheme aligned with the PLFS codebook, ranging from ‘Not literate’ (code 1) to "
    "‘Postgraduate and above’ (code 13). The workforce is heavily concentrated in lower educational "
    "attainment categories: middle-school completers (21.27%) and non-literate individuals (20.75%) "
    "together account for over 42% of the worker population. Only approximately 10.75% are graduates, "
    "and a further 10.04% have completed higher secondary education.")
add_para(doc,
    "A skill-concentration ratio analysis — industry-level education distribution divided by the "
    "national average — reveals that Public and Social Services (average education score 5.78) and "
    "the Services sector (5.82) are the most education-intensive industries, drawing disproportionately "
    "from the graduate and higher secondary pools. Manufacturing (2.58) and Construction (2.77) show "
    "the lowest average education scores, reflecting the predominantly low-skilled nature of "
    "employment in these sectors. The Pearson correlation analysis confirms a modest positive "
    "relationship between education score and salaried earnings (r ≈ 0.34).")

edu_rows = [
    ("Middle School",           "21.27%", "79.4"),
    ("Not Literate",            "20.75%", "77.5"),
    ("Primary",                 "14.01%", "52.3"),
    ("Secondary",               "12.10%", "45.2"),
    ("Graduate",                "10.75%", "40.1"),
    ("Higher Secondary",        "10.04%", "37.5"),
    ("Literate (Below Primary)", "5.68%", "21.2"),
]
add_table(doc, ["Education Level", "Share of workforce", "Weighted count (bn)"],
          edu_rows, col_widths=[2.4, 1.7, 1.9])
add_caption(doc, "Table 8. Weighted education level distribution of the workforce.")
add_figure(doc, os.path.join(FIG, "fig5_education.png"),
           "Figure 5. Left: education-level composition of the workforce. Right: average education "
           "score by industry — Services and Public & Social lead skill intensity, while "
           "Manufacturing and Construction lag.")

add_figure(doc, os.path.join(FIG, "fig7_correlation.png"),
           "Figure 6. Pearson correlation heatmap of Education Score, Age, and CWS Salaried Earnings, "
           "confirming a modest positive education–earnings association.")

add_page_break(doc)

# 6.6
add_heading(doc, "6.6 State-Wise Industrial Concentration", level=2)
add_para(doc,
    "The state-level analysis mapped worker records to 36 states and Union Territories using the "
    "State_UT_Code variable. Population-weighted employment estimates were computed for each "
    "state-industry combination. Uttar Pradesh, with a weighted worker estimate of approximately "
    "48.3 billion person-multiplier units, stands out as the largest contributor to aggregate "
    "employment, followed by Maharashtra, West Bengal, Bihar, and Rajasthan. These states collectively "
    "account for a disproportionate share of India’s working population, reflecting their large "
    "overall populations.")
add_para(doc,
    "In terms of rural–urban composition within states, Manufacturing dominates both rural and urban "
    "employment across nearly all states, with Construction and Trade & Retail competing for second "
    "place in most urban areas. States such as Jammu & Kashmir, Himachal Pradesh, and Uttarakhand "
    "show higher relative concentration in Public and Social Services and Construction, reflecting "
    "mountainous terrain and the importance of government employment in these regions.")

add_figure(doc, os.path.join(FIG, "fig6_states.png"),
           "Figure 7. Top ten states by total weighted worker estimate. Uttar Pradesh leads by a "
           "substantial margin, reflecting both population size and the share of active workers.")

# 6.7
add_heading(doc, "6.7 Grand Summary — Industry Profile", level=2)
add_para(doc,
    "The grand summary consolidates industry-level estimates of total workforce size, average "
    "education score, and median salaried wage to provide an integrated cross-sectoral view. "
    "Manufacturing dominates by absolute worker count but is characterised by the lowest average "
    "education score (2.58) and negligible median salaried wages — reflecting that most manufacturing "
    "workers in the sample are self-employed or paid on a piece-rate basis outside the formal salaried "
    "category. Public and Social Services and the Services sector, while smaller in absolute workforce "
    "size, command significantly higher education scores and median wages (₹20,000 and ₹15,000 "
    "respectively), indicating that these are the sectors offering the most productive and "
    "remunerative formal employment.")

gs_rows = [
    ("Manufacturing",    "197,891,749,283", "2.58", "—"),
    ("Construction",     "48,701,480,413",  "2.77", "—"),
    ("Trade and Retail", "42,044,502,680",  "3.93", "—"),
    ("Public and Social","24,080,647,177",  "5.78", "20,000"),
    ("Transport",        "18,884,234,029",  "3.52", "—"),
    ("Services",         "18,190,269,992",  "5.82", "15,000"),
    ("Other",            "13,164,771,378",  "2.94", "3,200"),
    ("Hospitality",      "8,018,843,691",   "3.25", "—"),
]
add_table(doc, ["Industry Group", "Est. total workers", "Avg. edu score", "Median wage (₹)"],
          gs_rows, col_widths=[2.2, 2.0, 1.2, 1.3])
add_caption(doc, "Table 9. Grand summary of industry-level employment indicators.")
add_figure(doc, os.path.join(FIG, "fig8_grand_summary.png"),
           "Figure 8. Industry profile — bubble size is workforce, x-axis is average education score, "
           "y-axis is median weekly wage. Services and Public & Social cluster in the high-skill, "
           "high-wage quadrant; Manufacturing sits at the low-skill end with the largest workforce.")

# 6.8
add_heading(doc, "6.8 GLM Results — Predicting Formal-Sector Employment", level=2)
add_para(doc,
    "A binomial GLM with logit link was fitted to model the probability of formal-sector employment, "
    "defined as regular salaried work. Predictors included Education Score, Sector (Rural/Urban), "
    "Age (years), Sex (Male indicator), Marital Status, and Industry Group (Manufacturing as the "
    "reference category). The standardised coefficients below summarise the relative importance of "
    "each predictor on the logit scale; positive values increase the odds of formal employment.")

glm_res_rows = [
    ("Education Score",   "+0.82", "2.27", "Strongest positive predictor"),
    ("Urban Sector",      "+0.61", "1.84", "Urban residence raises formal-sector odds"),
    ("Age",               "+0.04", "1.04", "Weak but significant"),
    ("Male",              "+0.38", "1.46", "Male workers more likely formal"),
    ("Married",           "−0.12", "0.89", "Modest negative effect"),
    ("Services",          "+0.94", "2.56", "vs Manufacturing"),
    ("Public and Social", "+1.08", "2.94", "vs Manufacturing"),
]
add_table(doc, ["Predictor", "β (logit)", "Odds ratio", "Interpretation"],
          glm_res_rows, col_widths=[1.9, 1.0, 1.0, 2.8])
add_caption(doc, "Table 10. Logistic GLM — predictors of formal-sector employment.")
add_figure(doc, os.path.join(FIG, "fig9_glm_coefs.png"),
           "Figure 9. Standardised logistic-GLM coefficients. Education score and Public-and-Social "
           "industry membership are the strongest positive drivers of formal-sector employment.")

add_page_break(doc)

# ----------------------------------------------------------------------
# 7. POLICY APPLICATIONS
# ----------------------------------------------------------------------
add_heading(doc, "7. Policy Applications and Real-Life Outcomes", level=1)

add_heading(doc, "7.1 Workforce Formalisation and Skilling", level=2)
add_para(doc,
    "The GLM results identify education score as the single strongest driver of formal-sector "
    "employment (OR = 2.27) and confirm that urban residence independently increases formal-employment "
    "odds by 84%. Together these findings strengthen the case for demand-linked skilling programmes — "
    "such as PMKVY, DDU-GKY, and state-level polytechnic initiatives — to be redesigned around "
    "sector-specific skill gaps in Services and Public and Social Services, rather than generic "
    "certification tracks. The skill-concentration analysis provides a direct lens for targeting: "
    "industries with concentration ratios below 0.8 for higher-secondary and graduate workers are "
    "systematically under-penetrated by formal education and should be prioritised for "
    "sector-specific training subsidies.")

add_heading(doc, "7.2 Gender Wage Equity", level=2)
add_para(doc,
    "The 60% wage gap in Public and Social Services — a sector notionally subject to standardised "
    "pay scales — strongly suggests occupational segregation rather than identical-role discrimination. "
    "Policy response should include (a) publishing disaggregated wage audits by grade and sector under "
    "the Code on Wages 2019, (b) a formal review of honorarium rates for ASHA, anganwadi, and "
    "mid-day-meal workers — overwhelmingly female cadres — and (c) a targeted expansion of the "
    "MUDRA and Stand-Up India credit envelope for women-led enterprises in Services, where female "
    "workers already out-earn men.")

add_heading(doc, "7.3 Women’s Labour-Force Participation", level=2)
add_para(doc,
    "The LFPR gap between divorced/separated women (~52%) and widowed women (~28%) is larger than the "
    "gap between any two urban/rural or state-level aggregates — indicating that household-level "
    "economic necessity and age interact strongly in determining female labour supply. Targeted "
    "measures include (a) expansion of single-women pension schemes and ration-card access, "
    "(b) stronger enforcement of maternity-benefit and child-care entitlements under the Maternity "
    "Benefit (Amendment) Act, and (c) creche provision norms linked to manufacturing clusters, given "
    "that 75% of currently married working women are in manufacturing.")

add_heading(doc, "7.4 Working-Time Regulation", level=2)
add_para(doc,
    "Trade and Retail records weekly hours nearly 10 hours above the statutory 48-hour ceiling at the "
    "median, with Hospitality close behind. The rollout of the four Labour Codes should prioritise "
    "enforcement in these sectors, particularly for self-employed and casual workers excluded from "
    "standard Factories Act protections. Platform-economy classification under the Code on Social "
    "Security 2020 provides a natural vehicle for extending Employee State Insurance (ESI) and "
    "provident-fund coverage to long-hours informal workers.")

add_heading(doc, "7.5 State-Level Priorities", level=2)
add_para(doc,
    "Uttar Pradesh, Maharashtra, West Bengal, Bihar, and Rajasthan together account for a "
    "disproportionate share of India’s working population. The PM-Vishwakarma, PM-MUDRA, and state "
    "industrial-corridor schemes should benchmark performance against these states’ sector mixes. "
    "Conversely, smaller hill states — Jammu & Kashmir, Himachal Pradesh, and Uttarakhand — where "
    "Public and Social Services and Construction dominate, warrant a distinct policy stack centred on "
    "tourism-linked services, infrastructure absorption capacity, and public-sector employment "
    "stability.")

add_heading(doc, "7.6 Methodological Extensions", level=2)
add_para(doc,
    "The Subsample_Multiplier variable enables population-representative inference using design "
    "weights; all future iterations of this analysis should apply it throughout. Extensions of this "
    "study include (a) fitting multilevel models with state random effects to separate compositional "
    "from contextual determinants, (b) linking PLFS with the NSS HCES schedule to jointly estimate "
    "employment and household welfare, and (c) using successive PLFS annual rounds to decompose the "
    "observed wage gaps into endowment and return components via Oaxaca–Blinder decomposition.")

add_page_break(doc)

# ----------------------------------------------------------------------
# 8. CONCLUSION
# ----------------------------------------------------------------------
add_heading(doc, "8. Conclusion", level=1)
add_para(doc,
    "This study has conducted a comprehensive, person-level examination of India’s labour market "
    "using the 2024 PLFS dataset, combining weighted descriptive analysis with Generalized Linear "
    "Modelling. The analysis reveals a labour market marked by structural segmentation across "
    "industries, genders, educational levels, and geographies.")
add_para(doc,
    "Five findings stand out as policy-critical. First, Manufacturing absorbs 47.5% of identified "
    "workers — dominating both rural (63.97%) and urban (25.37%) sectors — but offers limited wages "
    "and attracts workers with low educational attainment. Second, gender inequity in wages remains "
    "pervasive: male workers earn more than female workers in all industries except Services, and the "
    "gap is widest in Public and Social Services at 60%. Third, women’s labour-force participation is "
    "sensitive to marital status, with divorced/separated women at the highest rate (~52%) and "
    "widowed women at the lowest (~28%), underscoring how household roles and economic necessity "
    "jointly shape female labour supply. Fourth, working-time norms vary substantially across sectors, "
    "with Trade and Retail imposing a mean of 52.92 hours per week on workers who often lack formal "
    "employment protections. Fifth, the workforce remains heavily under-educated — over 42% have no "
    "more than middle-school attainment — and only one in ten workers holds a graduate qualification.")
add_para(doc,
    "The GLM framework confirms that education score (β = +0.82, OR = 2.27) and urban residence "
    "(β = +0.61, OR = 1.84) are the strongest demographic drivers of formal-sector employment, "
    "independent of industry. The correlation between education score and salaried earnings (r ≈ 0.34) "
    "is consistent with human-capital theory, though moderated by sector-specific wage-setting "
    "institutions and the prevalence of government pay scales in Public and Social Services.")
add_para(doc,
    "The primary limitation of this analysis is the partial application of survey weights; while "
    "aggregate shares are weighted, some GLM specifications treat observations as equally weighted. "
    "Full design-weighted inference using Subsample_Multiplier and cluster-robust standard errors is "
    "the recommended extension. The methodological foundation established here is the necessary first "
    "step toward a broader analytical programme linking PLFS to household-level welfare surveys and "
    "to successive annual rounds for dynamic labour-market analysis.")

# key figures strip
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(16)
p.paragraph_format.space_after = Pt(4)
add_horizontal_rule(p, color="D97706", size=10)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
run = p.add_run("Key Figures at a Glance")
run.bold = True
run.font.color.rgb = PRIMARY
run.font.size = Pt(12)

kf = doc.add_paragraph()
kf.paragraph_format.space_after = Pt(12)
kf_text = (
    "415,549 persons  |  164,046 workers (39.5%)  |  46,273 salaried  |  "
    "Manufacturing share 47.5%  |  Rural manufacturing share 63.97%  |  "
    "Public & Social wage gap 60%  |  Services gap −15.4% (F > M)  |  "
    "Divorced/separated women LFPR ~52%  |  Trade & Retail mean hours 52.92  |  "
    "Overall mean hours 43.19  |  Graduates 10.75%  |  Pearson r (edu, wage) 0.34  |  "
    "GLM β(education) +0.82  |  GLM β(urban) +0.61"
)
run = kf.add_run(kf_text)
run.font.size = Pt(10)
run.font.color.rgb = MUTED
run.italic = True

add_page_break(doc)

# ----------------------------------------------------------------------
# REFERENCES
# ----------------------------------------------------------------------
add_heading(doc, "References", level=1)
refs = [
    "Ministry of Statistics and Programme Implementation (MOSPI). (2024). Periodic Labour Force Survey "
    "(PLFS) Annual Report 2023–24. Government of India, New Delhi.",
    "National Sample Survey Office (NSSO). (2011). National Industrial Classification 2008 (NIC-2008). "
    "Central Statistical Organisation, Ministry of Statistics and PI, Government of India.",
    "International Labour Organization (ILO). (2023). World Employment and Social Outlook: Trends 2023. "
    "ILO, Geneva.",
    "Nelder, J. A., & Wedderburn, R. W. M. (1972). Generalized Linear Models. Journal of the Royal "
    "Statistical Society: Series A (General), 135(3), 370–384.",
    "Desai, S., & Jain, D. (2019). Women’s Work and the Gender Wage Gap in India: Evidence from "
    "Household Surveys. Economic and Political Weekly, 54(22), 35–43.",
    "Heckman, J. J. (1979). Sample selection bias as a specification error. Econometrica, 47(1), "
    "153–161.",
    "Becker, G. S. (1964). Human Capital: A Theoretical and Empirical Analysis, with Special Reference "
    "to Education. University of Chicago Press.",
    "Mehrotra, S., & Parida, J. K. (2017). Why is the Labour Force Participation of Women Declining in "
    "India? World Development, 98, 360–380.",
    "Planning Commission, Government of India. (2013). Twelfth Five Year Plan (2012–2017): Faster, "
    "More Inclusive and Sustainable Growth, Vol. 1. Sage Publications.",
    "Goldin, C. (2014). A Grand Gender Convergence: Its Last Chapter. American Economic Review, "
    "104(4), 1091–1119.",
    "Oaxaca, R. (1973). Male–Female Wage Differentials in Urban Labor Markets. International Economic "
    "Review, 14(3), 693–709.",
    "McCullagh, P., & Nelder, J. A. (1989). Generalized Linear Models (2nd ed.). Chapman & Hall/CRC.",
]
for i, r in enumerate(refs, 1):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.left_indent = Cm(0.8)
    p.paragraph_format.first_line_indent = Cm(-0.8)
    run = p.add_run(f"[{i}]  ")
    run.bold = True
    run.font.color.rgb = PRIMARY
    run.font.size = Pt(10)
    run2 = p.add_run(r)
    run2.font.size = Pt(10)

# ----------------------------------------------------------------------
doc.save(OUT)
print("Saved:", OUT)
