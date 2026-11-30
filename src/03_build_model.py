"""Build the TAM / SAM / SOM spreadsheet model with live formulas.

Reads  data/processed/county_scored.csv
Writes outputs/market_model.xlsx
"""
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import ColorScaleRule

ROOT = Path(__file__).resolve().parents[1]
OUTD = ROOT / "outputs"
OUTD.mkdir(exist_ok=True)
df = pd.read_csv(ROOT / "data/processed/county_scored.csv", dtype={"fips": str}).set_index("fips")
viable = df[df["viable_market"]].sort_values("opportunity_score", ascending=False)
top5 = viable.head(5)
top50 = viable.head(50)

FONT = "Arial"
BLUE, BLACK, GREEN = "0000FF", "000000", "008000"
F_IN = Font(name=FONT, color=BLUE, size=10)
F_CALC = Font(name=FONT, color=BLACK, size=10)
F_LINK = Font(name=FONT, color=GREEN, size=10)
F_B = Font(name=FONT, bold=True, size=10)
F_H = Font(name=FONT, bold=True, color="FFFFFF", size=10)
F_T = Font(name=FONT, bold=True, size=14)
F_NOTE = Font(name=FONT, italic=True, color="595959", size=9)
FILL_H = PatternFill("solid", fgColor="1F3864")
FILL_KEY = PatternFill("solid", fgColor="FFFF00")
FILL_SUB = PatternFill("solid", fgColor="D9E1F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
TOP = Border(top=Side(style="thin", color="000000"))

USD = '$#,##0;($#,##0);"-"'
USDM = '$#,##0.0,,"M";($#,##0.0,,"M");"-"'
NUM = '#,##0;(#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'

wb = Workbook()


def hdr(ws, row, labels, col=1):
    for i, t in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=t)
        c.font, c.fill, c.border = F_H, FILL_H, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def put(ws, ref, value, font=F_CALC, fmt=None, fill=None, bold=False):
    c = ws[ref]
    c.value = value
    c.font = Font(name=FONT, color=font.color, bold=bold or font.bold, italic=font.italic, size=font.size)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    return c


# =================================================================== README
ws = wb.active
ws.title = "README"
ws.column_dimensions["A"].width = 3
ws.column_dimensions["B"].width = 110
lines = [
    ("Mental Health Expansion: County Market Sizing Model", F_T),
    ("", None),
    ("Purpose: size the telehealth + outpatient opportunity (TAM / SAM / SOM) for the five highest-scoring county markets.", F_CALC),
    ("", None),
    ("HOW TO USE", F_B),
    ("1. Assumptions!C4 is the scenario switch: 1 = Bear, 2 = Base, 3 = Bull. Every downstream number updates.", F_CALC),
    ("2. Edit Bear / Base / Bull values on Assumptions (blue text, yellow = key lever). Do not overwrite the 'Live' column; it is a formula.", F_CALC),
    ("3. Scoring weights (Scoring!C5:C10) are inputs too; the top-50 list re-scores and re-ranks live.", F_CALC),
    ("4. Sensitivity tab: two-way tables on total Year-3 SOM revenue. Row/column headers are editable inputs.", F_CALC),
    ("", None),
    ("COLOR CODE", F_B),
    ("Blue text = hard-coded input or source data   |   Black = formula   |   Green = link to another sheet   |   Yellow fill = key assumption", F_CALC),
    ("", None),
    ("METHOD", F_B),
    ("TAM ($) = adults 18+ with diagnosed depression x share with an active annual care need x annual revenue per treated patient.", F_CALC),
    ("SAM ($) = working-age (18-64) adults with depression x insured rate x active-need share x treatment-seeking rate x telehealth/outpatient-reachable share x revenue.", F_CALC),
    ("SOM ($) = SAM patients x Year-3 achievable share x (1 + shortage-area uplift x shortage intensity) x revenue.  Shortage intensity = HPSA population share x HPSA score / 25.", F_CALC),
    ("", None),
    ("SOURCES (pulled Nov 2026, scripts in src/)", F_B),
    ("CDC PLACES, County Data 2025 release (BRFSS 2023), measure DEPRESSION, crude and age-adjusted prevalence. data.cdc.gov dataset swc5-untb.", F_CALC),
    ("   Kentucky and Pennsylvania are absent from the 2025 release; backfilled from the 2024 release (BRFSS 2022), dataset fu4u-a9bh.", F_CALC),
    ("HRSA Mental Health HPSA detail file (BCD_HPSA_FCT_DET_MH.csv), data.hrsa.gov; status Designated or Proposed for Withdrawal; geographic, high-needs and population HPSAs.", F_CALC),
    ("U.S. Census Bureau ACS 2019-2023 5-year, tables B01003, B01001, B19013, B27010 (table-based summary file, www2.census.gov).", F_CALC),
    ("", None),
    ("CAVEATS", F_B),
    ("PLACES 'depression' = adults ever told they have a depressive disorder (lifetime diagnosis), not current need; the active-need share converts it.", F_CALC),
    ("HPSAs flag shortage; they do not count all providers. HPSA designated population is allocated to counties by population when an HPSA spans several.", F_CALC),
    ("Revenue, share and treatment assumptions are planning estimates (see notes on Assumptions), to be validated with payer-mix and competitor diligence.", F_CALC),
]
for i, (t, f) in enumerate(lines, start=2):
    c = ws.cell(row=i, column=2, value=t)
    if f:
        c.font = f
    c.alignment = Alignment(wrap_text=True)

# =================================================================== Assumptions
A = wb.create_sheet("Assumptions")
for col, w in zip("ABCDEFG", [3, 46, 12, 12, 12, 12, 70]):
    A.column_dimensions[col].width = w
put(A, "B2", "Assumptions & Scenarios", F_T)
put(A, "B4", "Active scenario (1 = Bear, 2 = Base, 3 = Bull)", F_B)
put(A, "C4", 2, F_IN, "0", FILL_KEY)
put(A, "D4", '=INDEX({"Bear","Base","Bull"},C4)', F_CALC, bold=True)
dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", showErrorMessage=True)
A.add_data_validation(dv)
dv.add("C4")

hdr(A, 6, ["Assumption", "Bear", "Base", "Bull", "Live", "Basis / source"], col=2)
ASSUMP = [
    # key, label, bear, base, bull, fmt, key_lever, note
    ("need", "Share of diagnosed adults with an active annual care need", 0.30, 0.40, 0.50, PCT, True,
     "PLACES measures lifetime diagnosis (~22% of adults). NSDUH 2023 past-year major depressive episode ~8-9% of adults, i.e. ~40% of the diagnosed pool."),
    ("rev", "Annual revenue per treated patient ($)", 1200, 1600, 2000, USD, True,
     "~12 therapy/med-management visits per episode at ~$110-$165 blended commercial/Medicaid reimbursement (CPT 90837/99214 ranges). Planning estimate."),
    ("seek", "Treatment-seeking rate among those with active need", 0.45, 0.55, 0.65, PCT, True,
     "NSDUH 2023: ~55-60% of adults with past-year MDE received any treatment."),
    ("reach", "Share reachable by telehealth / outpatient model", 0.75, 0.85, 0.90, PCT, False,
     "Broadband/smartphone access and acceptability of virtual care; excludes need for inpatient / acute care."),
    ("share", "Achievable market share of SAM by Year 3", 0.02, 0.04, 0.06, PCT, True,
     "New entrant benchmark; regional telehealth/outpatient groups typically hold low-single-digit share of a county's treated population."),
    ("uplift", "Share uplift in shortage areas (x shortage intensity)", 0.00, 0.25, 0.50, PCT, False,
     "Less incumbent capacity in HPSAs -> easier patient acquisition. Applied as share x (1 + uplift x shortage intensity)."),
    ("panel", "Active patients per clinician FTE per year", 140, 120, 100, NUM, False,
     "Used only to translate SOM into hiring needs. Bear uses heavier panels (fewer hires), Bull lighter."),
]
AREF = {}
for i, (k, lab, b, m, u, fmt, key, note) in enumerate(ASSUMP, start=7):
    put(A, f"B{i}", lab)
    for col, v in zip("CDE", (b, m, u)):
        put(A, f"{col}{i}", v, F_IN, fmt, FILL_KEY if key else None)
    put(A, f"F{i}", f"=INDEX(C{i}:E{i},$C$4)", F_CALC, fmt, bold=True)
    put(A, f"G{i}", note, F_NOTE)
    A[f"G{i}"].alignment = Alignment(wrap_text=True, vertical="top")
    A.row_dimensions[i].height = 30
    AREF[k] = f"Assumptions!$F${i}"
    AREF[k + "_rows"] = i
put(A, "B16", "Note: Bear/Base/Bull columns are inputs; 'Live' = INDEX of the active scenario. Model uses only the Live column.", F_NOTE)

# =================================================================== County Inputs
C = wb.create_sheet("County Inputs")
put(C, "B2", "Top-5 County Inputs (source data)", F_T)
put(C, "B3", "All values are source data pulled by src/01-02 scripts (blue). Ranks are among 487 viable markets (>= 25k adults with depression).", F_NOTE)
cols = ["Rank", "County", "State", "FIPS", "Adults 18+", "Adults 18-64", "Depression prevalence (crude)",
        "Depression prevalence (age-adj.)", "Insured rate 19-64", "HPSA pop. share", "HPSA max score",
        "Shortage intensity", "Median HH income ($)", "Opportunity score", "PLACES data year"]
hdr(C, 5, cols, col=2)
C.row_dimensions[5].height = 42
for i, (fips, r) in enumerate(top5.iterrows(), start=6):
    vals = [int(r.viable_rank), r.county, r.state, fips, r.pop_18plus, r.pop_18_64, r.depression_crude,
            r.depression_ageadj, 1 - r.uninsured_rate_19_64, r.hpsa_pop_share, r.hpsa_max_score,
            None, r.median_hh_income, r.opportunity_score, str(int(r.brfss_year))]
    fmts = ["0", None, None, "@", NUM, NUM, PCT, PCT, PCT, PCT, "0", "0.00", USD, "0.0", "@"]
    for j, (v, f) in enumerate(zip(vals, fmts)):
        ref = f"{L(2 + j)}{i}"
        if j == 11:
            put(C, ref, f"=K{i}*L{i}/25", F_CALC, f)
        else:
            put(C, ref, v, F_IN, f)
    C[f"B{i}"].alignment = Alignment(horizontal="center")
put(C, "B12", "Sources: CDC PLACES 2025 release (BRFSS 2023; KY = 2024 release, BRFSS 2022), HRSA MH HPSA file, ACS 2019-2023 5-yr B01001/B19013/B27010. "
     "Shortage intensity = HPSA population share x HPSA score / 25 (max MH HPSA score).", F_NOTE)
for j, w in enumerate([3, 6, 16, 7, 8, 12, 12, 13, 13, 11, 11, 10, 11, 13, 12, 10], start=1):
    C.column_dimensions[L(j)].width = w
C["P10"].comment = Comment("Kenton County, KY uses the PLACES 2024 release (BRFSS 2022) because KY is absent from the 2025 release.", "model")

# =================================================================== Market Sizing
M = wb.create_sheet("Market Sizing")
put(M, "B2", "TAM / SAM / SOM by County (Year 3, annual)", F_T)
put(M, "B3", '="Active scenario: "&Assumptions!D4', F_LINK, bold=True)
labels = ["County", "Adults w/ depression (18+)", "Active-need patients (TAM)", "TAM ($)",
          "Working-age adults w/ depression (18-64)", "SAM patients", "SAM ($)",
          "Effective share", "SOM patients", "SOM ($)", "Clinician FTEs needed", "SOM % of TAM"]
hdr(M, 5, labels, col=2)
M.row_dimensions[5].height = 45
need, rev, seek, reach, share, upl, panel = (AREF[k] for k in ["need", "rev", "seek", "reach", "share", "uplift", "panel"])
first, last = 6, 10
for n, i in enumerate(range(first, last + 1)):
    s = 6 + n  # County Inputs row
    ci = "'County Inputs'!"
    put(M, f"B{i}", f'={ci}C{s}&", "&{ci}D{s}', F_LINK)
    put(M, f"C{i}", f"={ci}F{s}*{ci}H{s}", F_LINK, NUM)
    put(M, f"D{i}", f"=C{i}*{need}", F_CALC, NUM)
    put(M, f"E{i}", f"=D{i}*{rev}", F_CALC, USDM)
    put(M, f"F{i}", f"={ci}G{s}*{ci}H{s}", F_LINK, NUM)
    put(M, f"G{i}", f"=F{i}*{ci}J{s}*{need}*{seek}*{reach}", F_CALC, NUM)
    put(M, f"H{i}", f"=G{i}*{rev}", F_CALC, USDM)
    put(M, f"I{i}", f"={share}*(1+{upl}*{ci}M{s})", F_CALC, PCT)
    put(M, f"J{i}", f"=G{i}*I{i}", F_CALC, NUM)
    put(M, f"K{i}", f"=J{i}*{rev}", F_CALC, USDM)
    put(M, f"L{i}", f"=J{i}/{panel}", F_CALC, "0.0")
    put(M, f"M{i}", f"=IF(E{i}=0,0,K{i}/E{i})", F_CALC, PCT)
t = last + 1
put(M, f"B{t}", "Total, top 5", F_B)
for col in "CDEFGHJKL":
    fmt = M[f"{col}{last}"].number_format
    put(M, f"{col}{t}", f"=SUM({col}{first}:{col}{last})", F_CALC, fmt, bold=True)
put(M, f"I{t}", f"=IF(G{t}=0,0,J{t}/G{t})", F_CALC, PCT, bold=True)
put(M, f"M{t}", f"=IF(E{t}=0,0,K{t}/E{t})", F_CALC, PCT, bold=True)
for col in "BCDEFGHIJKLM":
    M[f"{col}{t}"].border = TOP
    M[f"{col}{t}"].fill = FILL_SUB
put(M, "B13", "Helper: SOM revenue pool before common multipliers (used by Sensitivity tab)", F_NOTE)
put(M, "B14", "Sum of (18-64 adults w/ depression x insured rate x (1 + uplift x shortage intensity))", F_CALC)
put(M, "H14", "=SUMPRODUCT(F6:F10,'County Inputs'!J6:J10,1+" + upl + "*'County Inputs'!M6:M10)", F_CALC, NUM)
put(M, "B15", "Check: pool x need x seek x reach x share x revenue = total SOM ($)", F_CALC)
put(M, "H15", f"=H14*{need}*{seek}*{reach}*{share}*{rev}-K{t}", F_CALC, '0;-0;"OK"')
for j, w in enumerate([3, 22, 14, 14, 13, 16, 13, 13, 11, 12, 13, 12, 11], start=1):
    M.column_dimensions[L(j)].width = w

# Scenario comparison (computed directly from each scenario column, independent of switch)
put(M, "B18", "Scenario comparison: top-5 total (independent of scenario switch)", F_B)
hdr(M, 19, ["Scenario", "TAM ($)", "SAM ($)", "SOM ($)", "SOM patients", "Clinician FTEs"], col=2)
for n, (name, col) in enumerate([("Bear", "C"), ("Base", "D"), ("Bull", "E")]):
    r = 20 + n
    a = {k: f"Assumptions!${col}${AREF[k + '_rows']}" for k in ["need", "rev", "seek", "reach", "share", "uplift", "panel"]}
    put(M, f"B{r}", name)
    put(M, f"C{r}", f"=C{t}*{a['need']}*{a['rev']}", F_CALC, USDM)
    put(M, f"D{r}", f"=SUMPRODUCT(F6:F10,'County Inputs'!J6:J10)*{a['need']}*{a['seek']}*{a['reach']}*{a['rev']}", F_CALC, USDM)
    pool = f"SUMPRODUCT(F6:F10,'County Inputs'!J6:J10,1+{a['uplift']}*'County Inputs'!M6:M10)"
    put(M, f"F{r}", f"={pool}*{a['need']}*{a['seek']}*{a['reach']}*{a['share']}", F_CALC, NUM)
    put(M, f"E{r}", f"=F{r}*{a['rev']}", F_CALC, USDM)
    put(M, f"G{r}", f"=F{r}/{a['panel']}", F_CALC, "0")

# =================================================================== Sensitivity
S = wb.create_sheet("Sensitivity")
put(S, "B2", "Sensitivity: Top-5 Total Year-3 SOM Revenue ($M)", F_T)
put(S, "B3", "Each cell recomputes total SOM with the row/column values replacing the Live assumption; all other inputs stay at the active scenario. Headers are editable (blue).", F_NOTE)
pool = "'Market Sizing'!$H$14"


def grid(top, title, row_label, col_label, row_vals, col_vals, row_fmt, col_fmt, formula, base_row, base_col):
    put(S, f"B{top}", title, F_B)
    put(S, f"B{top + 1}", f"Rows: {row_label}  |  Columns: {col_label}", F_NOTE)
    hr = top + 2
    put(S, f"B{hr}", "", F_B)
    S[f"B{hr}"].fill = FILL_SUB
    for j, v in enumerate(col_vals):
        c = put(S, f"{L(3 + j)}{hr}", v, F_IN, col_fmt, FILL_SUB, bold=True)
        c.alignment = Alignment(horizontal="center")
    for i, rv in enumerate(row_vals):
        r = hr + 1 + i
        put(S, f"B{r}", rv, F_IN, row_fmt, FILL_SUB, bold=True)
        for j in range(len(col_vals)):
            cl = L(3 + j)
            c = put(S, f"{cl}{r}", formula(f"$B{r}", f"{cl}${hr}"), F_CALC, '$#,##0.0,,"M"')
            c.border = BOX
            if i == base_row and j == base_col:
                c.font = Font(name=FONT, bold=True, size=10)
    rng = f"C{hr + 1}:{L(2 + len(col_vals))}{hr + len(row_vals)}"
    S.conditional_formatting.add(rng, ColorScaleRule(start_type="min", start_color="F8696B",
                                                     mid_type="percentile", mid_value=50, mid_color="FFEB84",
                                                     end_type="max", end_color="63BE7B"))
    return hr + len(row_vals) + 2


nxt = grid(5, "Table 1: Year-3 market share x Revenue per patient",
           "achievable share of SAM", "annual revenue per treated patient ($)",
           [0.02, 0.03, 0.04, 0.05, 0.06], [1000, 1200, 1400, 1600, 1800, 2000, 2200], PCT, USD,
           lambda r, c: f"={pool}*{need}*{seek}*{reach}*{r}*{c}", 2, 3)
nxt = grid(nxt, "Table 2: Active-need share x Treatment-seeking rate",
           "share of diagnosed adults with active annual need", "treatment-seeking rate",
           [0.25, 0.30, 0.35, 0.40, 0.45, 0.50, 0.55], [0.40, 0.45, 0.50, 0.55, 0.60, 0.65, 0.70], PCT, PCT,
           lambda r, c: f"={pool}*{r}*{c}*{reach}*{share}*{rev}", 3, 3)
# Table 3: share x shortage uplift (pool must be rebuilt because uplift is inside it)
pool_u = lambda u: (f"SUMPRODUCT('Market Sizing'!$F$6:$F$10,'County Inputs'!$J$6:$J$10,"
                    f"1+{u}*'County Inputs'!$M$6:$M$10)")
nxt = grid(nxt, "Table 3: Year-3 market share x Shortage-area uplift",
           "achievable share of SAM", "shortage-area share uplift",
           [0.02, 0.03, 0.04, 0.05, 0.06], [0.0, 0.25, 0.50, 0.75, 1.0], PCT, PCT,
           lambda r, c: f"={pool_u(c)}*{need}*{seek}*{reach}*{r}*{rev}", 2, 1)
put(S, f"B{nxt}", "Bold cell = Base-case combination (when the scenario switch is on Base).", F_NOTE)
S.column_dimensions["A"].width = 3
S.column_dimensions["B"].width = 14
for j in range(3, 11):
    S.column_dimensions[L(j)].width = 11

# =================================================================== Scoring
SC = wb.create_sheet("Scoring")
put(SC, "B2", "Weighted Opportunity Score: Top 50 Viable Markets (live re-scoring)", F_T)
hdr(SC, 4, ["Factor", "Weight", "Source column / direction"], col=2)
FACT = [("Need scale", 0.25, "Adults with depression (PLACES x ACS); higher = better"),
        ("Supply gap", 0.25, "HPSA pop. share x HPSA score / 25; higher = better"),
        ("Prevalence", 0.10, "Age-adjusted depression prevalence; higher = better"),
        ("Insured", 0.15, "1 - uninsured rate 19-64 (ACS B27010); higher = better"),
        ("Income", 0.10, "Median household income (ACS B19013); higher = better"),
        ("Working age", 0.15, "Share of population 18-64 (ACS B01001); higher = better")]
for i, (n, w, d) in enumerate(FACT, start=5):
    put(SC, f"B{i}", n)
    put(SC, f"C{i}", w, F_IN, PCT, FILL_KEY)
    put(SC, f"D{i}", d, F_NOTE)
put(SC, "B11", "Total", F_B)
put(SC, "C11", "=SUM(C5:C10)", F_CALC, PCT, bold=True)
put(SC, "D11", '=IF(ABS(C11-1)<0.0001,"OK","Weights must sum to 100%")', F_CALC)
put(SC, "B12", "Factor scores are national percentile ranks (0-1) across 3,143 counties. Score = 100 x weighted sum / total weight. Screen: >= 25,000 adults with depression.", F_NOTE)
hdr(SC, 14, ["Base rank", "County", "State", "Adults w/ depression", "Need scale", "Supply gap", "Prevalence",
             "Insured", "Income", "Working age", "Score (live)", "Rank (live)", "Unmet-need adults"], col=2)
SC.row_dimensions[14].height = 30
fc = ["f_need_scale", "f_supply_gap", "f_prevalence", "f_insured", "f_income", "f_working_age"]
r0, r1 = 15, 15 + len(top50) - 1
for i, (fips, r) in enumerate(top50.iterrows(), start=r0):
    put(SC, f"B{i}", int(r.viable_rank), F_IN, "0")
    put(SC, f"C{i}", r.county, F_IN)
    put(SC, f"D{i}", r.state, F_IN)
    put(SC, f"E{i}", r.depressed_adults, F_IN, NUM)
    for j, f in enumerate(fc):
        put(SC, f"{L(6 + j)}{i}", round(float(r[f]), 4), F_IN, "0.00")
    put(SC, f"L{i}", f"=100*(F{i}*$C$5+G{i}*$C$6+H{i}*$C$7+I{i}*$C$8+J{i}*$C$9+K{i}*$C$10)/$C$11", F_CALC, "0.0")
    put(SC, f"M{i}", f"=RANK(L{i},$L${r0}:$L${r1})", F_CALC, "0")
    put(SC, f"N{i}", r.unmet_need_adults, F_IN, NUM)
SC.conditional_formatting.add(f"L{r0}:L{r1}", ColorScaleRule(start_type="min", start_color="FFFFFF", end_type="max", end_color="63BE7B"))
for j, w in enumerate([3, 9, 16, 7, 13, 10, 10, 10, 9, 9, 10, 10, 9, 13], start=1):
    SC.column_dimensions[L(j)].width = w
SC.freeze_panes = "C15"

# =================================================================== Unmet Need
U = wb.create_sheet("Unmet Need")
put(U, "B2", "Largest Unmet Need: Adults with Depression in Mental-Health Shortage Areas", F_T)
put(U, "B3", "Unmet-need adults = adults with depression x HPSA population share x HPSA score / 25. Source data (values).", F_NOTE)
hdr(U, 5, ["Rank", "County", "State", "Population", "Adults w/ depression", "HPSA pop. share",
           "HPSA max score", "Unmet-need adults", "Per 1k adults", "Opportunity score"], col=2)
top_u = df.sort_values("unmet_need_adults", ascending=False).head(25)
for i, (fips, r) in enumerate(top_u.iterrows(), start=6):
    vals = [i - 5, r.county, r.state, r.pop_total, r.depressed_adults, r.hpsa_pop_share, r.hpsa_max_score,
            r.unmet_need_adults, r.unmet_need_per_1k_adults, r.opportunity_score]
    for j, (v, f) in enumerate(zip(vals, ["0", None, None, NUM, NUM, PCT, "0", NUM, "0", "0.0"])):
        put(U, f"{L(2 + j)}{i}", v, F_IN, f)
for j, w in enumerate([3, 6, 16, 7, 13, 13, 11, 10, 14, 10, 11], start=1):
    U.column_dimensions[L(j)].width = w

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
wb.move_sheet("Unmet Need", offset=-3)  # order: README, Assumptions, County Inputs, Unmet Need, ...
wb.save(OUTD / "market_model.xlsx")
print("saved", OUTD / "market_model.xlsx", [w.title for w in wb.worksheets])
