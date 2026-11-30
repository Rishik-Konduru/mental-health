"""One-page recommendation memo (DOCX + Markdown) from outputs/facts.json."""
from pathlib import Path
import json
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Inches

ROOT = Path(__file__).resolve().parents[1]
F = json.loads((ROOT / "outputs/facts.json").read_text())
m = {x["name"].split(",")[0]: x for x in F["markets"]}
T, Sc = F["total"], F["scenarios"]
M = lambda v, d=1: f"${v / 1e6:,.{d}f}M"
P = lambda v: f"{100 * v:.0f}%"

HEAD = [("To", "Strategy leadership"), ("From", "Growth strategy"),
        ("Date", "30 November 2026"), ("Re", "Where to expand mental-health services (telehealth + outpatient)")]
BLUF = (f"Launch telehealth-first in Washington from a Spokane outpatient hub, then expand to Salt Lake City. "
        f"The top five county markets hold a {M(T['tam'], 0)} TAM and {M(T['sam'], 0)} SAM. A new entrant can "
        f"realistically reach about {M(T['som'])} of annual revenue by Year 3 ({M(Sc['Bear']['som'])}-"
        f"{M(Sc['Bull']['som'])} range). We ask for approval of a 90-day validation before committing hub capex.")
SECTIONS = [
    ("1. The gap is national, and it is spread out",
     [f"{F['adults_dep_m']:.1f}M U.S. adults ({P(F['dep_rate'])}) have been diagnosed with depression (CDC PLACES), and "
      f"~{F['hpsa_pop_m']:.0f}M people ({P(F['hpsa_pop_share'])}) live inside a HRSA mental-health shortage area. "
      f"{F['n_hpsa_counties']:,} of {F['n_counties']:,} counties contain at least one.",
      f"Weighting depressed adults by shortage coverage and severity gives {F['unmet_m']:.1f}M adults of unmet need. "
      f"By volume it peaks in large metros (Los Angeles, Cook, Clark, Salt Lake, Wayne). Per person it peaks in rural "
      f"Louisiana, Kentucky and West Virginia. The top 10 counties hold only {P(F['top10_unmet_share'])} of the total, "
      f"which favors a telehealth model over clinics alone."]),
    ("2. Five markets rank highest on a weighted opportunity score",
     [f"Score = need scale 25%, supply gap 25%, prevalence 10%, insured rate 15%, income 10%, working-age share 15%. "
      f"Each factor is a national percentile, and the screen requires at least 25k adults with depression "
      f"({F['n_viable']} viable markets). Leaders: " +
      "; ".join(f"{x['name']} ({x['score']:.1f})" for x in F["markets"]) + ". All five are fully inside a shortage area.",
      f"Spokane, Kenton and Kitsap stay in the top 6 under all five weight sets tested. Salt Lake falls to "
      f"#{m['Salt Lake']['ranks']['payer_led']} if payer mix is weighted up (12% uninsured), so it is the main diligence item."]),
]
RECS = [
    ("Washington, months 0-12:", "Spokane outpatient hub plus WA-wide telehealth into Kitsap and Thurston (#8). One license and one payer landscape cover three top-8 markets."),
    ("Salt Lake City, months 9-18:", f"Largest single prize ({M(m['Salt Lake']['som'])} of SOM, about half), after payer-rate diligence."),
    ("Kenton KY and Santa Cruz CA, 18+:", "Kenton through the Cincinnati metro (KY and OH licenses); Santa Cruz as telehealth-only."),
    ("Next 90 days:", f"payer-rate diligence in WA and UT; a competitor and provider census (NPPES) to replace the HPSA proxy; "
                      f"a recruiting test for the ~{T['ftes']:.0f} clinician FTEs the base case needs. Go/no-go on the Spokane hub at day 90."),
]
RISKS = ("Risks: PLACES measures lifetime diagnosis, so the 40% active-need conversion is the largest uncertainty "
         f"(25-55% moves SOM {M(F['sens_need_seek_min'])}-{M(F['sens_need_seek_max'])}). HPSAs flag shortage rather than count "
         "providers. Kentucky data is from BRFSS 2022. Each point of market share is worth "
         f"~{M(T['som'] / 4, 2)} a year. Model, sensitivities and code: outputs/market_model.xlsx, src/.")

# --------------------------------------------------------------- DOCX
doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Inches(8.5), Inches(11)
for side in ("left_margin", "right_margin"):
    setattr(sec, side, Inches(0.75))
sec.top_margin, sec.bottom_margin = Inches(0.6), Inches(0.55)
st = doc.styles["Normal"]
st.font.name, st.font.size = "Calibri", Pt(10)
st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
st.paragraph_format.space_after = Pt(3)
st.paragraph_format.line_spacing = 1.0
NAVY = RGBColor(0x16, 0x32, 0x4A)
ORANGE = RGBColor(0xC4, 0x55, 0x1C)


def para(text="", bold=False, size=None, color=None, after=3, before=0, italic=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_after, p.paragraph_format.space_before = Pt(after), Pt(before)
    if text:
        r = p.add_run(text)
        r.bold, r.italic = bold, italic
        if size:
            r.font.size = Pt(size)
        if color:
            r.font.color.rgb = color
    return p


t = para("MEMORANDUM", True, 16, NAVY, after=4)
t.runs[0].font.name = "Cambria"
for k_, v_ in HEAD:
    p = para(after=0)
    r = p.add_run(f"{k_}:\t"); r.bold = True
    p.add_run(v_)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(0.7))
rule = para(after=4)
pPr = rule._p.get_or_add_pPr()
bdr = OxmlElement("w:pBdr"); b = OxmlElement("w:bottom")
for a, v in (("w:val", "single"), ("w:sz", "6"), ("w:space", "1"), ("w:color", "16324A")):
    b.set(qn(a), v)
bdr.append(b); pPr.append(bdr)

p = para(after=5)
r = p.add_run("Recommendation. "); r.bold = True; r.font.color.rgb = ORANGE
p.add_run(BLUF)

for h, items in SECTIONS:
    para(h, True, 11, NAVY, after=2, before=2)
    for it in items:
        q = doc.add_paragraph(it, style="List Bullet")
        q.paragraph_format.space_after = Pt(2)

para("3. Market size (Year 3, annual revenue, base case)", True, 11, NAVY, after=2, before=2)
tbl = doc.add_table(rows=1, cols=6)
tbl.style = "Light Grid Accent 1"
tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
for c, h in zip(tbl.rows[0].cells, ["Market", "TAM", "SAM", "SOM", "Patients", "Clinician FTEs"]):
    c.text = h
rows = [[x["name"], M(x["tam"]), M(x["sam"]), M(x["som"], 2), f"{x['som_pts']:,.0f}", f"{x['ftes']:.1f}"] for x in F["markets"]]
rows.append(["Total top 5", M(T["tam"]), M(T["sam"]), M(T["som"], 2), f"{T['som_pts']:,.0f}", f"{T['ftes']:.1f}"])
for rw in rows:
    cells = tbl.add_row().cells
    for c, v in zip(cells, rw):
        c.text = v
for i, row in enumerate(tbl.rows):
    for j, c in enumerate(row.cells):
        for pp in c.paragraphs:
            pp.paragraph_format.space_after = Pt(0)
            if j:
                pp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            for rr in pp.runs:
                rr.font.size = Pt(9)
                rr.bold = i == 0 or i == len(tbl.rows) - 1
para(f"TAM = adults with depression x 40% active annual need x $1,600 per patient. SAM = 18-64, insured, 55% seeking care, "
     f"85% reachable. SOM = 4% share, lifted in shortage areas. Scenarios: Bear {M(Sc['Bear']['som'])} | Base "
     f"{M(Sc['Base']['som'])} | Bull {M(Sc['Bull']['som'])}.", size=8.5, italic=True, after=3, before=2)

para("4. Recommendation and next steps", True, 11, NAVY, after=2, before=2)
for h, d in RECS:
    q = doc.add_paragraph(style="List Number")
    q.paragraph_format.space_after = Pt(1)
    r = q.add_run(h + " "); r.bold = True
    q.add_run(d)
para(RISKS, size=8.5, italic=True, before=4, after=0)
para("Sources: CDC PLACES 2025 release (BRFSS 2023; KY and PA from the 2024 release); HRSA Mental Health HPSA detail file "
     "(Nov 2026); U.S. Census ACS 2019-2023 5-year (B01001, B01003, B19013, B27010).", size=8, color=RGBColor(0x5E, 0x6B, 0x75), before=2, after=0)
doc.save(ROOT / "outputs/recommendation_memo.docx")

# --------------------------------------------------------------- Markdown
md = ["# Memo: Where to expand mental-health services", "",
      " | ".join(f"**{k_}:** {v_}" for k_, v_ in HEAD), "", f"**Recommendation.** {BLUF}", ""]
for h, items in SECTIONS:
    md += [f"### {h}", ""] + [f"- {it}" for it in items] + [""]
md += ["### 3. Market size (Year 3, annual revenue, base case)", "",
       "| Market | TAM | SAM | SOM | Patients | Clinician FTEs |", "|---|--:|--:|--:|--:|--:|"]
md += ["| " + " | ".join(r_) + " |" for r_ in rows[:-1]] + ["| **" + "** | **".join(rows[-1]) + "** |", ""]
md += [f"*Scenarios: Bear {M(Sc['Bear']['som'])} / Base {M(Sc['Base']['som'])} / Bull {M(Sc['Bull']['som'])}.*", "",
       "### 4. Recommendation and next steps", ""]
md += [f"{i}. **{h}** {d}" for i, (h, d) in enumerate(RECS, 1)] + ["", f"*{RISKS}*", ""]
(ROOT / "outputs/recommendation_memo.md").write_text("\n".join(md))
print("memo written")
