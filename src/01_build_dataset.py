"""Build a county-level analytic table from three public sources.

Inputs (data/raw/, see README for download commands):
  * CDC PLACES 2025 release (BRFSS 2023), county, measure DEPRESSION
      places_depression_county.json  (age-adjusted prevalence)
      places_depression_crude.json   (crude prevalence -> head counts)
      places2024_ky_pa_*.json        (2024 release backfill for KY and PA)
  * HRSA Mental Health HPSA detail file   hpsa_mental_health.csv
  * Census ACS 2019-2023 5-year table-based summary files
      acs5y2023_b01003.dat  total population
      acs5y2023_b01001.dat  sex by age            -> adults 18-64
      acs5y2023_b19013.dat  median household income
      acs5y2023_b27010.dat  health insurance by age -> uninsured / Medicaid

Output: data/processed/county_master.csv (one row per county FIPS)
"""
from pathlib import Path
import json
import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw"
OUT = ROOT / "data" / "processed"
OUT.mkdir(parents=True, exist_ok=True)


# ---------------------------------------------------------------- ACS
def acs_county(table: str, cols: list[str]) -> pd.DataFrame:
    """Read county rows (summary level 050) of an ACS table-based SF file."""
    path = RAW / f"acs5y2023_{table.lower()}.dat"
    keep = ["GEO_ID"] + [f"{table}_E{c}" for c in cols]
    rows = []
    with open(path) as f:
        header = f.readline().rstrip("\n").split("|")
        idx = [header.index(k) for k in keep]
        for line in f:
            if line.startswith("0500000US"):
                parts = line.rstrip("\n").split("|")
                rows.append([parts[i] for i in idx])
    df = pd.DataFrame(rows, columns=keep)
    df["fips"] = df["GEO_ID"].str[-5:]
    for k in keep[1:]:
        df[k] = pd.to_numeric(df[k], errors="coerce")
    return df.drop(columns="GEO_ID").set_index("fips")


pop = acs_county("B01003", ["001"])
age_cols = [f"{i:03d}" for i in list(range(7, 20)) + list(range(31, 44))]
age = acs_county("B01001", age_cols)
inc = acs_county("B19013", ["001"])
ins_cols = ["001", "017", "018", "023", "033", "034", "039", "050", "066"]
ins = acs_county("B27010", ins_cols)

acs = pd.DataFrame(index=pop.index)
acs["pop_total"] = pop["B01003_E001"]
acs["pop_18_64"] = age.sum(axis=1)
acs["median_hh_income"] = inc["B19013_E001"].where(inc["B19013_E001"] > 0)
civ = ins["B27010_E001"]
acs["uninsured_rate"] = (ins[["B27010_E017", "B27010_E033", "B27010_E050", "B27010_E066"]].sum(axis=1)) / civ
adults1964 = ins["B27010_E018"] + ins["B27010_E034"]
acs["uninsured_rate_19_64"] = (ins["B27010_E033"] + ins["B27010_E050"]) / adults1964
acs["medicaid_only_rate_19_64"] = (ins["B27010_E023"] + ins["B27010_E039"]) / adults1964
acs["share_18_64"] = acs["pop_18_64"] / acs["pop_total"]
acs.to_csv(OUT / "acs_county_extract.csv", float_format="%.6g")  # small, git-friendly

# ---------------------------------------------------------------- PLACES
def places(fname: str, col: str) -> pd.DataFrame:
    d = pd.DataFrame(json.load(open(RAW / fname)))
    d = d.rename(columns={"locationid": "fips", "data_value": col})
    d[col] = pd.to_numeric(d[col]) / 100
    return d.set_index("fips")

pa = places("places_depression_county.json", "depression_ageadj")
pc = places("places_depression_crude.json", "depression_crude")
# The 2025 release omits Kentucky and Pennsylvania (their 2023 BRFSS did not
# meet CDC's criteria). Backfill those two states from the 2024 release
# (BRFSS 2022) so ~190 counties are not silently dropped; flagged via brfss_year.
pa = pd.concat([pa, places("places2024_ky_pa_AgeAdjPrv.json", "depression_ageadj")])
pc = pd.concat([pc, places("places2024_ky_pa_CrdPrv.json", "depression_crude")])
pl = pa[["stateabbr", "statedesc", "locationname", "year", "depression_ageadj", "totalpop18plus"]].join(
    pc[["depression_crude"]]
)
pl = pl[pl.index.str.len() == 5]  # drop the national ("59") row
pl["totalpop18plus"] = pd.to_numeric(pl["totalpop18plus"])
pl = pl.rename(columns={"stateabbr": "state", "statedesc": "state_name",
                        "locationname": "county", "year": "brfss_year",
                        "totalpop18plus": "pop_18plus"})

# ---------------------------------------------------------------- HRSA HPSA
h = pd.read_csv(RAW / "hpsa_mental_health.csv", dtype=str, low_memory=False)
active = h["HPSA Status"].isin(["Designated", "Proposed For Withdrawal"])
area_types = ["Geographic HPSA", "High Needs Geographic HPSA", "HPSA Population"]
h = h[active & h["Designation Type"].isin(area_types)].copy()
h["fips"] = h["Common State County FIPS Code"].str.zfill(5)
for c in ["HPSA Score", "HPSA Designation Population", "HPSA FTE", "HPSA Shortage"]:
    h[c] = pd.to_numeric(h[c], errors="coerce")

# One row per (HPSA, county); HPSA-level metrics repeat on every component row.
hc = (h.groupby(["HPSA ID", "fips"])
        .agg(score=("HPSA Score", "max"),
             desig_pop=("HPSA Designation Population", "max"),
             fte=("HPSA FTE", "max"),
             shortage=("HPSA Shortage", "max"),
             dtype=("Designation Type", "first"),
             comp=("HPSA Component Type Description", lambda s: set(s)),
             rural=("Rural Status", "first"))
        .reset_index())
# Allocate each HPSA's designated population / shortage FTE to the counties it
# touches in proportion to county population (an HPSA spanning 3 counties is
# split by their relative size). Capped later at county population.
hc = hc.join(acs["pop_total"], on="fips")
hc["w"] = hc["pop_total"] / hc.groupby("HPSA ID")["pop_total"].transform("sum")
hc["alloc_pop"] = hc["desig_pop"] * hc["w"]
hc["alloc_shortage"] = hc["shortage"] * hc["w"]
hc["alloc_fte"] = hc["fte"] * hc["w"]
hc["whole_county_geo"] = hc.apply(
    lambda r: r["dtype"] != "HPSA Population" and r["comp"] == {"Single County"}, axis=1)

hp = hc.groupby("fips").agg(
    hpsa_count=("HPSA ID", "nunique"),
    hpsa_max_score=("score", "max"),
    hpsa_designated_pop=("alloc_pop", "sum"),
    hpsa_shortage_fte=("alloc_shortage", "sum"),
    hpsa_current_fte=("alloc_fte", "sum"),
    hpsa_whole_county=("whole_county_geo", "any"),
    hpsa_rural=("rural", lambda s: (s == "Rural").any()),
)

# ---------------------------------------------------------------- JOIN
df = pl.join(acs, how="left").join(hp, how="left")
df.index.name = "fips"
df["hpsa_count"] = df["hpsa_count"].fillna(0).astype(int)
for c in ["hpsa_max_score", "hpsa_designated_pop", "hpsa_shortage_fte", "hpsa_current_fte"]:
    df[c] = df[c].fillna(0)
df["hpsa_whole_county"] = df["hpsa_whole_county"].astype("boolean").fillna(False).astype(bool)
df["hpsa_rural"] = df["hpsa_rural"].astype("boolean").fillna(False).astype(bool)
df["hpsa_pop_share"] = (df["hpsa_designated_pop"] / df["pop_total"]).clip(upper=1).fillna(0)

# Loving County TX (pop ~50) has no prevalence estimate; drop rows lacking need data.
df = df[df["depression_crude"].notna() & df["pop_total"].notna()]

# Need: adults with depression (crude prevalence x adult population)
df["depressed_adults"] = df["depression_crude"] * df["pop_18plus"]
df["depressed_adults_18_64"] = df["depression_crude"] * df["pop_18_64"]

print(f"Counties in PLACES: {len(pl):,}; matched to ACS: {df['pop_total'].notna().sum():,}; "
      f"with active MH HPSA: {(df['hpsa_count'] > 0).sum():,}")
df.to_csv(OUT / "county_master.csv", float_format="%.6g")
print("wrote", OUT / "county_master.csv", df.shape)
