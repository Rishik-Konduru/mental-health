"""Unmet-need metrics and weighted opportunity score.

Reads  data/processed/county_master.csv
Writes data/processed/county_scored.csv
       data/processed/weight_sensitivity.csv
"""
from pathlib import Path
import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
P = ROOT / "data" / "processed"
df = pd.read_csv(P / "county_master.csv", dtype={"fips": str}).set_index("fips")

MH_HPSA_MAX_SCORE = 25  # HRSA mental-health HPSA scores run 0-25

# ------------------------------------------------------------ Unmet need
# Severity-weighted share of residents inside a mental-health shortage area.
df["shortage_intensity"] = df["hpsa_pop_share"] * df["hpsa_max_score"] / MH_HPSA_MAX_SCORE
# Absolute gap: adults with depression who live in a designated shortage area,
# weighted by how severe that shortage is.
df["unmet_need_adults"] = df["depressed_adults"] * df["shortage_intensity"]
# Per-capita lens (for rural / small-county view)
df["unmet_need_per_1k_adults"] = 1000 * df["unmet_need_adults"] / df["pop_18plus"]
# Depressed adults per mental-health provider FTE currently serving the HPSA
df["depressed_per_hpsa_fte"] = np.where(
    df["hpsa_current_fte"] > 0.05,
    df["depressed_adults"] * df["hpsa_pop_share"] / df["hpsa_current_fte"], np.nan)
df["unmet_need_rank"] = df["unmet_need_adults"].rank(ascending=False, method="min").astype(int)

# ------------------------------------------------------------ Opportunity score
# Each factor -> percentile rank (0-1) across counties, so units do not matter
# and outliers (LA County) cannot swamp the index.
FACTORS = {
    #  name                 column                  higher-is-better  base weight   rationale
    "need_scale":       ("depressed_adults",        True,  0.25),  # patients to serve
    "supply_gap":       ("shortage_intensity",      True,  0.25),  # how under-served
    "prevalence":       ("depression_ageadj",       True,  0.10),  # need intensity, age-neutral
    "insured":          ("uninsured_rate_19_64",    False, 0.15),  # reimbursable demand
    "income":           ("median_hh_income",        True,  0.10),  # ability to pay / commercial mix
    "working_age":      ("share_18_64",             True,  0.15),  # telehealth adoption skews <65
}
for name, (col, up, _) in FACTORS.items():
    r = df[col].rank(pct=True)
    df[f"f_{name}"] = (r if up else 1 - r).fillna(0.5)


def score(weights: dict) -> pd.Series:
    w = pd.Series(weights) / sum(weights.values())
    return 100 * sum(df[f"f_{k}"] * v for k, v in w.items())


BASE = {k: v[2] for k, v in FACTORS.items()}
df["opportunity_score"] = score(BASE).round(1)
df["opportunity_rank"] = df["opportunity_score"].rank(ascending=False, method="min").astype(int)

# Market-viability screen for the expansion short list: a hybrid
# telehealth + outpatient hub needs scale, so require >= 25k adults with
# depression (roughly a county of ~110k+ adults).
MIN_DEPRESSED_ADULTS = 25_000
df["viable_market"] = df["depressed_adults"] >= MIN_DEPRESSED_ADULTS
df["viable_rank"] = np.nan
v = df[df["viable_market"]].sort_values("opportunity_score", ascending=False)
df.loc[v.index, "viable_rank"] = np.arange(1, len(v) + 1)

# ------------------------------------------------------------ Weight sensitivity
SCENARIOS = {
    "Base":           BASE,
    "Equal weights":  {k: 1 for k in FACTORS},
    "Need-led":       dict(BASE, need_scale=0.20, supply_gap=0.35, prevalence=0.20, insured=0.10, income=0.05, working_age=0.10),
    "Payer-led":      dict(BASE, need_scale=0.20, supply_gap=0.15, prevalence=0.05, insured=0.30, income=0.20, working_age=0.10),
    "Scale-led":      dict(BASE, need_scale=0.45, supply_gap=0.20, prevalence=0.05, insured=0.10, income=0.10, working_age=0.10),
}
viable = df["viable_market"]
rows = []
for name, w in SCENARIOS.items():
    s = score(w)[viable].rank(ascending=False, method="min")
    df.loc[viable, f"rank_{name.lower().replace(' ', '_').replace('-', '_')}"] = s
top5 = v.index[:5]
sens = df.loc[top5, ["county", "state"] + [c for c in df.columns if c.startswith("rank_")]]
sens.to_csv(P / "weight_sensitivity.csv")

df.to_csv(P / "county_scored.csv", float_format="%.6g")

pd.set_option("display.width", 220)
cols = ["county", "state", "pop_total", "depressed_adults", "hpsa_pop_share", "hpsa_max_score",
        "unmet_need_adults", "uninsured_rate_19_64", "median_hh_income", "opportunity_score"]
print("\nTop 15 by absolute unmet need\n", df.sort_values("unmet_need_adults", ascending=False)[cols].head(15).round(3).to_string())
print("\nTop 15 per-capita unmet need (adults>=5k)\n",
      df[df.pop_18plus >= 5000].sort_values("unmet_need_per_1k_adults", ascending=False)[cols + ["unmet_need_per_1k_adults"]].head(15).round(3).to_string())
print("\nTop 15 opportunity (all)\n", df.sort_values("opportunity_score", ascending=False)[cols].head(15).round(3).to_string())
print("\nTop 15 opportunity (viable markets)\n", v[cols].head(15).round(3).to_string())
print(f"\nViable markets: {viable.sum()}")
print("\nRank stability of base top 5 across weight scenarios\n", sens.to_string())
