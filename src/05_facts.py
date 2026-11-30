"""Collect every number the memo and deck quote into outputs/facts.json
(single source of truth: processed CSVs + the recalculated workbook)."""
from pathlib import Path
import json
import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
d = pd.read_csv(ROOT / "data/processed/county_scored.csv", dtype={"fips": str}).set_index("fips")
v = d[d.viable_market].sort_values("opportunity_score", ascending=False)
u = d.sort_values("unmet_need_adults", ascending=False)
wb = load_workbook(ROOT / "outputs/market_model.xlsx", data_only=True)
M, S = wb["Market Sizing"], wb["Sensitivity"]
if any(M.cell(r, 11).value is None for r in range(6, 12)):
    raise SystemExit("Workbook has no cached values: run the xlsx recalc step first")

f = {
    "n_counties": len(d),
    "adults_dep_m": d.depressed_adults.sum() / 1e6,
    "dep_rate": d.depressed_adults.sum() / d.pop_18plus.sum(),
    "n_hpsa_counties": int((d.hpsa_count > 0).sum()),
    "hpsa_pop_m": d.hpsa_designated_pop.clip(upper=d.pop_total).sum() / 1e6,
    "hpsa_pop_share": d.hpsa_designated_pop.clip(upper=d.pop_total).sum() / d.pop_total.sum(),
    "unmet_m": d.unmet_need_adults.sum() / 1e6,
    "top10_unmet_share": u.unmet_need_adults.head(10).sum() / d.unmet_need_adults.sum(),
    "n_viable": len(v),
    "unmet_top10": [dict(name=f"{r.county}, {r.state}", unmet=r.unmet_need_adults, hpsa_share=r.hpsa_pop_share)
                    for _, r in u.head(10).iterrows()],
    "percap_top": [dict(name=f"{r.county}, {r.state}", per1k=r.unmet_need_per_1k_adults)
                   for _, r in d[d.pop_18plus >= 5000].sort_values("unmet_need_per_1k_adults", ascending=False).head(5).iterrows()],
    "opp_top10": [dict(name=f"{r.county}, {r.state}", score=r.opportunity_score,
                       **{k: 100 * w * r[f"f_{k}"] for k, w in
                          dict(need_scale=.25, supply_gap=.25, prevalence=.10, insured=.15, income=.10, working_age=.15).items()})
                  for _, r in v.head(10).iterrows()],
    "markets": [],
    "scenarios": {},
    "sens_share_rev": {"rows": [], "cols": [], "vals": []},
}
sens = pd.read_csv(ROOT / "data/processed/weight_sensitivity.csv", dtype={"fips": str}).set_index("fips")
for n, (fips, r) in enumerate(v.head(5).iterrows()):
    row = 6 + n
    f["markets"].append(dict(
        name=f"{r.county}, {r.state}", fips=fips, score=r.opportunity_score, depressed=r.depressed_adults,
        unmet=r.unmet_need_adults, hpsa_share=r.hpsa_pop_share, hpsa_score=r.hpsa_max_score,
        uninsured=r.uninsured_rate_19_64, income=r.median_hh_income, data_year=int(r.brfss_year),
        tam=M.cell(row, 5).value, sam=M.cell(row, 8).value, som=M.cell(row, 11).value,
        som_pts=M.cell(row, 10).value, ftes=M.cell(row, 12).value,
        ranks={c.replace("rank_", ""): int(sens.loc[fips, c]) for c in sens.columns if c.startswith("rank_")}))
f["total"] = dict(tam=M["E11"].value, sam=M["H11"].value, som=M["K11"].value, som_pts=M["J11"].value, ftes=M["L11"].value)
for r in (20, 21, 22):
    f["scenarios"][M.cell(r, 2).value] = dict(tam=M.cell(r, 3).value, sam=M.cell(r, 4).value,
                                              som=M.cell(r, 5).value, pts=M.cell(r, 6).value, ftes=M.cell(r, 7).value)
# Sensitivity table 1 (share x revenue): header row 7, rows 8-12, cols C..I
f["sens_share_rev"]["cols"] = [S.cell(7, c).value for c in range(3, 10)]
for r in range(8, 13):
    f["sens_share_rev"]["rows"].append(S.cell(r, 2).value)
    f["sens_share_rev"]["vals"].append([S.cell(r, c).value for c in range(3, 10)])
# Sensitivity table 2 (need x seek): header row 16, rows 17-23
t2 = [[S.cell(r, c).value for c in range(3, 10)] for r in range(17, 24)]
f["sens_need_seek_min"], f["sens_need_seek_max"] = min(map(min, t2)), max(map(max, t2))
(ROOT / "outputs/facts.json").write_text(json.dumps(f, indent=1, default=float))
print(json.dumps({k: f[k] for k in ["total", "scenarios", "sens_need_seek_min", "sens_need_seek_max"]}, indent=1, default=float))
