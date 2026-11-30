"""Static charts for the deck and memo (PNG, 2x). Reads processed data + recalculated model."""
from pathlib import Path
import geopandas as gpd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.colors import LinearSegmentedColormap
import numpy as np
import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
FIG = ROOT / "outputs" / "figures"
FIG.mkdir(parents=True, exist_ok=True)
df = pd.read_csv(ROOT / "data/processed/county_scored.csv", dtype={"fips": str}).set_index("fips")
viable = df[df.viable_market].sort_values("opportunity_score", ascending=False)
top5 = viable.head(5)

INK, INK2, GRID, AXIS = "#191919", "#666666", "#e7e7e7", "#c2c2c2"
SEQ = ["#cce3fd", "#9dc8f7", "#6aabf1", "#338ced", "#2370cd", "#1757ac", "#0e3d7e"]
CAT = ["#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac", "#6a4ce2"]
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 10, "text.color": INK,
                     "axes.edgecolor": AXIS, "axes.labelcolor": INK2, "xtick.color": INK2,
                     "ytick.color": INK2, "axes.spines.top": False, "axes.spines.right": False})


def save(fig, name):
    fig.savefig(FIG / name, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)


# 1. Map: unmet need per 1,000 adults ------------------------------------------
shp = ROOT / "data/raw/shapes"
c = gpd.read_file(shp / "cb_2023_us_county_20m.zip")
s = gpd.read_file(shp / "cb_2023_us_state_20m.zip")
drop = ["02", "15", "72"]
c = c[~c.STATEFP.isin(drop)].to_crs(5070)
s = s[~s.STATEFP.isin(drop)].to_crs(5070)
c = c.merge(df[["unmet_need_per_1k_adults"]], left_on="GEOID", right_index=True, how="left")
cmap = LinearSegmentedColormap.from_list("seq", SEQ)
fig, ax = plt.subplots(figsize=(10, 6))
c[c.unmet_need_per_1k_adults.notna()].plot(column="unmet_need_per_1k_adults", ax=ax, cmap=cmap, linewidth=0.05, edgecolor="white",
       scheme="quantiles", k=5, legend=True,
       legend_kwds={"title": "Unmet-need adults per 1,000 adults (quintiles)", "loc": "lower left",
                    "fontsize": 8, "title_fontsize": 8, "frameon": False, "fmt": "{:.0f}"},
       )
c[c.unmet_need_per_1k_adults.isna()].plot(ax=ax, color="#efefef", linewidth=0)
s.boundary.plot(ax=ax, linewidth=0.4, color="white")
pts = c[c.GEOID.isin(top5.index)].copy()
pts["pt"] = pts.representative_point()
for _, r in pts.iterrows():
    ax.scatter(r.pt.x, r.pt.y, s=70, color="#f47230", edgecolor="white", linewidth=1.5, zorder=5)
    ax.annotate(f"{r.NAME}, {r.STUSPS}", (r.pt.x, r.pt.y), xytext=(6, 5), textcoords="offset points",
                fontsize=8, color=INK, fontweight="bold")
ax.set_axis_off()
save(fig, "map_unmet_need.png")

# 2. Top 10 counties by absolute unmet need ------------------------------------
t = df.sort_values("unmet_need_adults", ascending=False).head(10)[::-1]
fig, ax = plt.subplots(figsize=(6, 4.2))
lab = t.county + ", " + t.state
ax.barh(lab, t.unmet_need_adults / 1000, color=SEQ[3], height=0.62)
for y, (v, sh) in enumerate(zip(t.unmet_need_adults / 1000, t.hpsa_pop_share)):
    ax.text(v + 4, y, f"{v:,.0f}k  ({sh:.0%} in HPSA)", va="center", fontsize=8, color=INK2)
ax.set_xlabel("Adults with depression in shortage areas, severity-weighted (000s)")
ax.xaxis.grid(True, color=GRID, linewidth=0.6)
ax.set_axisbelow(True)
ax.set_xlim(0, t.unmet_need_adults.max() / 1000 * 1.35)
ax.tick_params(axis="y", length=0)
save(fig, "bar_unmet_need_top10.png")

# 3. Opportunity score, stacked weighted contributions --------------------------
W = {"need_scale": 0.25, "supply_gap": 0.25, "prevalence": 0.10, "insured": 0.15, "income": 0.10, "working_age": 0.15}
NAMES = {"need_scale": "Need scale", "supply_gap": "Supply gap", "prevalence": "Prevalence",
         "insured": "Insured", "income": "Income", "working_age": "Working age"}
t = viable.head(10)[::-1]
fig, ax = plt.subplots(figsize=(7.2, 4.3))
left = np.zeros(len(t))
lab = t.county + ", " + t.state
for i, (k, w) in enumerate(W.items()):
    v = 100 * w * t[f"f_{k}"].values
    ax.barh(lab, v, left=left, color=CAT[i], height=0.62, edgecolor="white", linewidth=1.2,
            label=f"{NAMES[k]} ({w:.0%})")
    left += v
for y, v in enumerate(left):
    ax.text(v + 0.8, y, f"{v:.1f}", va="center", fontsize=8.5, color=INK, fontweight="bold")
ax.set_xlim(0, 100)
ax.set_xlabel("Opportunity score (0-100) = weighted national percentile ranks")
ax.legend(ncol=3, loc="upper center", bbox_to_anchor=(0.45, -0.14), frameon=False, fontsize=8)
ax.tick_params(axis="y", length=0)
ax.xaxis.grid(True, color=GRID, linewidth=0.6)
ax.set_axisbelow(True)
save(fig, "bar_opportunity_top10.png")

# 4. TAM / SAM / SOM by county (from recalculated workbook) ---------------------
wb = load_workbook(ROOT / "outputs/market_model.xlsx", data_only=True)
M = wb["Market Sizing"]
rows = [[M.cell(r, col).value for col in (2, 5, 8, 11)] for r in range(6, 11)]
m = pd.DataFrame(rows, columns=["county", "TAM", "SAM", "SOM"])
fig, axes = plt.subplots(1, 3, figsize=(9, 3.0), sharey=True)
for ax, k, col in zip(axes, ["TAM", "SAM", "SOM"], [SEQ[2], SEQ[4], "#f47230"]):
    v = m[k] / 1e6
    ax.barh(m.county[::-1], v[::-1], color=col, height=0.6)
    for y, x in enumerate(v[::-1]):
        ax.text(x + v.max() * 0.03, y, f"${x:,.1f}M", va="center", fontsize=8, color=INK)
    ax.set_title(f"{k}  (total ${v.sum():,.1f}M)", fontsize=10, color=INK, loc="left", fontweight="bold")
    ax.set_xlim(0, v.max() * 1.35)
    ax.set_xticks([])
    ax.spines["bottom"].set_visible(False)
    ax.tick_params(axis="y", length=0)
fig.tight_layout()
save(fig, "bar_tam_sam_som.png")
print("figures:", sorted(p.name for p in FIG.glob("*.png")))
