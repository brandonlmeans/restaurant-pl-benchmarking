"""Restaurant P&L benchmarking from SEC 10-K income statements.

Reads raw/sec_10k_restaurant_pl_raw.txt (restaurant sales and restaurant-level costs
parsed from each company's 10-K income statement, current-year column) and
raw/fred_price_and_wage_indexes_annual.csv. Writes tidy tables to clean/ and charts to charts/.

Run from the project folder:  python scripts/benchmark_analysis.py
"""
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RAW, CLEAN, CHARTS = ROOT / "raw", ROOT / "clean", ROOT / "charts"
CLEAN.mkdir(exist_ok=True)
CHARTS.mkdir(exist_ok=True)

CHAINS = {  # ticker: (name, segment)
    "TXRH": ("Texas Roadhouse", "Casual dining"),
    "DRI": ("Darden (Olive Garden, LongHorn)", "Casual dining"),
    "CAKE": ("Cheesecake Factory", "Casual dining"),
    "BJRI": ("BJ's Restaurants", "Casual dining"),
    "EAT": ("Brinker (Chili's)", "Casual dining"),
    "RRGB": ("Red Robin", "Casual dining"),
    "FWRG": ("First Watch", "Daytime dining"),
    "CMG": ("Chipotle", "Fast casual"),
    "SHAK": ("Shake Shack", "Fast casual"),
}
SHORT = {"TXRH": "Texas Roadhouse", "DRI": "Darden", "CAKE": "Cheesecake Factory", "BJRI": "BJ's", "EAT": "Brinker",
         "RRGB": "Red Robin", "FWRG": "First Watch", "CMG": "Chipotle", "SHAK": "Shake Shack"}

BLUE, GREY, LIGHT, RED = "#1F4E79", "#9E9E9E", "#C9D6E3", "#C0392B"
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 11, "axes.spines.top": False,
                     "axes.spines.right": False, "axes.titleweight": "bold", "axes.titlesize": 13})
SRC = "Source: company 10-K income statements via SEC EDGAR; restaurant-level costs as % of restaurant sales"

# ---------------------------------------------------------------- load and standardize
rows = [r.strip().split("/") for line in open(RAW / "sec_10k_restaurant_pl_raw.txt")
        for r in line.split("|") if r.strip()]
pl = pd.DataFrame(rows, columns=["ticker", "period_end", "restaurant_sales", "food_beverage", "labor", "occupancy_other"])
for c in ["restaurant_sales", "food_beverage", "labor", "occupancy_other"]:
    pl[c] = pl[c].astype(float)
pe = pd.to_datetime(pl.period_end)
pl["fiscal_year"] = pe.dt.year.where(pe.dt.month != 1, pe.dt.year - 1)   # 52/53-week years ending in early January
pl["company"] = pl.ticker.map(lambda t: CHAINS[t][0])
pl["segment"] = pl.ticker.map(lambda t: CHAINS[t][1])
# Darden and Brinker report in millions; everyone else in thousands. Store all in $ millions.
millions = pl.ticker.isin(["DRI", "EAT"])
for c in ["restaurant_sales", "food_beverage", "labor", "occupancy_other"]:
    pl[c] = pl[c].where(millions, pl[c] / 1000).round(2)
for c in ["food_beverage", "labor", "occupancy_other"]:
    pl[f"{c}_pct"] = (pl[c] / pl.restaurant_sales * 100).round(2)
pl["prime_cost_pct"] = (pl.food_beverage_pct + pl.labor_pct).round(2)
pl["restaurant_margin_pct"] = (100 - pl.prime_cost_pct - pl.occupancy_other_pct).round(2)
pl = pl.sort_values(["ticker", "fiscal_year"]).reset_index(drop=True)
assert not pl.duplicated(["ticker", "fiscal_year"]).any()
pl.drop(columns="period_end").to_csv(CLEAN / "restaurant_pl_by_chain_year.csv", index=False)

latest = pl.groupby("ticker").tail(1).copy()
latest = latest.sort_values("restaurant_margin_pct", ascending=False)
latest[["company", "segment", "fiscal_year", "restaurant_sales", "food_beverage_pct", "labor_pct",
        "occupancy_other_pct", "prime_cost_pct", "restaurant_margin_pct"]].to_csv(CLEAN / "benchmark_latest_year.csv", index=False)
bench = latest[["food_beverage_pct", "labor_pct", "occupancy_other_pct", "prime_cost_pct", "restaurant_margin_pct"]].describe(
    percentiles=[0.25, 0.5, 0.75]).T[["min", "25%", "50%", "75%", "max"]].round(1)
bench.to_csv(CLEAN / "benchmark_ranges_latest_year.csv")

# ---------------------------------------------------------------- 2019 vs latest
base = pl[pl.fiscal_year == 2019].set_index("ticker")
lat = latest.set_index("ticker")
chg = pd.DataFrame({
    "company": lat.company,
    "latest_fiscal_year": lat.fiscal_year,
    "food_beverage_pp": lat.food_beverage_pct - base.food_beverage_pct,
    "labor_pp": lat.labor_pct - base.labor_pct,
    "occupancy_other_pp": lat.occupancy_other_pct - base.occupancy_other_pct,
    "restaurant_margin_pp": lat.restaurant_margin_pct - base.restaurant_margin_pct,
    "sales_growth_pct": (lat.restaurant_sales / base.restaurant_sales - 1) * 100,
}).dropna().round(1).sort_values("restaurant_margin_pp")
chg.to_csv(CLEAN / "change_2019_to_latest.csv")

# ---------------------------------------------------------------- what separates high-margin chains
corr = pl[["restaurant_margin_pct", "food_beverage_pct", "labor_pct", "occupancy_other_pct", "prime_cost_pct"]].corr()[
    "restaurant_margin_pct"].drop("restaurant_margin_pct").round(2)
corr.to_csv(CLEAN / "margin_correlations.csv", header=["r_with_restaurant_margin"])
seg = latest.groupby("segment")[["food_beverage_pct", "labor_pct", "occupancy_other_pct", "restaurant_margin_pct"]].median().round(1)
seg.to_csv(CLEAN / "segment_medians_latest_year.csv")

# ---------------------------------------------------------------- prices vs costs
fred = pd.read_csv(RAW / "fred_price_and_wage_indexes_annual.csv").set_index("year")
idx = (fred / fred.loc[2019] * 100).loc[2015:2025].round(1)
idx.to_csv(CLEAN / "price_cost_index_2019_100.csv")

# ---------------------------------------------------------------- charts
def save(fig, name):
    fig.tight_layout()
    fig.savefig(CHARTS / name, dpi=160)
    plt.close(fig)

# 1. Latest-year P&L per $1 of sales
l = latest.iloc[::-1]
fig, ax = plt.subplots(figsize=(10, 5.6))
y = range(len(l))
left = 0
for col, label, color in [("food_beverage_pct", "Food & beverage", "#6C8EBF"), ("labor_pct", "Labor", "#A9C1DD"),
                          ("occupancy_other_pct", "Occupancy & other operating", "#D9D9D9"),
                          ("restaurant_margin_pct", "Restaurant margin", BLUE)]:
    ax.barh(list(y), l[col], left=left, color=color, label=label)
    for i, (v, lft) in enumerate(zip(l[col], left if isinstance(left, pd.Series) else [0] * len(l))):
        ax.text(lft + v / 2, i, f"{v:.0f}%", ha="center", va="center", fontsize=9,
                color="white" if color == BLUE else "#222222")
    left = (left + l[col]) if isinstance(left, pd.Series) else l[col].copy()
ax.set_yticks(list(y))
ax.set_yticklabels([f"{SHORT[t]} (FY{fy})" for t, fy in zip(l.ticker, l.fiscal_year)])
ax.set_xlim(0, 100)
ax.set_xlabel("% of restaurant sales")
ax.legend(frameon=False, ncol=4, loc="upper center", bbox_to_anchor=(0.45, -0.1), fontsize=9)
ax.set_title("Where each dollar of restaurant sales goes (latest fiscal year)")
fig.text(0.01, 0.01, SRC + ". Darden excludes marketing from restaurant costs.", fontsize=7.5, color="#666666")
save(fig, "1_pl_per_dollar_latest.png")

# 2. Margin trend
fig, ax = plt.subplots(figsize=(10, 5.4))
p = pl[(pl.fiscal_year >= 2015) & (pl.fiscal_year <= 2025)].pivot(index="fiscal_year", columns="ticker", values="restaurant_margin_pct")
for t in p.columns:
    ax.plot(p.index, p[t], color=LIGHT, lw=1.5)
    last = p[t].dropna()
    nudge = {"BJRI": -7, "TXRH": 5}.get(t, 0)
    ax.annotate(SHORT[t], (last.index[-1], last.iloc[-1]), xytext=(4, nudge), textcoords="offset points",
                fontsize=8, color="#666666", va="center")
med = p.median(axis=1)
ax.plot(med.index, med, color=BLUE, lw=3.5, label="Median of the chains")
ax.axvspan(2019.6, 2020.4, color="#F2F2F2")
ax.text(2020, ax.get_ylim()[1] * 0.97, "COVID", ha="center", fontsize=9, color="#666666", va="top")
ax.set_xlim(2015, 2026.6)
ax.set_ylabel("Restaurant-level margin (% of sales)")
ax.legend(frameon=False, loc="lower left")
ax.set_title("Margins crashed in 2020; by 2025 the median chain was back near its 2019 level")
fig.text(0.01, 0.01, SRC, fontsize=7.5, color="#666666")
save(fig, "2_margin_trend.png")

# 3. Change in each cost line, 2019 -> latest
fig, ax = plt.subplots(figsize=(10, 5.4))
c3 = chg.copy()
x = range(len(c3))
w = 0.27
ax.bar([i - w for i in x], c3.food_beverage_pp, width=w, color="#6C8EBF", label="Food & beverage")
ax.bar(list(x), c3.labor_pp, width=w, color="#A9C1DD", label="Labor")
ax.bar([i + w for i in x], c3.occupancy_other_pp, width=w, color=GREY, label="Occupancy & other")
ax.scatter(list(x), c3.restaurant_margin_pp, color=RED, zorder=5, s=60, label="Change in margin", marker="D")
ax.axhline(0, color="#444444", lw=1)
ax.set_xticks(list(x))
ax.set_xticklabels([SHORT[t] for t in c3.index], rotation=20, ha="right")
ax.set_ylabel("Change, percentage points of sales")
ax.legend(frameon=False, ncol=4, fontsize=9, loc="upper center", bbox_to_anchor=(0.5, -0.2))
ax.set_title("Since 2019, most chains cut labor as a share of sales, but other costs crept up")
fig.text(0.01, 0.01, SRC + ". Brinker and First Watch have no fiscal 2019 data in this set.", fontsize=7.5, color="#666666")
save(fig, "3_cost_change_2019_latest.png")

# 4. Prices vs costs
fig, ax = plt.subplots(figsize=(10, 5.4))
lines = [("cpi_food_away_from_home", "Menu prices (CPI food away from home)", BLUE, 3),
         ("ppi_processed_foods_feeds", "Wholesale food costs (PPI processed foods)", RED, 2),
         ("avg_hourly_earnings_leisure_hospitality_usd", "Hospitality wages (avg hourly earnings)", GREY, 2.5),
         ("cpi_all_items", "Overall inflation (CPI)", "#BBBBBB", 1.5)]
for col, label, color, lw in lines:
    ax.plot(idx.index, idx[col], color=color, lw=lw)
    ax.annotate(f"{label}: {idx[col][2025]:.0f}", (2025, idx[col][2025]), xytext=(6, 0), textcoords="offset points",
                fontsize=9, color=color, va="center")
ax.axhline(100, color="#DDDDDD", lw=1)
ax.set_xlim(2015, 2031)
ax.set_xticks(range(2015, 2026, 2))
ax.set_ylabel("Index, 2019 = 100")
ax.set_title("Wages rose faster than menu prices since 2019")
fig.text(0.01, 0.01, "Sources: BLS CPI-U, PPI and Current Employment Statistics via FRED (CUSR0000SEFV, WPU02, CES7000000003, CPIAUCSL)",
         fontsize=7.5, color="#666666")
save(fig, "4_prices_vs_costs.png")

# ---------------------------------------------------------------- headline numbers
print("Chain-years:", len(pl), "| chains:", pl.ticker.nunique(), "| years:", pl.fiscal_year.min(), "-", pl.fiscal_year.max())
print(latest[["ticker", "fiscal_year", "food_beverage_pct", "labor_pct", "occupancy_other_pct", "prime_cost_pct",
              "restaurant_margin_pct"]].round(1).to_string(index=False))
print("\nBenchmark ranges, latest year:\n", bench)
print("\nSegment medians:\n", seg)
print("\nChange 2019 -> latest:\n", chg)
print("\nCorrelation with margin (all chain-years):\n", corr)
print("\nMedian margin by year:\n", med.round(1).to_string())
print("\nIndex 2025 (2019=100):\n", idx.loc[2025])
