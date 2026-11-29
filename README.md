# Restaurant P&L Benchmarking
### What separates profitable restaurants, from 99 years of public chain P&Ls

**Tools:** Python (pandas, matplotlib) · Excel (live-formula P&L model) · Tableau · SEC EDGAR · FRED

**[Interactive Tableau dashboard](https://public.tableau.com/app/profile/brandon.means/viz/RestaurantPLBenchmarkingWhatSeparatesProfitableRestaurants/RestaurantPLBenchmarkingWhatSeparatesProfitableRestaurants9publicchainsSEC10-Kdata)** · **[Download the Excel P&L model](model/Restaurant_PL_Model.xlsx)**

## The question
What does a healthy restaurant P&L look like, what separates high-margin restaurants from low-margin ones, and how did 2020–2025 inflation change the math?

## Data
| Source | What it gives |
|---|---|
| Company 10-K income statements via SEC EDGAR | Restaurant sales, food & beverage, labor, and occupancy & other operating costs for 9 public chains: Texas Roadhouse, Darden (Olive Garden, LongHorn), Cheesecake Factory, BJ's, Brinker (Chili's), Red Robin, First Watch, Chipotle and Shake Shack. **99 chain-years**, fiscal 2010–2026 |
| BLS via FRED | Menu prices (CPI food away from home), wholesale food costs (PPI processed foods), hospitality wages (average hourly earnings), overall CPI |

**How the data was built:** the SEC's standard financial data feed leaves out restaurant cost lines, because companies tag them in a way the feed drops. So I parsed the income statement table from each company's 10-K in the browser with JavaScript and took the current-year column from every annual report. Each company's labels were mapped to four standard lines. **Validation:** the results match the companies' own reported figures, for example Texas Roadhouse's 15.5% restaurant margin for 2025 and Cheesecake Factory's and Red Robin's 10-K percentage tables.

**Restaurant-level margin** = restaurant sales − food & beverage − labor − occupancy & other operating costs. It's before corporate overhead, depreciation, interest and taxes, the same measure chains report as "restaurant margin."

## Findings

### 1. A typical restaurant keeps about 18 cents of each sales dollar at the restaurant level
In the latest fiscal year, the median chain spent **26% on food & beverage, 33% on labor and 23% on occupancy & other**, keeping a **17.8% restaurant margin**. The middle half of chains kept 15.5% to 21.7%.

![P&L per dollar](charts/1_pl_per_dollar_latest.png)

### 2. Labor is what separates high and low margins
Across all 99 chain-years, restaurant margin is strongly tied to labor % (**r = −0.78**) and occupancy & other % (r = −0.65). Food cost has almost no link (r = 0.23).
- **Fast casual** (Chipotle, Shake Shack) runs labor at about 25% of sales and earns a **24% median margin**. Counter service needs fewer staff per guest.
- **Casual dining** runs labor near 34% and earns about **16%**.
- **Texas Roadhouse has the highest food cost (35%) but still earns a 15.5% margin.** It spends heavily on portions and keeps rent and other costs low (16%). A high food cost isn't a problem if the rest of the P&L is built around it.

### 3. Margins crashed in 2020 and the median chain is back near 2019
The median margin fell from **17.9% in 2019 to 11.2% in 2020**, then recovered to **17.5% in 2025**. Chipotle is the standout (+4.9 points vs 2019); Red Robin is the weakest (−5.2 points).

![Margin trend](charts/2_margin_trend.png)

### 4. Since 2019, wages rose fastest, but chains cut labor as a share of sales
Hospitality wages are up **38%** since 2019, against **34%** for menu prices and **31%** for wholesale food. Yet labor *fell* as a share of sales at 5 of 7 chains with 2019 data, most likely because menu price increases and fewer labor hours per dollar of sales offset higher wages. The cost line that crept up instead was **occupancy & other operating costs**, a catch-all that includes items like utilities, insurance, repairs, card and delivery fees. It rose at 4 of 7.

![Cost change](charts/3_cost_change_2019_latest.png)

![Prices vs costs](charts/4_prices_vs_costs.png)

## The Excel P&L model
A generic **150-seat full-service restaurant** model with **356 live formulas**. Every number recalculates when an input changes.

| Sheet | What it does |
|---|---|
| Assumptions | Blue inputs: seats, table turns, average check, food cost %, labor hours and wages, rent, fixed and variable costs, monthly seasonality |
| PL_Monthly | 12-month P&L with a sales and profit chart |
| PL_Summary | Annual P&L with each cost line compared against the chains' 25th percentile, median and 75th percentile, key per-cover numbers, and break-even |
| Scenarios | Downside / base / upside side by side |
| Sensitivity | Restaurant margin for every combination of food cost % and average check |
| Benchmarks | The 9 chains' latest-year P&L from their 10-Ks |

**The base case** (150 seats, 1.8 turns, $32 check, 28% food cost): $3.1M sales, **$493K restaurant-level profit (15.8%)**, with every cost line inside the chains' typical range.
- **Break-even is about 201 covers a day** against 270 in the base case, a 25% margin of safety
- **The downside case** (1.5 turns, $29 check, 31% food cost, $18.50 wage) **loses $121K**. The upside case (2.1 turns, $35 check, 26% food cost) earns **$1.1M (27.8%)**
- **Every $3 on the average check adds about 4 points of margin**, roughly twice the effect of a 2-point cut in food cost

## Recommendations for restaurant operators
1. **Manage labor first.** It explains more of the margin gap than anything else. Schedule to forecast covers, cross-train staff, and track labor cost per cover alongside labor %.
2. **Judge food cost in context.** A 35% food cost can work, as Texas Roadhouse shows, if portions drive traffic and occupancy stays low. Watch prime cost (food + labor) as one number; the chains' median is about 57%.
3. **Price for the check, not just the cost.** In the model, a $3 higher average check moves margin about twice as much as a 2-point food cost cut. Upselling drinks, add-ons and desserts is the fastest lever.
4. **Watch the "other" line.** Since 2019, occupancy & other operating costs grew as a share of sales at 4 of 7 chains, more often than food (3 of 7) or labor (2 of 7). Review utilities, insurance, repairs and card and delivery fees line by line every quarter.
5. **Know your break-even covers.** Every manager should know the daily guest count that covers fixed costs; in the base model it's about 201.

## Limitations
- Public chains are large and efficient; independent restaurants usually run higher costs and lower margins.
- Companies group costs differently (for example, Darden keeps marketing out of restaurant costs, and some chains include rent in "other operating"). I mapped every chain to the same four lines, but the splits aren't perfectly identical.
- Fiscal years differ (Darden ends in May, Brinker in June, others in December or early January). Brinker and First Watch have no 2019 data in this set.
- The model's default inputs are illustrative assumptions, set near the chain medians, not data from a specific restaurant.
- Correlation isn't causation: fast casual has lower labor and higher margins partly because it's a different service model.

## How to run
```
raw/      10-K values parsed from SEC EDGAR, FRED price and wage indexes
clean/    tidy tables (P&L by chain and year, benchmarks, changes, correlations)
charts/   PNG charts
model/    Restaurant_PL_Model.xlsx
scripts/  parse_10k_income_statements.js (browser), benchmark_analysis.py, build_excel_model.py
```
`python scripts/benchmark_analysis.py` rebuilds the tables and charts; `python scripts/build_excel_model.py` rebuilds the Excel model.
