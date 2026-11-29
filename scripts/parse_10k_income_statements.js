// Parse restaurant P&L lines from SEC 10-K income statements.
// Run in the browser console on any https://www.sec.gov page (data.sec.gov allows cross-origin requests).
// Output: one row per 10-K -> ticker/period_end/restaurant_sales/food_beverage/labor/occupancy_other,
// in the units of each filing (thousands, or millions for Darden and Brinker). Saved as raw/sec_10k_restaurant_pl_raw.txt.

const CIK = { TXRH: 1289460, DRI: 940944, CAKE: 887596, BJRI: 1013488, EAT: 703351,
              CMG: 1058090, SHAK: 1620533, RRGB: 1171759, FWRG: 1789940 };

// Each company's label for restaurant sales on the income statement
const SALES = { TXRH: /^restaurant and other sales|^restaurant sales$/i, DRI: /^sales$/i, CAKE: /^revenues$/i,
                BJRI: /^revenues$/i, EAT: /^company sales$/i, CMG: /^total revenue$|^revenue$/i,
                SHAK: /^shack sales$/i, RRGB: /^restaurant revenue$/i, FWRG: /^restaurant sales$/i };
const FOOD = /^(food|cost of sales)(?!.*revenue)/i;
const LABOR = /labor/i;
// Restaurant-level occupancy and other operating lines (summed); excludes pre-opening, D&A, G&A, marketing
const OTHER = /^(rent$|other operating$|other operating costs|other operating expenses|other restaurant operating|restaurant expenses$|occupancy)/i;

const num = (s) => { s = s.replace(/[$,\s]/g, ''); const neg = /^\(/.test(s); s = s.replace(/[()]/g, '');
                     const v = parseFloat(s); return isNaN(v) ? null : (neg ? -v : v); };

async function tenKs(ticker) {
  const cik = String(CIK[ticker]).padStart(10, '0');
  const j = await (await fetch(`https://data.sec.gov/submissions/CIK${cik}.json`)).json();
  const r = j.filings.recent, out = [];
  for (let i = 0; i < r.form.length; i++) if (r.form[i] === '10-K')
    out.push({ periodEnd: r.reportDate[i],
               url: `https://www.sec.gov/Archives/edgar/data/${CIK[ticker]}/${r.accessionNumber[i].replace(/-/g, '')}/${r.primaryDocument[i]}` });
  return out;
}

async function parseIncomeStatement(ticker, url) {
  const html = await (await fetch(url)).text();
  const doc = new DOMParser().parseFromString(html, 'text/html');
  let best = null, bestScore = -1;
  for (const tb of doc.querySelectorAll('table')) {
    const txt = tb.textContent.toLowerCase();
    if (!txt.includes('labor') || txt.length > 40000) continue;
    const rows = [];
    for (const tr of tb.querySelectorAll('tr')) {
      const cells = [...tr.querySelectorAll('td,th')].map(x => x.textContent.replace(/\s+/g, ' ').trim()).filter(Boolean);
      if (cells.length < 2) continue;
      const vals = cells.slice(1).map(num).filter(x => x !== null);
      if (vals.length && /[a-z]/i.test(cells[0])) rows.push([cells[0], vals[0]]);   // first number = current fiscal year
    }
    const sales = rows.find(r => SALES[ticker].test(r[0]));
    if (!sales) continue;
    let score = 0;
    for (const w of ['food', 'labor', 'income from operations', 'operating income', 'depreciation']) if (txt.includes(w)) score++;
    if (sales[1] > 1000) score += 5;   // prefer the dollar statement over % of revenue tables
    if (score > bestScore) { bestScore = score; best = rows; }
  }
  if (!best) return null;
  const first = (re) => (best.find(r => re.test(r[0])) || [])[1];
  const other = best.filter(r => OTHER.test(r[0]) && !/total/i.test(r[0])).reduce((a, r) => a + r[1], 0);
  return { sales: first(SALES[ticker]), food: first(FOOD), labor: first(LABOR), other: Math.round(other * 10) / 10 };
}

async function run() {
  const lines = [];
  for (const t of Object.keys(CIK)) {
    const rows = [];
    for (const f of await tenKs(t)) {
      const p = await parseIncomeStatement(t, f.url);
      if (p) rows.push([t, f.periodEnd, p.sales, p.food, p.labor, p.other].join('/'));
      await new Promise(r => setTimeout(r, 150));   // stay well under SEC's request-rate limit
    }
    lines.push(rows.join(' | '));
  }
  console.log(lines.join('\n'));
}
run();
