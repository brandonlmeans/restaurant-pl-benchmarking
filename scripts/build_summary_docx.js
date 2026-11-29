// Builds the management summary as a Word document.
const fs = require('fs');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell,
  WidthType, ShadingType, BorderStyle, LevelFormat, ExternalHyperlink, AlignmentType,
} = require('docx');

const FONT = 'Calibri';
const p = (text, opts = {}) => new Paragraph({ spacing: { after: 120 }, ...opts, children: [new TextRun({ text, font: FONT, size: 22 })] });
const rich = (runs, opts = {}) => new Paragraph({ spacing: { after: 120 }, ...opts, children: runs.map(r => new TextRun({ font: FONT, size: 22, ...r })) });
const h = text => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text })] });
const link = (text, url) => new ExternalHyperlink({ link: url, children: [new TextRun({ text, style: 'Hyperlink', font: FONT, size: 22 })] });

const rows = [
  ['The typical restaurant P&L', 'Median of 9 public chains: 26% food & beverage, 33% labor, 23% occupancy & other, 17.8% restaurant margin'],
  ['The normal range', 'The middle half of chains keep 15.5% to 21.7% of sales at the restaurant level'],
  ['Labor separates winners', 'Margin is tied most to labor % (r = -0.78), then occupancy & other (r = -0.65); food cost barely matters (r = 0.23)'],
  ['Fast casual earns more', 'Chipotle and Shake Shack run labor near 25% and earn a 24% median margin vs about 16% for casual dining'],
  ['High food cost can work', 'Texas Roadhouse spends 35% on food but keeps rent and other costs at 16% and earns 15.5%'],
  ['2020 crash, then recovery', 'Median margin: 17.9% in 2019, 11.2% in 2020, back to 17.5% in 2025'],
  ['Wages rose fastest', 'Since 2019: hospitality wages +38%, menu prices +34%, wholesale food +31%'],
  ['But labor % fell at most chains', 'Labor fell as a share of sales at 5 of 7 chains; occupancy & other rose at 4 of 7'],
  ['Model: break-even', 'A 150-seat restaurant at $32 a check breaks even at about 201 covers a day vs 270 in the base case'],
  ['Model: biggest lever', 'Each $3 on the average check adds about 4 points of margin, about twice a 2-point food cost cut'],
];
const W = [3000, 6360];
const border = { style: BorderStyle.SINGLE, size: 4, color: 'BFBFBF' };
const borders = { top: border, bottom: border, left: border, right: border };
const cell = (text, w, header) => new TableCell({
  width: { size: w, type: WidthType.DXA }, borders,
  shading: header ? { type: ShadingType.CLEAR, color: 'auto', fill: '1F4E79' } : undefined,
  margins: { top: 60, bottom: 60, left: 100, right: 100 },
  children: [new Paragraph({ children: [new TextRun({ text, font: FONT, size: 20, bold: header, color: header ? 'FFFFFF' : undefined })] })],
});
const table = new Table({
  width: { size: 9360, type: WidthType.DXA }, columnWidths: W,
  rows: [new TableRow({ tableHeader: true, children: [cell('Finding', W[0], true), cell('Evidence', W[1], true)] }),
         ...rows.map(([a, b]) => new TableRow({ children: [cell(a, W[0]), cell(b, W[1])] }))],
});

const recs = [
  ['Manage labor first. ', 'It explains more of the margin gap than anything else. Schedule to forecast covers and track labor cost per cover.'],
  ['Judge food cost in context. ', 'Watch prime cost (food + labor) as one number; the chains\' median is about 57%.'],
  ['Price for the check. ', 'Upselling drinks, add-ons and desserts moves margin faster than squeezing food cost.'],
  ['Watch the "other" line. ', 'Review utilities, insurance, repairs and card and delivery fees every quarter; this line grew at 4 of 7 chains since 2019.'],
  ['Know your break-even covers. ', 'Every manager should know the daily guest count that covers fixed costs.'],
];
const doc = new Document({
  styles: {
    default: { document: { run: { font: FONT, size: 22 } } },
    paragraphStyles: [
      { id: 'Title', name: 'Title', basedOn: 'Normal', run: { font: FONT, size: 40, bold: true, color: '1F4E79' }, paragraph: { spacing: { before: 0, after: 80 }, keepNext: true } },
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: 28, bold: true, color: '1F4E79' }, paragraph: { spacing: { before: 280, after: 100 }, keepNext: true, outlineLevel: 0 } },
    ],
  },
  numbering: { config: [{ reference: 'recs', levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 360, hanging: 360 } } } }] },
                        { reference: 'links', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 360, hanging: 360 } } } }] }] },
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1080, bottom: 1080, left: 1440, right: 1440 } } },
    children: [
      new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun({ text: 'Restaurant P&L Benchmarking: What Separates Profitable Restaurants' })] }),
      rich([{ text: 'Prepared by Brandon Means · November 29, 2026', color: '595959' }], { spacing: { after: 200 } }),

      h('The short answer'),
      p('A typical restaurant keeps about 18 cents of every sales dollar after food, labor, occupancy and other restaurant costs. Labor, not food, is what separates high-margin restaurants from low-margin ones. Since 2019, wages rose faster than menu prices, but most chains still lowered labor as a share of sales while smaller "other" costs crept up.'),
      p('This summary uses 99 years of restaurant-level P&L data from the 10-K filings of 9 public chains, plus BLS price and wage data, and a live-formula Excel P&L model of a generic 150-seat restaurant.'),

      h('What the data shows'),
      table,

      h('What it means for a restaurant manager'),
      p('The P&L lines a manager controls every day, labor scheduling and the average check, move profit the most. Food cost matters, but only together with labor as prime cost. Knowing the break-even guest count turns the P&L into a number the whole team can work toward each shift.'),

      h('Recommendations'),
      ...recs.map(([b, t]) => rich([{ text: b, bold: true }, { text: t }], { numbering: { reference: 'recs', level: 0 }, spacing: { after: 80 } })),

      h('Data and method'),
      p('Restaurant sales and restaurant-level costs were parsed from each company\'s 10-K income statement on SEC EDGAR (Texas Roadhouse, Darden, Cheesecake Factory, BJ\'s, Brinker, Red Robin, First Watch, Chipotle and Shake Shack) and checked against the companies\' reported margins. Price and wage data come from BLS via FRED. Analysis in Python (pandas, matplotlib); the P&L model is built in Excel with 356 live formulas.'),
      rich([{ text: 'Limitations: ', bold: true }, { text: 'Public chains are larger and more efficient than most independent restaurants. Companies group costs a little differently. Fiscal years differ by company. The model\'s default inputs are illustrative, set near the chain medians. Correlations show what moves together, not what causes what.' }]),
      rich([{ text: 'See the work:', bold: true }], { spacing: { after: 60 } }),
      new Paragraph({ numbering: { reference: 'links', level: 0 }, children: [link('Full project, Excel model, data and code (GitHub)', 'https://github.com/brandonlmeans/restaurant-pl-benchmarking')] }),
    ],
  }],
});

Packer.toBuffer(doc).then(b => { fs.writeFileSync(process.argv[2], b); console.log('wrote', process.argv[2]); });
