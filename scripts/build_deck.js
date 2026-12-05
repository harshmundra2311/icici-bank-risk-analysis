// Builds ICICI_Bank_Risk_Analysis_Report.pptx from data.json (exported from the workbook).
// Layout and styling follow the reference equity-research report: peach title tabs,
// thin grey rules, justified commentary beside native Excel-style charts, black-header tables.
const pptxgen = require("pptxgenjs");
const path = require("path");
const fs = require("fs");
const D = JSON.parse(fs.readFileSync(path.join(__dirname, "..", "build", "data.json"), "utf8"));

const OUT = path.join(__dirname, "..", "report", "ICICI_Bank_Risk_Analysis_Report.pptx");
const A = (f) => path.join(__dirname, "..", "assets", f);
const HAS_LOGO = fs.existsSync(A("icici-logo-onwhite.png")); // logo is not distributed with the repo

// ------------------------------------------------------------------ palette & type
const OR = "ED7D31", DK = "3A3A3A", PE = "F8CBAD", GR = "A5A5A5", LG = "D9D9D9", BK = "000000";
const GREEN = "00B050", RED = "E8252A", MAROON = "8B1E2B";
const F = "Calibri";
const W = 13, H = 10, LM = 0.3, CW = 12.4;

const pres = new pptxgen();
pres.defineLayout({ name: "REPORT", width: W, height: H });
pres.layout = "REPORT";
pres.author = "Harsh Mundra";
pres.title = "ICICI Bank - Risk Profile Analysis";
pres.theme = { headFontFace: F, bodyFontFace: F };

pres.defineSlideMaster({
  title: "COVER", background: { color: "FFFFFF" },
  objects: [{ line: { x: LM, y: 9.55, w: CW, h: 0, line: { color: "7F7F7F", width: 0.75 } } }],
});
pres.defineSlideMaster({
  title: "PAGE", background: { color: "FFFFFF" },
  objects: [
    { line: { x: LM, y: 0.22, w: CW, h: 0, line: { color: "A6A6A6", width: 0.75 } } },
    { line: { x: LM, y: 9.72, w: CW, h: 0, line: { color: "A6A6A6", width: 0.75 } } },
  ],
  slideNumber: { x: 12.1, y: 9.76, w: 0.6, h: 0.22, fontFace: F, fontSize: 9, color: "7F7F7F", align: "right" },
});

// ------------------------------------------------------------------ helpers
const pct = (v, d = 2) => (typeof v !== "number" || isNaN(v) ? "n.a." : (v * 100).toFixed(d) + "%");
const inr = (v, d = 0) => Number(v).toLocaleString("en-IN", { minimumFractionDigits: d, maximumFractionDigits: d });
const lakh = (cr, d = 1) => (cr / 100000).toFixed(d);
const serialToDate = (s) => (typeof s === "number" ? new Date(Date.UTC(1899, 11, 30) + s * 864e5).toISOString().slice(0, 10) : s);
const fmtDate = (s) => { const d = new Date(serialToDate(s) + "T00:00:00Z"); return d.toLocaleDateString("en-GB", { day: "2-digit", month: "short", year: "numeric", timeZone: "UTC" }); };
const I = D.inputs, Y = D.years;
const last = (a) => a[a.length - 1];
const cagr = (a, b, n) => Math.pow(b / a, 1 / n) - 1;

function page(section) { return pres.addSlide({ masterName: "PAGE" }); }

function title(s, text) {
  const w = Math.min(0.75 + text.length * 0.158, 9.8);
  s.addImage({ path: A("title-grad.png"), x: LM, y: 0.42, w, h: 0.62 });
  s.addText(text, { x: LM + 0.14, y: 0.42, w: w - 0.14, h: 0.62, fontFace: F, fontSize: 24, bold: true, color: BK, margin: 0, valign: "middle", isTextBox: true });
}
function logo(s) { if (HAS_LOGO) s.addImage({ path: A("icici-logo-onwhite.png"), x: 10.35, y: 0.42, w: 2.35, h: 0.485 }); }
function source(s, text, y = 9.4) {
  s.addText("Source: " + text, { x: LM, y, w: 11.6, h: 0.26, fontFace: F, fontSize: 9, italic: true, color: "404040", margin: 0, isTextBox: true });
}
// paragraphs: [{h:"Heading"} | {p:"text"} | {b:"bullet text"} | {sh:"small heading"}]
function prose(s, items, x, y, w, h, size = 11.5) {
  const runs = [];
  items.forEach((it, i) => {
    const lastItem = i === items.length - 1;
    if (it.h) runs.push({ text: it.h, options: { fontSize: 17, bold: true, color: BK, breakLine: !lastItem, paraSpaceBefore: i ? 8 : 0, paraSpaceAfter: 5 } });
    else if (it.sh) runs.push({ text: it.sh, options: { fontSize: 12.5, bold: true, color: it.color || BK, breakLine: !lastItem, paraSpaceBefore: i ? 7 : 0, paraSpaceAfter: 3 } });
    else if (it.b) runs.push({ text: it.b, options: { fontSize: size, color: BK, bullet: true, breakLine: !lastItem, paraSpaceAfter: 4, align: "justify" } });
    else if (Array.isArray(it.r)) {
      it.r.forEach((r, j) => runs.push({ text: r.t, options: { fontSize: size, color: BK, bold: !!r.b, breakLine: j === it.r.length - 1 && !lastItem, paraSpaceAfter: 7, align: "justify" } }));
    } else runs.push({ text: it.p, options: { fontSize: size, color: BK, breakLine: !lastItem, paraSpaceAfter: 7, align: "justify" } });
  });
  s.addText(runs, { x, y, w, h, fontFace: F, valign: "top", margin: 0, isTextBox: true });
}
function ctitle(s, text, x, y, w) {
  s.addText(text, { x, y, w, h: 0.32, fontFace: F, fontSize: 13, bold: true, color: BK, align: "center", margin: 0, isTextBox: true });
}
const AX = {
  catAxisLabelColor: "595959", valAxisLabelColor: "595959", catAxisLabelFontSize: 10, valAxisLabelFontSize: 10,
  catAxisLabelFontFace: F, valAxisLabelFontFace: F, catAxisLineShow: true, catAxisLineColor: "BFBFBF",
  valGridLine: { style: "none" }, catGridLine: { style: "none" }, valAxisLineShow: false,
  dataLabelFontSize: 9.5, dataLabelFontFace: F, dataLabelColor: "404040",
  legendFontSize: 10, legendFontFace: F, legendColor: "404040", showTitle: false, catAxisMajorTickMark: "none", valAxisMajorTickMark: "none",
};
const opts = (o) => Object.assign({}, AX, o);

// table cell helpers
const HDR = (t, o = {}) => ({ text: t, options: Object.assign({ bold: true, color: "FFFFFF", fill: { color: "262626" }, align: "center", valign: "middle" }, o) });
const DOT = { type: "dash", pt: 0.5, color: "8C8C8C" };
const NONE = { type: "none" };
const C = (t, o = {}) => ({ text: String(t), options: Object.assign({ border: [NONE, NONE, DOT, NONE], valign: "middle" }, o) });
function table(s, rows, x, y, w, colW, fs = 10.5, rowH = 0.3) {
  s.addTable(rows, { x, y, w, colW, fontFace: F, fontSize: fs, color: BK, rowH, margin: [2, 5, 2, 5], border: NONE });
}

// ======================================================================= 1. COVER
{
  const s = pres.addSlide({ masterName: "COVER" });
  if (HAS_LOGO) s.addImage({ path: A("icici-logo-onwhite.png"), x: 3.2, y: 1.6, w: 6.6, h: 1.36 });
  s.addShape(pres.shapes.LINE, { x: 3.2, y: 3.45, w: 6.6, h: 0, line: { color: LG, width: 0.75 } });
  s.addText("Risk Profile Analysis", { x: 1, y: 5.55, w: 11, h: 0.5, fontFace: F, fontSize: 24, bold: true, color: OR, align: "center", isTextBox: true });
  s.addText("ICICI Bank Ltd.", { x: 1, y: 6.1, w: 11, h: 0.8, fontFace: F, fontSize: 40, bold: true, color: BK, align: "center", isTextBox: true });
  s.addText("Credit  |  Liquidity  |  Interest Rate  |  Market  |  Capital", { x: 1, y: 6.95, w: 11, h: 0.4, fontFace: F, fontSize: 14, color: "595959", align: "center", isTextBox: true });
  s.addText([{ text: "5" }, { text: "th", options: { superscript: true } }, { text: " December, 2026" }], { x: LM, y: 9.62, w: 4, h: 0.3, fontFace: F, fontSize: 12, color: BK, margin: 0, isTextBox: true });
  s.addText("By Harsh Mundra", { x: 8.7, y: 9.62, w: 4, h: 0.3, fontFace: F, fontSize: 12, color: BK, align: "right", margin: 0, isTextBox: true });
}

// ======================================================================= 2. CONTENTS
{
  const s = page("Contents");
  title(s, "Table of Contents"); logo(s);
  const left = [
    ["Company Overview", "03", "Introduction, Business Presence, Loan Mix"],
    ["Indian Economy Outlook", "04", "Growth, Inflation, Policy Rates"],
    ["Banking Industry Overview", "05", "System Asset Quality, Credit Growth"],
    ["Key Strengths & Key Risks", "06", ""],
    ["Risk Assessment Framework", "07", "Objective, Regulation, Methodology"],
    ["Financial Snapshot", "08", "Balance Sheet, Profitability"],
    ["Credit Risk", "09-11", "Asset Quality, NPA Movement, Sectors, Concentration"],
    ["Liquidity Risk", "12-13", "LCR, Funding, Structural Liquidity Gap"],
  ];
  const right = [
    ["Interest Rate Risk", "14", "Repricing Gap, Earnings-at-Risk, MTM"],
    ["Market Risk", "15-16", "Value-at-Risk, Expected Shortfall, Backtesting"],
    ["Capital Adequacy", "17", "CRAR, CET1, Leverage"],
    ["Stress Testing", "18-19", "Scenarios, Sensitivity, Reverse Stress Test"],
    ["Peer Benchmarking", "20", "HDFC, Axis, Kotak, SBI"],
    ["Risk Dashboard", "21", "Metrics vs Thresholds"],
    ["Risk Summary", "22", "Headroom, Watch List"],
    ["Annexures", "23-24", "Assumptions, Data Reconciliation"],
    ["Sources & Disclaimer", "25", ""],
  ];
  const col = (arr, x) => {
    let y = 1.6;
    arr.forEach(([t, p, sub]) => {
      s.addText(t, { x, y, w: 3.6, h: 0.34, fontFace: F, fontSize: 15, bold: true, color: BK, margin: 0, isTextBox: true });
      s.addText("- - - - - - - - - - - - - - - - - - - - -", { x: x + 3.45, y, w: 1.7, h: 0.34, fontFace: F, fontSize: 11, color: "7F7F7F", margin: 0, isTextBox: true, fit: "none" });
      s.addText(p, { x: x + 5.05, y, w: 0.8, h: 0.34, fontFace: F, fontSize: 15, bold: true, color: OR, margin: 0, align: "right", isTextBox: true });
      if (sub) s.addText(sub, { x, y: y + 0.32, w: 5.4, h: 0.28, fontFace: F, fontSize: 11.5, color: BK, margin: 0, isTextBox: true });
      y += sub ? 0.93 : 0.7;
    });
  };
  col(left, 0.45);
  col(right, 6.95);
  s.addShape(pres.shapes.LINE, { x: 6.5, y: 1.5, w: 0, h: 7.5, line: { color: OR, width: 3 } });
}

// ======================================================================= 3. COMPANY OVERVIEW
{
  const s = page("Overview");
  title(s, "Company Overview");
  const adv = last(I.advances), dep = last(I.deposits), ta = last(I.total_assets);
  const px = last(D.prices); const shares = 1432.23 / 2; // Rs crore capital / Rs 2 face value = crore shares
  const mcap = px[1] * shares; // Rs crore
  prose(s, [
    { h: "Introduction" },
    { p: `ICICI Bank Limited was incorporated in 1994 and is headquartered in Mumbai (registered office: Vadodara). It is India's second-largest private sector bank, listed on the NSE and BSE with American Depositary Receipts on the NYSE, and is designated by the Reserve Bank of India as a Domestic Systemically Important Bank (D-SIB). At 31 March 2026 the bank had, on a standalone basis, total assets of Rs ${lakh(ta)} lakh crore, deposits of Rs ${lakh(dep)} lakh crore and net advances of Rs ${lakh(adv)} lakh crore.` },
    { h: "Business Presence" },
    { p: `The bank operates 7,511 branches and 12,087 ATMs & cash recycling machines (March 2026), having added 528 branches in FY2026, with over 1.1 lakh employees. The franchise is predominantly domestic: overseas branches account for only 2.7% of net advances. Deposits make up 93.5% of the bank's funding (deposits plus borrowings), giving a granular, retail-led liability base.` },
    { h: "Group and Scope of this Report" },
    { p: `The ICICI group includes ICICI Prudential Life Insurance, ICICI Lombard General Insurance, ICICI Prudential AMC, ICICI Securities and ICICI Home Finance. This report analyses the bank on a standalone basis because Basel III capital, liquidity and asset-classification norms of the RBI apply at that level. At a share price of Rs ${inr(px[1])} (${fmtDate(px[0])}) the bank's market capitalisation was about Rs ${lakh(mcap)} lakh crore.` },
  ], LM, 1.35, 6.55, 5.3);
  const kf = [
    [HDR("Key figures (Rs crore)", { align: "left" }), HDR("FY2025"), HDR("FY2026"), HDR("Growth")],
    ...[["Deposits", I.deposits], ["Net advances", I.advances], ["Total assets", I.total_assets], ["Net interest income", I.nii], ["Profit after tax", I.pat], ["Net worth", I.net_worth]]
      .map(([l, a]) => [C(l), C(inr(a[3]), { align: "right" }), C(inr(a[4]), { align: "right" }), C(pct(a[4] / a[3] - 1, 1), { align: "right" })]),
  ];
  table(s, kf, LM, 6.0, 6.55, [2.6, 1.35, 1.35, 1.25], 10.5, 0.3);
  // loan mix donut
  const lm = D.loan_mix; const tot = lm.fy26.reduce((a, b) => a + b, 0);
  ctitle(s, "Loan Mix - Net Advances, March 2026", 7.15, 1.3, 5.55);
  s.addChart(pres.charts.DOUGHNUT, [{ name: "FY26", labels: lm.labels, values: lm.fy26.map((v) => v / tot) }], opts({
    x: 7.15, y: 1.6, w: 5.55, h: 3.6, holeSize: 55, chartColors: [OR, DK, GR, PE, LG],
    showPercent: true, showValue: false, showLegend: true, legendPos: "b", dataLabelColor: "FFFFFF", dataLabelFontSize: 10, dataLabelFontBold: true,
  }));
  // stock performance
  ctitle(s, "Stock Performance (Rs, adjusted close)", 7.15, 5.45, 5.55);
  const pr = D.prices.filter((_, i) => i % 3 === 0 || i === D.prices.length - 1);
  s.addChart(pres.charts.LINE, [{ name: "ICICI Bank", labels: pr.map((p) => { const d = new Date(p[0]); return d.toLocaleDateString("en-GB", { month: "short", year: "2-digit" }); }), values: pr.map((p) => p[1]) }], opts({
    x: 7.15, y: 5.75, w: 5.55, h: 3.5, chartColors: [OR], lineSize: 1.5, lineDataSymbol: "none", showLegend: false,
    valAxisLabelFormatCode: "#,##0", catAxisLabelFrequency: 42, valAxisMinVal: 800, catAxisLabelRotate: 0,
  }));
  source(s, "ICICI Bank Annual Report 2025-26 (MD&A p.128-129), Q4 FY2026 press release, Yahoo Finance; share count = paid-up capital / Rs 2 face value at 31-Mar-2026");
}

// ======================================================================= 4. INDIAN ECONOMY
{
  const s = page("Macro");
  title(s, "Indian Economy");
  const M = D.macro;
  ctitle(s, "India Real GDP Growth (%)", LM, 1.3, 5.9);
  s.addChart(pres.charts.BAR, [{ name: "Real GDP growth", labels: M.gdp.years, values: M.gdp.growth }], opts({
    x: LM, y: 1.6, w: 5.9, h: 3.55, barDir: "col", chartColors: [OR], showValue: true, dataLabelPosition: "outEnd",
    dataLabelFormatCode: '0.0"%"', valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 9, showLegend: false, barGapWidthPct: 90,
  }));
  ctitle(s, "RBI Policy Repo Rate (%)", LM, 5.4, 5.9);
  s.addChart(pres.charts.LINE, [{ name: "Repo rate", labels: M.repo.dates, values: M.repo.rate }], opts({
    x: LM, y: 5.7, w: 5.9, h: 3.55, chartColors: [DK], lineSize: 2.25, lineDataSymbol: "circle", lineDataSymbolSize: 7,
    showValue: true, dataLabelPosition: "t", dataLabelFormatCode: "0.00", valAxisMinVal: 4.5, valAxisMaxVal: 7, valAxisHidden: true, showLegend: false,
  }));
  prose(s, [
    { h: "Overview" },
    { p: `India's real GDP grew 7.8% in FY2026 (MoSPI revised estimate, September 2026; first estimate 7.7%), up from 7.2% in FY2025 and the fastest pace in two years. Growth was supported by cuts in income tax and GST that revived consumption, continued public investment, and policy easing by the RBI, which together offset the impact of higher global tariffs and an energy-supply shock late in the year.` },
    { p: `Inflation fell sharply. Headline CPI touched an all-time low in October 2025 on food-price deflation, and the RBI's estimate for FY2026 is about ${M.cpi_fy26}%. With inflation well below the 4% target, the Monetary Policy Committee cut the repo rate by a cumulative 100 bps during FY2026 (25 bps in April 2025, 50 bps in June 2025 and 25 bps in December 2025) to 5.25%, and kept it unchanged in April 2026.` },
    { h: "Implications for Banks" },
    { b: "Credit demand: strong nominal growth and lower borrowing costs support loan growth and borrowers' repayment capacity - a benign backdrop for asset quality." },
    { b: "Margins: loans linked to the external benchmark (repo) reprice immediately, while term deposits reprice only at maturity, so rate cuts compress net interest margins with a lag." },
    { b: "Treasury: falling yields raise the value of fixed-rate bond holdings, cushioning earnings in the near term, but the opposite risk applies when the rate cycle turns." },
    { b: "Watch-points: external shocks (tariffs, oil prices) and a reversal of the rate cycle would test unsecured retail and small-business borrowers first." },
  ], 6.6, 1.35, 6.1, 6.0);
  const mt = [
    [HDR("Indicator", { align: "left" }), HDR("FY2025"), HDR("FY2026")],
    [C("Real GDP growth"), C("7.2%", { align: "right" }), C("7.8%", { align: "right" })],
    [C("Repo rate (year-end)"), C("6.25%", { align: "right" }), C("5.25%", { align: "right" })],
    [C("Non-food bank credit growth (March)"), C("10.9%", { align: "right" }), C("15.9%", { align: "right" })],
    [C("SCB gross NPA ratio (March)"), C("2.3%", { align: "right" }), C("1.8%", { align: "right" })],
  ];
  table(s, mt, 6.6, 7.55, 6.1, [3.5, 1.3, 1.3], 10.5, 0.3);
  source(s, "MoSPI / PIB national accounts (Jun & Sep 2026), RBI Monetary Policy Statements and Annual Report 2025-26, ICICI Bank Annual Report 2025-26 (Chairman's message)");
}

// ======================================================================= 5. BANKING INDUSTRY
{
  const s = page("Macro");
  title(s, "Banking Industry Overview");
  const M = D.macro;
  prose(s, [
    { p: `Indian scheduled commercial banks (SCBs) entered FY2027 with their strongest balance sheets in decades. According to the RBI's Financial Stability Report (June 2026), the gross NPA ratio of SCBs fell to ${M.scb_gnpa.gnpa[2]}% at March 2026 from ${M.scb_gnpa.gnpa[1]}% a year earlier and ${M.scb_gnpa.gnpa[0]}% in March 2024, while the capital adequacy ratio (CRAR) and CET1 ratio reached multi-decadal highs of ${M.scb_crar}% and ${M.scb_cet1}% respectively.` },
    { p: `Credit growth re-accelerated: non-food bank credit grew ${M.nonfood_credit.growth[1]}% year-on-year in March 2026 against ${M.nonfood_credit.growth[0]}% a year earlier, led by personal loans (16.2%), particularly vehicle loans and loans against gold jewellery.` },
    { p: `Agriculture remains the weakest segment of the system, with a gross NPA ratio of ${M.scb_agri_gnpa}% and 37.2% of all SCB gross NPAs. The RBI's macro stress test projects the system GNPA ratio at ${M.fsr_base_2028}% by March 2028 in the baseline, rising to ${M.fsr_adv1}% and ${M.fsr_adv2}% under two adverse scenarios.` },
    { h: "ICICI Bank versus the System" },
    { b: `Asset quality: ICICI's GNPA ratio of ${pct(last(I.gnpa_r))} is below the system's ${M.scb_gnpa.gnpa[2]}%, and its agriculture GNPA of ${pct(D.sectors[0].g26)} is below the system's ${M.scb_agri_gnpa}%.` },
    { b: `Capital: ICICI's CET1 ratio of ${pct(last(I.cet1))} is about ${((last(I.cet1) * 100) - M.scb_cet1).toFixed(1)} pp above the system average; total CRAR of ${pct(last(I.crar))} is marginally below it because ICICI holds little Tier-2 capital.` },
    { b: `Growth: ICICI's advances grew ${pct(last(D.funding.adv_g), 1)} in FY2026, in line with system credit growth - the bank is not out-growing the market to gain share.` },
    { b: `Stress calibration: the severe scenario in this report (+4% of advances turning bad, taking ICICI's GNPA to about 5.4%) is comparable to the RBI's most adverse system scenario of ${M.fsr_adv2}%.` },
  ], LM, 1.35, 6.4, 5.4);
  ctitle(s, "System GNPA Stress Projections vs This Report's Severe Case (%)", LM, 6.45, 6.4);
  const pl = ["SCBs Mar-26 (actual)", "RBI baseline Mar-28", "RBI adverse 1", "RBI adverse 2", "ICICI severe (this report)"];
  s.addChart(pres.charts.BAR, [{ name: "GNPA ratio", labels: pl, values: [M.scb_gnpa.gnpa[2], M.fsr_base_2028, M.fsr_adv1, M.fsr_adv2, +((D.npa_move.gnpa_adv[1] + 0.04) * 100).toFixed(2)] }],
    opts({ x: LM, y: 6.75, w: 6.4, h: 2.55, barDir: "col", chartColors: [DK, DK, DK, DK, OR], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0",
      valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 6.5, showLegend: false, barGapWidthPct: 60, catAxisLabelFontSize: 9 }));
  ctitle(s, "Gross NPA Ratio: ICICI Bank vs All SCBs (%)", 7.0, 1.3, 5.7);
  const ic = [I.gnpa_r[2], I.gnpa_r[3], I.gnpa_r[4]].map((v) => +(v * 100).toFixed(2));
  s.addChart(pres.charts.BAR, [
    { name: "All SCBs", labels: M.scb_gnpa.labels, values: M.scb_gnpa.gnpa },
    { name: "ICICI Bank", labels: M.scb_gnpa.labels, values: ic },
  ], opts({ x: 7.0, y: 1.6, w: 5.7, h: 3.55, barDir: "col", barGrouping: "clustered", chartColors: [DK, OR], showValue: true,
    dataLabelPosition: "outEnd", dataLabelFormatCode: "0.00", valAxisHidden: true, valAxisMinVal: 0, showLegend: true, legendPos: "b", barGapWidthPct: 70 }));
  ctitle(s, "Key Ratios, March 2026: ICICI Bank vs All SCBs (%)", 7.0, 5.4, 5.7);
  const cats = ["Credit growth", "CRAR", "CET1", "Agri GNPA"];
  s.addChart(pres.charts.BAR, [
    { name: "All SCBs", labels: cats, values: [M.nonfood_credit.growth[1], M.scb_crar, M.scb_cet1, M.scb_agri_gnpa] },
    { name: "ICICI Bank", labels: cats, values: [last(D.funding.adv_g) * 100, last(I.crar) * 100, last(I.cet1) * 100, D.sectors[0].g26 * 100].map((v) => +v.toFixed(2)) },
  ], opts({ x: 7.0, y: 5.7, w: 5.7, h: 3.55, barDir: "col", barGrouping: "clustered", chartColors: [DK, OR], showValue: true,
    dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0", valAxisHidden: true, valAxisMinVal: 0, showLegend: true, legendPos: "b", barGapWidthPct: 70 }));
  source(s, "RBI Financial Stability Report (June 2026), RBI sectoral deployment of bank credit (March 2026), ICICI Bank Annual Report 2025-26; system credit growth = non-food credit, ICICI = net advances");
}

// ======================================================================= 6. STRENGTHS & RISKS
{
  const s = page("Overview");
  title(s, "Key Strengths & Key Risks");
  s.addText("Key Strengths", { x: LM, y: 1.3, w: 6.0, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: BK, align: "center", isTextBox: true });
  s.addText("Key Risks", { x: 6.7, y: 1.3, w: 6.0, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: BK, align: "center", isTextBox: true });
  s.addShape(pres.shapes.LINE, { x: LM, y: 1.75, w: CW, h: 0, line: { color: BK, width: 0.75 } });
  const cap = D.stress_base;
  prose(s, [
    { sh: "Strong, High-Quality Capital", color: GREEN },
    { p: `CET1 ratio of ${pct(cap.cet1_r)} is ${((cap.cet1_r - 0.082) * 100).toFixed(2)} pp above the 8.20% regulatory minimum (including conservation buffer and D-SIB surcharge). Tier-1 capital is entirely common equity - the bank has no Additional Tier-1 bonds - and the leverage ratio is ${pct(D.capital.lev[1])}.` },
    { sh: "Large Liquidity Buffer", color: GREEN },
    { p: `The liquidity coverage ratio averaged ${pct(last(D.lcr.lcr), 1)} in Q4 FY2026, a surplus of about Rs ${inr(last(D.lcr.surplus))} crore of high-quality liquid assets over the 100% requirement. Deposits are ${pct(last(D.funding.dep_share), 1)} of deposits-plus-borrowings, and the top 20 depositors hold only 3.6% of deposits.` },
    { sh: "Clean Balance Sheet with Prudent Buffers", color: GREEN },
    { p: `Net NPAs are just ${pct(last(I.nnpa_r))} of net customer assets. On top of specific provisions, the bank holds an unallocated contingency provision of Rs 13,100 crore (${pct(13100 / last(I.advances))} of advances) built up in FY2022-23.` },
    { sh: "Granular, Diversified Loan Book", color: GREEN },
    { p: `Retail loans are ${pct(D.loan_mix.fy26[0] / D.loan_mix.fy26.reduce((a, b) => a + b, 0), 1)} of net advances. Exposure to the 20 largest borrowers is ${pct(D.conc.top20[1])} of total exposure, and all top-20 non-bank borrowers are rated A- or above internally.` },
  ], LM, 1.95, 6.0, 5.6, 11.5);
  prose(s, [
    { sh: "Declining Provision Coverage", color: RED },
    { p: `The provision coverage ratio has fallen from ${pct(I.pcr[1], 1)} in FY2023 to ${pct(last(I.pcr), 1)}, and credit cost has edged up from its FY2024 low of ${pct(D.credit.ccost[2])} to ${pct(last(D.credit.ccost))}. A smaller cushion means a future rise in bad loans would flow faster into profit and capital.` },
    { sh: "Agriculture Book and Regulatory Finding", color: RED },
    { p: `Priority-sector agriculture carries the highest gross NPA ratio (${pct(D.sectors[0].g26)}, rising). In FY2026 the RBI directed an additional standard asset provision of Rs 1,283 crore after finding agricultural loans not fully compliant with priority-sector classification rules - a compliance and conduct risk signal.` },
    { sh: "Weakening Funding Mix", color: RED },
    { p: `The average CASA ratio has slipped from ${pct(I.casa[1], 1)} (Q4 FY2023) to ${pct(last(I.casa), 1)}, and in FY2026 advances grew ${pct(last(D.funding.adv_g), 1)} against deposit growth of ${pct(last(D.funding.dep_g), 1)}, pushing the loan-to-deposit ratio up to ${pct(last(D.funding.ldr), 1)}.` },
    { sh: "Margin Pressure and Group Concentration", color: RED },
    { p: `The 100 bps repo-rate cut cycle reprices repo-linked loans faster than deposits; the NIM has so far held at 4.32%. Exposure to the top 10 borrower groups rose to ${pct(D.conc.top10grp[1], 1)} of total exposure from ${pct(D.conc.top10grp[0], 1)}.` },
  ], 6.7, 1.95, 6.0, 5.6, 11.5);
  s.addShape(pres.shapes.LINE, { x: LM, y: 7.55, w: CW, h: 0, line: { color: LG, width: 0.75 } });
  const stats = [
    [pct(cap.cet1_r), "CET1 ratio (min. 8.20%)", GREEN], [pct(last(D.lcr.lcr), 1), "Liquidity coverage ratio", GREEN], [pct(last(I.nnpa_r)), "Net NPA ratio", GREEN],
    [(((last(I.pcr) - I.pcr[1]) * 100).toFixed(1)) + " pp", "Change in PCR since FY2023", RED], [(((last(I.casa) - I.casa[1]) * 100).toFixed(1)) + " pp", "Change in CASA ratio since FY2023", RED], ["Rs 1,283 cr", "RBI-directed agri provision", RED],
  ];
  stats.forEach(([v, l, c], i) => {
    const x = LM + i * (CW / 6);
    s.addText(v, { x, y: 7.75, w: CW / 6, h: 0.6, fontFace: F, fontSize: 26, bold: true, color: c, align: "center", margin: 0, isTextBox: true });
    s.addText(l, { x, y: 8.38, w: CW / 6, h: 0.5, fontFace: F, fontSize: 11, color: "404040", align: "center", valign: "top", margin: 0, isTextBox: true });
  });
  source(s, "ICICI Bank Annual Report 2025-26, Q4 FY2026 press release; analyst calculations in the accompanying Excel workbook");
}

// ======================================================================= 7. FRAMEWORK
{
  const s = page("Framework");
  title(s, "Risk Assessment Framework");
  prose(s, [
    { sh: "Objective" },
    { p: "To assess ICICI Bank's resilience across the five principal banking risks - credit, liquidity, interest rate, market and capital - using only publicly disclosed information, and to report each risk metric against a regulatory or documented internal threshold, as a bank's risk reporting function would in a monthly risk pack." },
    { sh: "Scope and Data" },
    { p: "Standalone ICICI Bank Limited, five financial years (FY2022 to FY2026), balance sheet date 31 March 2026. Financial data come from the bank's audited results, press releases and the Annual Report 2025-26 (Schedule 18 notes for capital, liquidity, maturity pattern, NPA movement and sector exposures). Market data are daily prices to 4 December 2026." },
    { sh: "Regulatory Framework" },
    { p: "Basel III as implemented by the RBI. Minimum requirements for ICICI Bank as a D-SIB: total CRAR 11.70%, Tier-1 9.70% and CET1 8.20%, each including the 2.50% capital conservation buffer and the 0.20% D-SIB surcharge; liquidity coverage ratio of 100%; and RBI tolerance limits on net cumulative negative liquidity mismatches of 5%, 10%, 15% and 20% of cumulative outflows in the next-day, 2-7, 8-14 and 15-28 day buckets." },
    { sh: "Data Validation" },
    { p: `Every key figure is cross-checked against a second, independent disclosure or recomputed from its components (for example, CET1 ratio = CET1 capital / risk-weighted assets). ${D.recon.ok} of ${D.recon.n} reconciliation checks pass, and every residual difference is explained (see Annexure).` },
  ], LM, 1.35, 6.0, 5.6);
  prose(s, [
    { sh: "Approach by Risk Type" },
    { r: [{ t: "Credit risk: ", b: true }, { t: "trend in gross and net NPAs, provision coverage, credit cost, the NPA roll-forward (slippage, recoveries, upgrades, write-offs), sector-wise NPA ratios and single-name and group concentration." }] },
    { r: [{ t: "Liquidity risk: ", b: true }, { t: "quarterly LCR, loan-to-deposit ratio, CASA mix, depositor concentration and a structural liquidity gap built from the bank's maturity profile, tested against RBI tolerance limits." }] },
    { r: [{ t: "Interest rate risk: ", b: true }, { t: "one-year repricing gap and earnings-at-risk for a 100 bp parallel shift; mark-to-market sensitivity of the fair-valued (AFS and FVTPL) investment book using modified duration." }] },
    { r: [{ t: "Market risk: ", b: true }, { t: "1-day Value-at-Risk at 95% and 99% (historical simulation and variance-covariance) and Expected Shortfall at 97.5% on a Rs 1 crore position in ICICI Bank shares over 250 trading days, validated with a 250-day backtest, the Kupiec proportion-of-failures test and the Basel traffic-light approach." }] },
    { r: [{ t: "Capital and stress testing: ", b: true }, { t: "four scenarios combining credit losses and a bond-yield shock, a sensitivity grid of stressed CET1 against loss severity, and a reverse stress test that solves for the loss that would breach the regulatory minimum." }] },
    { sh: "Thresholds" },
    { p: "Where a regulatory limit exists it is used directly. Elsewhere, Green / Amber / Red thresholds are set by the analyst and documented with their rationale in the workbook's Assumptions sheet, so that every rating can be traced and challenged." },
  ], 6.7, 1.35, 6.0, 5.4);
  const map = [
    [HDR("Risk", { align: "left" }), HDR("Key metrics", { align: "left" }), HDR("Threshold source", { align: "left" }), HDR("Pages")],
    [C("Credit", { bold: true }), C("GNPA / NNPA, PCR, slippage, credit cost, sector NPAs, concentration"), C("Analyst-set; RBI 70% PCR benchmark"), C("9-11", { align: "center" })],
    [C("Liquidity", { bold: true }), C("LCR, loan-to-deposit, CASA, structural liquidity gap"), C("RBI: LCR 100%; gap tolerances 5-20%"), C("12-13", { align: "center" })],
    [C("Interest rate", { bold: true }), C("Repricing gap, earnings-at-risk, MTM on AFS/FVTPL"), C("Analyst-set (% of NII, % of CET1)"), C("14", { align: "center" })],
    [C("Market", { bold: true }), C("Historical & parametric VaR, Expected Shortfall, backtest"), C("Basel: 99% VaR, traffic-light zones"), C("15-16", { align: "center" })],
    [C("Capital", { bold: true }), C("CET1, CRAR, leverage, stress and reverse stress tests"), C("RBI: CET1 8.20%, CRAR 11.70%"), C("17-19", { align: "center" })],
  ];
  ctitle(s, "Risk Coverage Map", LM, 7.0, CW);
  table(s, map, LM, 7.35, CW, [1.7, 5.4, 4.3, 1.0], 10.5, 0.3);
  source(s, "ICICI Bank Annual Report 2025-26 (Schedule 18, note 3), RBI Liquidity Risk Management guidelines (7 November 2012), Basel Committee on Banking Supervision");
}

// ======================================================================= 8. FINANCIAL SNAPSHOT
{
  const s = page("Financials");
  title(s, "Financial Snapshot");
  const dc = cagr(I.deposits[0], last(I.deposits), 4), ac = cagr(I.advances[0], last(I.advances), 4);
  const pc = cagr(I.pat[0], last(I.pat), 4), nc = cagr(I.nii[0], last(I.nii), 4);
  prose(s, [
    { h: "Balance Sheet Growth" },
    { p: `Over FY2022-26 net advances compounded at ${pct(ac, 1)} a year against ${pct(dc, 1)} for deposits, taking the loan-to-deposit ratio from ${pct(D.funding.ldr[0], 1)} to ${pct(last(D.funding.ldr), 1)}. Lending has been funded comfortably, but the gap between loan and deposit growth is a trend to monitor, particularly as the share of low-cost CASA deposits has declined.` },
    { h: "Profitability" },
    { p: `Net interest income grew at ${pct(nc, 1)} a year and profit after tax at ${pct(pc, 1)}, as credit costs fell from ${pct(D.credit.ccost[0])} of average advances in FY2022 to ${pct(D.credit.ccost[2])} in FY2024. The net interest margin peaked at ${pct(I.nim[2])} in FY2024 and stabilised at ${pct(last(I.nim))} in FY2025-26 as deposit costs caught up with loan yields.` },
    { p: `Return on equity has eased from a peak of ${pct(I.roe[2], 1)} in FY2024 to ${pct(last(I.roe), 1)} in FY2026. This reflects the bank's growing equity base (net worth up from Rs ${lakh(I.net_worth[0], 2)} lakh crore to Rs ${lakh(last(I.net_worth), 2)} lakh crore) rather than weaker earnings - strong capital generation is itself a risk buffer, as later sections show.` },
    { h: "Why it Matters for Risk" },
    { p: "Earnings are the first line of defence against losses. With FY2026 core operating profit of Rs 70,401 crore, the bank generates roughly 13 times its annual provisions (Rs 5,380 crore), which is why moderate credit stress is absorbed by profits long before it touches capital." },
  ], LM, 1.35, 6.2, 5.9);
  const yr = ["FY22", "FY23", "FY24", "FY25", "FY26"];
  const ft = [
    [HDR("Rs crore", { align: "left" }), ...yr.map((y) => HDR(y))],
    [C("Net interest income"), ...I.nii.map((v) => C(inr(v), { align: "right" }))],
    [C("Core operating profit"), ...I.cop.map((v) => C(inr(v), { align: "right" }))],
    [C("Provisions"), ...I.prov.map((v) => C(inr(v), { align: "right" }))],
    [C("Profit after tax", { bold: true }), ...I.pat.map((v) => C(inr(v), { align: "right", bold: true }))],
    [C("Net interest margin"), ...I.nim.map((v) => C(pct(v), { align: "right" }))],
  ];
  table(s, ft, LM, 7.35, 6.2, [1.95, 0.85, 0.85, 0.85, 0.85, 0.85], 10, 0.3);
  ctitle(s, "Deposits & Net Advances (Rs lakh crore) and LDR", 6.8, 1.3, 5.9);
  s.addChart([
    { type: pres.charts.BAR, data: [
      { name: "Deposits", labels: Y, values: I.deposits.map((v) => +(v / 1e5).toFixed(2)) },
      { name: "Net advances", labels: Y, values: I.advances.map((v) => +(v / 1e5).toFixed(2)) }],
      options: { barGrouping: "clustered", chartColors: [DK, OR], barGapWidthPct: 60 } },
    { type: pres.charts.LINE, data: [{ name: "Loan-to-deposit ratio (RHS)", labels: Y, values: D.funding.ldr }],
      options: { chartColors: [GR], lineSize: 2, lineDataSymbol: "circle", lineDataSymbolSize: 6, secondaryValAxis: true, secondaryCatAxis: true } },
  ], opts({ x: 6.8, y: 1.6, w: 5.9, h: 3.6, showLegend: true, legendPos: "b",
    valAxes: [{ showValAxisTitle: false, valAxisMinVal: 0, valAxisLabelFormatCode: "0.0", valGridLine: { style: "none" } },
              { showValAxisTitle: false, valAxisMinVal: 0.6, valAxisMaxVal: 0.95, valAxisLabelFormatCode: "0%", valGridLine: { style: "none" } }],
    catAxes: [{ catAxisTitle: "" }, { catAxisHidden: true }] }));
  ctitle(s, "Profit After Tax (Rs crore) and Return on Equity", 6.8, 5.45, 5.9);
  s.addChart([
    { type: pres.charts.BAR, data: [{ name: "Profit after tax", labels: Y, values: I.pat }],
      options: { chartColors: [OR], barGapWidthPct: 70 } },
    { type: pres.charts.LINE, data: [{ name: "Return on equity (RHS)", labels: Y, values: I.roe }],
      options: { chartColors: [DK], lineSize: 2, lineDataSymbol: "circle", lineDataSymbolSize: 6, secondaryValAxis: true, secondaryCatAxis: true } },
  ], opts({ x: 6.8, y: 5.75, w: 5.9, h: 3.5, showLegend: true, legendPos: "b",
    valAxes: [{ valAxisMinVal: 0, valAxisLabelFormatCode: "#,##0", valGridLine: { style: "none" } },
              { valAxisMinVal: 0.10, valAxisMaxVal: 0.20, valAxisLabelFormatCode: "0%", valGridLine: { style: "none" } }],
    catAxes: [{ catAxisTitle: "" }, { catAxisHidden: true }] }));
  source(s, "ICICI Bank Q4 press releases FY2023-FY2026, Annual Report 2025-26 (ten-year key indicators, p.135); CAGR and ratios are analyst calculations");
}

// ======================================================================= 9. CREDIT: ASSET QUALITY
{
  const s = page("Credit Risk");
  title(s, "Credit Risk - Asset Quality");
  const advG = last(I.advances) / I.advances[0] - 1, gnG = last(I.gnpa) / I.gnpa[0] - 1;
  ctitle(s, "Gross NPAs (Rs crore) and Gross NPA Ratio", LM, 1.3, 6.0);
  s.addChart([
    { type: pres.charts.BAR, data: [{ name: "Gross NPAs", labels: Y, values: I.gnpa.map((v) => Math.round(v)) }], options: { chartColors: [OR], barGapWidthPct: 70 } },
    { type: pres.charts.LINE, data: [{ name: "Gross NPA ratio (RHS)", labels: Y, values: I.gnpa_r }],
      options: { chartColors: [DK], lineSize: 2, lineDataSymbol: "circle", lineDataSymbolSize: 6, secondaryValAxis: true, secondaryCatAxis: true } },
  ], opts({ x: LM, y: 1.6, w: 6.0, h: 3.6, showLegend: true, legendPos: "b",
    valAxes: [{ valAxisMinVal: 0, valAxisLabelFormatCode: "#,##0" }, { valAxisMinVal: 0, valAxisMaxVal: 0.04, valAxisLabelFormatCode: "0.0%" }],
    catAxes: [{ catAxisTitle: "" }, { catAxisHidden: true }] }));
  ctitle(s, "Net NPA Ratio and Provision Coverage Ratio", LM, 5.45, 6.0);
  s.addChart([
    { type: pres.charts.BAR, data: [{ name: "Net NPA ratio", labels: Y, values: I.nnpa_r }], options: { chartColors: [GR], barGapWidthPct: 70 } },
    { type: pres.charts.LINE, data: [{ name: "Provision coverage ratio (RHS)", labels: Y, values: I.pcr }],
      options: { chartColors: [OR], lineSize: 2, lineDataSymbol: "circle", lineDataSymbolSize: 6, secondaryValAxis: true, secondaryCatAxis: true } },
  ], opts({ x: LM, y: 5.75, w: 6.0, h: 3.5, showLegend: true, legendPos: "b",
    valAxes: [{ valAxisMinVal: 0, valAxisMaxVal: 0.01, valAxisLabelFormatCode: "0.0%" }, { valAxisMinVal: 0.6, valAxisMaxVal: 0.9, valAxisLabelFormatCode: "0%" }],
    catAxes: [{ catAxisTitle: "" }, { catAxisHidden: true }] }));
  prose(s, [
    { h: "Asset Quality Trend" },
    { p: `Gross NPAs have fallen ${pct(-gnG, 0)} in absolute terms, from Rs ${inr(I.gnpa[0])} crore in FY2022 to Rs ${inr(last(I.gnpa))} crore in FY2026, while net advances grew ${pct(advG, 0)}. The gross NPA ratio consequently more than halved from ${pct(I.gnpa_r[0])} to ${pct(last(I.gnpa_r))}, and the net NPA ratio fell from ${pct(I.nnpa_r[0])} to ${pct(last(I.nnpa_r))} - unprovided bad loans of just Rs ${inr(last(I.nnpa))} crore against a net worth of Rs ${lakh(last(I.net_worth), 2)} lakh crore.` },
    { h: "Provision Coverage" },
    { p: `The provision coverage ratio (PCR) declined from ${pct(I.pcr[1], 1)} in FY2023 to ${pct(last(I.pcr), 1)} in FY2026. It remains above the 70% benchmark the RBI originally set in 2009-10, but the trend matters: newer NPAs are carried with lower provisions, so a rise in slippages would hit earnings harder than in the past. The Rs 13,100 crore contingency provision (not counted in PCR) partly offsets this.` },
    { h: "Early-Warning Pipeline" },
    { p: `The watch-list of performing corporate borrowers rated BB and below is Rs ${inr(last(I.bb))} crore (${pct(last(D.credit.bb_pct))} of advances), and loans under resolution have fallen to Rs ${inr(last(I.restr))} crore. Both are small relative to the loan book, indicating limited near-term pressure from the corporate portfolio.` },
    { p: `Basis note: headline ratios use 'customer assets' (advances plus credit substitutes); on a loans-only basis FY2026 GNPA and NNPA are ${pct(D.npa_move.gnpa_adv[1])} and 0.35%, the basis on which the reported PCR reconciles.` },
  ], 6.75, 1.35, 5.95, 6.3, 11.2);
  const aq = [
    [HDR("Rs crore", { align: "left" }), ...["FY22", "FY23", "FY24", "FY25", "FY26"].map((y) => HDR(y))],
    [C("Gross NPAs"), ...I.gnpa.map((v) => C(inr(v), { align: "right" }))],
    [C("Net NPAs"), ...I.nnpa.map((v) => C(inr(v), { align: "right" }))],
    [C("BB & below book"), ...I.bb.map((v) => C(v == null ? "n.a." : inr(v), { align: "right" }))],
    [C("Under resolution"), ...I.restr.map((v) => C(v == null ? "n.a." : inr(v), { align: "right" }))],
  ];
  table(s, aq, 6.75, 6.15, 5.95, [1.7, 0.85, 0.85, 0.85, 0.85, 0.85], 10, 0.29);
  source(s, "ICICI Bank Q4 press releases FY2023-FY2026, audited results Q4 FY2026, Annual Report 2025-26 (p.4-5, p.198-199); FY22 net NPAs derived from the FY23 release");
}

// ======================================================================= 10. CREDIT: NPA MOVEMENT (waterfall)
{
  const s = page("Credit Risk");
  title(s, "Credit Risk - NPA Movement & Credit Cost");
  const m = D.npa_move; const c = (a) => a[1] / 10; // FY26, Rs crore
  const steps = [
    { l: "Opening GNPA\n(Mar-25)", v: c(m.open), t: "total" },
    { l: "Fresh slippages", v: c(m.add), t: "up" },
    { l: "Upgrades", v: c(m.upg), t: "down" },
    { l: "Recoveries", v: c(m.rec), t: "down" },
    { l: "Write-offs", v: c(m.two) + c(m.wo), t: "down" },
    { l: "Closing GNPA\n(Mar-26)", v: c(m.close), t: "total" },
  ];
  ctitle(s, "Gross NPA Movement FY2026 - Advances Basis (Rs crore)", LM, 1.3, 7.2);
  // waterfall drawn with shapes (Excel-style): plot area
  const px0 = 0.75, py0 = 1.8, pw = 6.6, ph = 3.2, maxV = 45000;
  const yOf = (v) => py0 + ph - (v / maxV) * ph;
  s.addShape(pres.shapes.LINE, { x: px0, y: py0 + ph, w: pw, h: 0, line: { color: "BFBFBF", width: 0.75 } });
  let run = 0; const bw = pw / steps.length * 0.62;
  steps.forEach((st, i) => {
    const cx = px0 + (i + 0.5) * pw / steps.length;
    let top, bot, color;
    if (st.t === "total") { run = st.v; top = st.v; bot = 0; color = DK; }
    else if (st.t === "up") { bot = run; top = run + st.v; run = top; color = OR; }
    else { top = run; bot = run + st.v; run = bot; color = GR; }
    s.addShape(pres.shapes.RECTANGLE, { x: cx - bw / 2, y: yOf(top), w: bw, h: yOf(bot) - yOf(top), fill: { color }, line: { color, width: 0 } });
    s.addText((st.t === "down" ? "(" : "") + inr(Math.abs(st.v)) + (st.t === "down" ? ")" : ""), { x: cx - 0.7, y: yOf(top) - 0.3, w: 1.4, h: 0.26, fontFace: F, fontSize: 10, bold: true, color: "404040", align: "center", margin: 0, isTextBox: true });
    s.addText(st.l, { x: cx - 0.6, y: py0 + ph + 0.06, w: 1.2, h: 0.46, fontFace: F, fontSize: 9.5, color: "595959", align: "center", valign: "top", margin: 0, isTextBox: true });
  });
  // credit cost line
  ctitle(s, "Credit Cost (Provisions / Average Net Advances)", LM, 5.65, 7.2);
  s.addChart(pres.charts.LINE, [{ name: "Credit cost", labels: Y, values: D.credit.ccost }], opts({
    x: LM, y: 5.95, w: 7.2, h: 3.3, chartColors: [OR], lineSize: 2.25, lineDataSymbol: "circle", lineDataSymbolSize: 7,
    showValue: true, dataLabelPosition: "t", dataLabelFormatCode: "0.00%", valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 0.013, showLegend: false }));
  // table + text right
  const rows = [
    [HDR("Ratio", { align: "left" }), HDR("FY2025"), HDR("FY2026")],
    [C("Gross slippage ratio"), C(pct(m.slip[0]), { align: "right" }), C(pct(m.slip[1]), { align: "right" })],
    [C("Net slippage ratio"), C(pct(m.netslip[0]), { align: "right" }), C(pct(m.netslip[1]), { align: "right" })],
    [C("Recovery + upgrade rate"), C(pct(m.cure[0], 1), { align: "right" }), C(pct(m.cure[1], 1), { align: "right" })],
    [C("Write-off rate"), C(pct(m.wrate[0], 1), { align: "right" }), C(pct(m.wrate[1], 1), { align: "right" })],
    [C("GNPA ratio (advances)"), C(pct(m.gnpa_adv[0]), { align: "right" }), C(pct(m.gnpa_adv[1]), { align: "right" })],
  ];
  table(s, rows, 7.85, 1.4, 4.85, [2.45, 1.2, 1.2], 10.5, 0.31);
  prose(s, [
    { h: "Reading the Roll-Forward" },
    { p: `In FY2026 about Rs ${inr(c(m.add))} crore of loans turned non-performing - ${pct(m.slip[1])} of the opening standard book, down from ${pct(m.slip[0])} in FY2025. Against this, Rs ${inr(-(c(m.upg) + c(m.rec)))} crore was cured or recovered and Rs ${inr(-(c(m.two) + c(m.wo)))} crore written off, leaving gross NPAs Rs ${inr(c(m.open) - c(m.close))} crore lower.` },
    { p: `The decline in gross NPAs therefore depends heavily on write-offs (${pct(m.wrate[1], 0)} of the opening stock), not only on fewer new defaults. Net slippage - fresh NPAs not cured in the year - actually edged up from ${pct(m.netslip[0])} to ${pct(m.netslip[1])} of the standard book.` },
    { h: "Credit Cost" },
    { p: `Provisions fell from ${pct(D.credit.ccost[0])} of average advances in FY2022 (which included contingency provisions) to a low of ${pct(D.credit.ccost[2])} in FY2024, and have since stabilised at ${pct(last(D.credit.ccost))}. Credit cost remains very low by historical standards; the risk is normalisation from a cyclical low rather than an imminent deterioration.` },
  ], 7.85, 3.45, 4.85, 5.85, 11);
  source(s, "ICICI Bank Annual Report 2025-26, Schedule 18 note 18 (p.198-199); credit cost = total provisions / average of opening and closing net advances");
}

// ======================================================================= 11. CREDIT: SECTORS & CONCENTRATION
{
  const s = page("Credit Risk");
  title(s, "Credit Risk - Sectors & Concentration");
  const short = ["PSL - Agriculture", "PSL - Industry", "PSL - Services", "PSL - Personal", "Non-PSL - Industry", "Non-PSL - Services", "Non-PSL - Personal"];
  ctitle(s, "Gross NPA Ratio by Sector (Advances Basis)", LM, 1.3, 6.2);
  s.addChart(pres.charts.BAR, [
    { name: "FY2025", labels: short, values: D.sectors.map((x) => x.g25) },
    { name: "FY2026", labels: short, values: D.sectors.map((x) => x.g26) },
  ], opts({ x: LM, y: 1.6, w: 6.2, h: 4.1, barDir: "bar", barGrouping: "clustered", chartColors: [PE, OR], catAxisOrientation: "maxMin",
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0%", valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 0.055,
    showLegend: true, legendPos: "b", barGapWidthPct: 45 }));
  ctitle(s, "Exposure by Industry - Top 10 (% of Total Exposure)", 6.75, 1.3, 5.95);
  const ex = D.exposure_ind;
  s.addChart(pres.charts.BAR, [{ name: "% of exposure", labels: ex.labels, values: ex.pct }], opts({
    x: 6.75, y: 1.6, w: 5.95, h: 4.1, barDir: "bar", chartColors: [DK], catAxisOrientation: "maxMin", showValue: true,
    dataLabelPosition: "outEnd", dataLabelFormatCode: '0.0"%"', valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 42, showLegend: false, barGapWidthPct: 40 }));
  const cc = D.conc;
  const rows = [
    [HDR("Concentration metric", { align: "left" }), HDR("FY2025"), HDR("FY2026"), HDR("Change")],
    ...[["Top 20 borrowers (% of total exposure)", cc.top20], ["Top 20 non-bank borrowers (% of exposure)", cc.top20nb],
        ["Top 10 borrower groups (% of exposure)", cc.top10grp], ["Top 20 NPA accounts (% of gross NPAs)", cc.top20npa],
        ["Retail gross NPA ratio", cc.retail_gnpa]].map(([l, v]) => [C(l), C(pct(v[0]), { align: "right" }), C(pct(v[1]), { align: "right" }),
          C(((v[1] - v[0]) * 10000 >= 0 ? "+" : "") + ((v[1] - v[0]) * 10000).toFixed(0) + " bps", { align: "right", color: (v[1] - v[0]) > 0 ? RED : "008000" })]),
  ];
  table(s, rows, LM, 6.05, 6.6, [3.6, 1.0, 1.0, 1.0], 10.5, 0.31);
  prose(s, [
    { h: "Sector Risk" },
    { p: `Priority-sector agriculture is the riskiest segment: ${pct(D.sectors[0].g26)} gross NPA ratio (up from ${pct(D.sectors[0].g25)}), ${pct(D.sectors[0].share_gnpa, 0)} of all gross NPAs on only ${pct(D.sectors[0].share_adv, 1)} of advances. Non-priority industry (${pct(D.sectors[4].g26)}) improved by about 60 bps. Personal loans - the largest book at ${pct(D.sectors[6].share_adv, 0)} of advances - run at just ${pct(D.sectors[6].g26)}.` },
    { h: "Concentration" },
    { p: `Single-name concentration fell, but exposure to the top 10 borrower groups rose to ${pct(cc.top10grp[1], 1)}: the bank is lending more to large conglomerates through multiple entities. Twenty accounts make up ${pct(cc.top20npa[1], 0)} of gross NPAs, so recoveries on a few large cases move the ratio materially.` },
  ], 7.15, 6.0, 5.55, 3.3, 11);
  source(s, "ICICI Bank Annual Report 2025-26: Schedule 18 note 21 (p.210-212) and MD&A (p.128); PSL = priority-sector lending");
}

// ======================================================================= 12. LIQUIDITY: LCR & FUNDING
{
  const s = page("Liquidity Risk");
  title(s, "Liquidity Risk - LCR & Funding Profile");
  const q = D.lcr.q;
  ctitle(s, "Liquidity Coverage Ratio - Quarterly Average", LM, 1.3, 6.2);
  s.addChart([
    { type: pres.charts.BAR, data: [{ name: "LCR", labels: q, values: D.lcr.lcr }], options: { chartColors: [OR], barGapWidthPct: 70 } },
    { type: pres.charts.LINE, data: [{ name: "Regulatory minimum (100%)", labels: q, values: q.map(() => 1) }], options: { chartColors: [DK], lineSize: 2, lineDataSymbol: "none", lineDash: "dash" } },
  ], opts({ x: LM, y: 1.6, w: 6.2, h: 3.6, showLegend: true, legendPos: "b", showValue: false,
    valAxes: [{ valAxisMinVal: 0, valAxisMaxVal: 1.4, valAxisLabelFormatCode: "0%" }], catAxes: [{ catAxisTitle: "" }] }));
  ctitle(s, "Loan-to-Deposit Ratio and Average CASA Ratio", LM, 5.45, 6.2);
  s.addChart(pres.charts.LINE, [
    { name: "Loan-to-deposit ratio", labels: Y, values: D.funding.ldr },
    { name: "CASA ratio (Q4 average)", labels: Y, values: I.casa.map((v) => (v == null ? null : v)) },
  ], opts({ x: LM, y: 5.75, w: 6.2, h: 3.5, chartColors: [OR, DK], lineSize: 2.25, lineDataSymbol: "circle", lineDataSymbolSize: 6,
    showValue: true, dataLabelPosition: "t", dataLabelFormatCode: "0.0%", valAxisHidden: true, valAxisMinVal: 0.3, valAxisMaxVal: 0.95, showLegend: true, legendPos: "b" }));
  const L = D.lcr;
  const rows = [
    [HDR("Rs crore", { align: "left" }), ...q.map((x) => HDR(x))],
    [C("HQLA"), ...L.hqla.map((v) => C(inr(v), { align: "right" }))],
    [C("Net cash outflows"), ...L.nco.map((v) => C(inr(v), { align: "right" }))],
    [C("LCR", { bold: true }), ...L.lcr.map((v) => C(pct(v, 1), { align: "right", bold: true }))],
    [C("Surplus HQLA"), ...L.surplus.map((v) => C(inr(v), { align: "right" }))],
  ];
  table(s, rows, 6.8, 1.4, 5.9, [1.5, 0.88, 0.88, 0.88, 0.88, 0.88], 10, 0.31);
  prose(s, [
    { h: "Short-Term Resilience" },
    { p: `ICICI Bank's LCR has stayed between ${pct(Math.min(...L.lcr), 1)} and ${pct(Math.max(...L.lcr), 1)} over the last five quarters - comfortably above the 100% minimum and above HDFC Bank (~114%) and Axis Bank (~117%). The Q4 FY2026 surplus of about Rs ${inr(last(L.surplus))} crore of high-quality liquid assets means the bank could absorb a 30-day stressed outflow roughly a quarter larger than the regulatory scenario.` },
    { h: "Funding Profile" },
    { p: `Deposits form ${pct(last(D.funding.dep_share), 1)} of deposits-plus-borrowings and the 20 largest depositors hold just 3.6% of deposits, so the bank is not reliant on wholesale or concentrated funding. Two trends warrant monitoring: the loan-to-deposit ratio rose to ${pct(last(D.funding.ldr), 1)} as advances (+${pct(last(D.funding.adv_g), 1)}) outpaced deposits (+${pct(last(D.funding.dep_g), 1)}) in FY2026, and the CASA ratio has fallen about 5 pp since FY2023 as savers shifted to higher-yielding term deposits.` },
    { p: "Unsecured wholesale funding (mainly non-operational and term deposits with premature withdrawal) drives 63.3% of weighted LCR outflows, and the bank monitors LCR separately in US dollars, its only other significant currency." },
  ], 6.8, 3.35, 5.9, 4.6, 11);
  const fd = [
    [HDR("Funding metric", { align: "left" }), ...["FY23", "FY24", "FY25", "FY26"].map((y) => HDR(y))],
    [C("Deposit growth"), ...D.funding.dep_g.slice(1).map((v) => C(pct(v, 1), { align: "right" }))],
    [C("Advances growth"), ...D.funding.adv_g.slice(1).map((v) => C(pct(v, 1), { align: "right" }))],
    [C("Deposits % of funding"), ...D.funding.dep_share.slice(1).map((v) => C(pct(v, 1), { align: "right" }))],
  ];
  table(s, fd, 6.8, 8.1, 5.9, [2.3, 0.9, 0.9, 0.9, 0.9], 10, 0.28);
  source(s, "ICICI Bank Annual Report 2025-26, Schedule 18 note 4 (p.173-174); Q4 press releases; peer LCRs from HDFC Bank and Axis Bank Q4 FY2026 disclosures");
}

// ======================================================================= 13. LIQUIDITY: STRUCTURAL GAP
{
  const s = page("Liquidity Risk");
  title(s, "Liquidity Risk - Structural Liquidity Gap");
  const g = D.gap;
  const lab = ["Day 1", "2-7d", "8-14d", "15-30d", "31d-2m", "2-3m", "3-6m", "6-12m", "1-3y", "3-5y", ">5y"];
  ctitle(s, "Maturity Gap by Time Bucket, 31 March 2026 (Rs '000 crore)", LM, 1.3, CW);
  s.addChart([
    { type: pres.charts.BAR, data: [{ name: "Gap (inflows - outflows)", labels: lab, values: g.map((x) => +(x.gap / 1000).toFixed(1)) }], options: { chartColors: [OR], barGapWidthPct: 50 } },
    { type: pres.charts.LINE, data: [{ name: "Cumulative gap", labels: lab, values: g.map((x) => +(x.cum / 1000).toFixed(1)) }], options: { chartColors: [DK], lineSize: 2.25, lineDataSymbol: "circle", lineDataSymbolSize: 6 } },
  ], opts({ x: LM, y: 1.6, w: CW, h: 3.7, showLegend: true, legendPos: "b",
    valAxes: [{ valAxisLabelFormatCode: "#,##0", valAxisMinVal: -200, valAxisMaxVal: 500 }], catAxes: [{ catAxisTitle: "" }] }));
  const rows = [
    [HDR("Bucket", { align: "left" }), HDR("Inflows"), HDR("Outflows"), HDR("Cumulative gap"), HDR("Cum. gap % of cum. outflows"), HDR("RBI tolerance"), HDR("Status")],
    ...g.slice(0, 4).map((x) => [C(x.bucket), C(inr(x.inflow), { align: "right" }), C(inr(x.outflow), { align: "right" }), C(inr(x.cum), { align: "right" }),
      C(pct(x.cum_pct, 1), { align: "right", color: x.cum_pct < 0 ? RED : BK }), C(pct(x.limit, 0), { align: "right" }), C(x.status, { align: "center", bold: true, color: "008000" })]),
  ];
  table(s, rows, LM, 5.6, 6.7, [1.15, 0.95, 0.95, 1.05, 1.05, 0.8, 0.75], 10, 0.36);
  s.addText("Rs crore. Inflows = loans + investments; outflows = deposits + borrowings, slotted by the bank's behavioural assumptions as reported to the RBI.", { x: LM, y: 7.5, w: 6.7, h: 0.45, fontFace: F, fontSize: 9.5, italic: true, color: "595959", margin: 0, isTextBox: true });
  prose(s, [
    { h: "Limit Monitoring" },
    { p: `The only negative cumulative mismatch in the first 30 days arises in the 8-14 day bucket: ${pct(g[2].cum_pct, 1)} of cumulative outflows against an RBI tolerance of 15%. The worst utilisation of any RBI limit is therefore ${pct(D.gap_util, 0)}, and all four regulated buckets are within limits.` },
    { p: "The large outflow in the 2-7 day bucket reflects savings and current deposits that the bank slots as short-dated for prudence; it is offset by Day-1 investments (largely government securities usable for liquidity). Beyond one year the profile turns negative again as long-dated loans exceed the behavioural run-off of core deposits - the classic maturity transformation of a bank." },
    { p: "Limitation: only four balance-sheet lines are disclosed by bucket, so cash, other assets, equity and off-balance-sheet items are excluded; the RBI's full Structural Liquidity Statement would include them." },
  ], 7.3, 5.55, 5.4, 3.75, 11);
  source(s, "ICICI Bank Annual Report 2025-26, Schedule 18 note 6 (p.178); RBI Liquidity Risk Management by Banks (7 November 2012); RBI 15-28 day limit applied to the bank's 15-30 day bucket");
}

// ======================================================================= 14. INTEREST RATE RISK
{
  const s = page("Interest Rate Risk");
  title(s, "Interest Rate Risk");
  const ir = D.irr, sm = D.irr_sum;
  const lab = ["Day 1", "2-7d", "8-14d", "15-30d", "31d-2m", "2-3m", "3-6m", "6-12m"];
  ctitle(s, "One-Year Repricing Gap (Rs '000 crore)", LM, 1.3, 6.2);
  s.addChart(pres.charts.BAR, [{ name: "Gap", labels: lab, values: ir.map((x) => +(x.gap / 1000).toFixed(1)) }], opts({
    x: LM, y: 1.6, w: 6.2, h: 3.6, chartColors: [OR], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0",
    valAxisHidden: true, valAxisMinVal: -100, valAxisMaxVal: 100, showLegend: false, barGapWidthPct: 50 }));
  ctitle(s, "Investment Book by Category, March 2026", LM, 5.45, 6.2);
  const im = D.inv_mix; const it = Object.values(im).reduce((a, b) => a + b, 0);
  s.addChart(pres.charts.DOUGHNUT, [{ name: "Investments", labels: Object.keys(im).map((k) => k + " (" + pct(im[k] / it, 0) + ")"), values: Object.values(im).map((v) => v / it) }], opts({
    x: LM, y: 5.75, w: 6.2, h: 3.5, holeSize: 55, chartColors: [DK, OR, PE, LG, GR], showPercent: false, showValue: false, legendFontSize: 11,
    showLegend: true, legendPos: "r", dataLabelColor: "FFFFFF", dataLabelFontBold: true }));
  const rows = [
    [HDR("Measure", { align: "left" }), HDR("Value")],
    [C("One-year repricing gap (Rs crore)"), C(inr(sm.gap_total), { align: "right" })],
    [C("Gap as % of total assets"), C(pct(sm.gap_ratio, 1), { align: "right" })],
    [C("RSA / RSL (one year)"), C(sm.rsa_rsl.toFixed(2) + "x", { align: "right" })],
    [C("Earnings-at-risk, +100 bp (Rs crore)", { bold: true }), C("+" + inr(sm.ear), { align: "right", bold: true })],
    [C("EaR as % of FY2026 NII"), C(pct(sm.ear_pct, 1), { align: "right" })],
    [C("AFS + FVTPL book (Rs crore)"), C(inr(sm.fv), { align: "right" })],
    [C("MTM loss, +100 bp / +200 bp (Rs crore)"), C(inr(sm.mtm100) + " / " + inr(sm.mtm200), { align: "right" })],
    [C("MTM loss (+200 bp) as % of CET1", { bold: true }), C(pct(sm.mtm200_pct, 1), { align: "right", bold: true })],
  ];
  table(s, rows, 6.8, 1.4, 5.9, [3.9, 2.0], 10.5, 0.31);
  prose(s, [
    { h: "Earnings Sensitivity" },
    { p: `Within one year, rate-sensitive assets exceed rate-sensitive liabilities by Rs ${lakh(sm.gap_total, 2)} lakh crore, so the bank is asset-sensitive: a parallel 100 bp rise lifts net interest income by about Rs ${inr(sm.ear)} crore (${pct(sm.ear_pct, 1)} of NII) and a 100 bp fall reduces it by the same amount. The exposure is modest.` },
    { p: "Because the gap uses contractual maturity, it understates true sensitivity: a large share of loans is linked to the repo rate and reprices immediately. That ICICI's NIM held at 4.32% through FY2026's 100 bp of cuts suggests deposit repricing has so far kept pace." },
    { h: "Mark-to-Market Risk" },
    { p: `Two-thirds of the investment book is held to maturity and not marked to market. The fair-valued AFS and FVTPL book of Rs ${lakh(sm.fv, 2)} lakh crore would lose about Rs ${inr(sm.mtm200)} crore for a 200 bp rise in yields (assumed modified duration 2.5 years) - only ${pct(sm.mtm200_pct, 1)} of CET1 capital.` },
  ], 6.8, 4.4, 5.9, 4.9, 11);
  source(s, "ICICI Bank Annual Report 2025-26, Schedule 18 notes 6 and 10.1 (p.178, p.183); EaR weights each bucket's gap by the remaining fraction of the year; duration is an analyst assumption");
}

// ======================================================================= 15. MARKET RISK: VaR
{
  const s = page("Market Risk");
  title(s, "Market Risk - Value-at-Risk");
  const v = D.var;
  // rebased performance
  const pr = D.prices.filter((_, i) => i % 3 === 0 || i === D.prices.length - 1);
  const b0 = D.prices[0];
  ctitle(s, "ICICI Bank vs NIFTY 50 (Rebased to 100)", LM, 1.3, 6.2);
  const lbl = pr.map((p) => new Date(p[0]).toLocaleDateString("en-GB", { month: "short", year: "2-digit" }));
  s.addChart(pres.charts.LINE, [
    { name: "ICICI Bank", labels: lbl, values: pr.map((p) => +(p[1] / b0[1] * 100).toFixed(1)) },
    { name: "NIFTY 50", labels: lbl, values: pr.map((p) => +(p[2] / b0[2] * 100).toFixed(1)) },
  ], opts({ x: LM, y: 1.6, w: 6.2, h: 3.6, chartColors: [OR, DK], lineSize: 1.5, lineDataSymbol: "none", showLegend: true, legendPos: "b",
    catAxisLabelFrequency: 42, valAxisLabelFormatCode: "0", valAxisMinVal: 80 }));
  // histogram
  const hb = D.hist; const thr = -v.hv99 * 100;
  ctitle(s, "Distribution of Daily Returns - Last 250 Days", LM, 5.45, 6.2);
  const labs = hb.map((b) => (b[0] >= 0 ? "+" : "") + b[0].toFixed(1));
  s.addChart(pres.charts.BAR, [
    { name: "Days", labels: labs, values: hb.map((b) => (b[1] <= thr + 1e-9 ? 0 : b[2])) },
    { name: "Bins at or beyond 99% VaR", labels: labs, values: hb.map((b) => (b[1] <= thr + 1e-9 ? b[2] : 0)) },
  ], opts({ x: LM, y: 5.75, w: 6.2, h: 3.5, barGrouping: "stacked", chartColors: [OR, DK], barGapWidthPct: 15, showLegend: true, legendPos: "b",
    catAxisLabelFrequency: 2, valAxisLabelFormatCode: "0", catAxisTitle: "Daily return (%)", showCatAxisTitle: true, catAxisTitleFontSize: 10, catAxisTitleColor: "595959" }));
  const rows = [
    [HDR("1-day measure, Rs 1 crore position", { align: "left" }), HDR("% of position"), HDR("Rs")],
    [C("Historical VaR 95%"), C(pct(v.hv95), { align: "right" }), C(inr(v.hv95 * 1e7), { align: "right" })],
    [C("Historical VaR 99%", { bold: true }), C(pct(v.hv99), { align: "right", bold: true }), C(inr(v.hv99_rs), { align: "right", bold: true })],
    [C("Parametric (normal) VaR 95%"), C(pct(v.pv95), { align: "right" }), C(inr(v.pv95 * 1e7), { align: "right" })],
    [C("Parametric (normal) VaR 99%"), C(pct(v.pv99), { align: "right" }), C(inr(v.pv99_rs), { align: "right" })],
    [C("Expected Shortfall 97.5%"), C(pct(v.es), { align: "right" }), C(inr(v.es_rs), { align: "right" })],
    [C("10-day Historical VaR 99% (x sqrt 10)"), C(pct(v.hv99_10), { align: "right" }), C(inr(v.hv99_10rs), { align: "right" })],
    [C("Worst single day since Nov-2023"), C(pct(v.worst), { align: "right", color: RED }), C(inr(-v.worst * 1e7), { align: "right", color: RED })],
  ];
  table(s, rows, 6.8, 1.4, 5.9, [3.3, 1.3, 1.3], 10.5, 0.31);
  prose(s, [
    { h: "Results" },
    { p: `Over the 250 trading days to ${fmtDate(v.to)}, ICICI Bank shares had annualised volatility of ${pct(v.vol, 1)} and a beta of ${v.beta.toFixed(2)} to the NIFTY 50. On a Rs 1 crore position, the 1-day 99% historical VaR is Rs ${inr(v.hv99_rs)} - a loss exceeded on only one trading day in a hundred.` },
    { p: `The normal-distribution (parametric) VaR is slightly higher at ${pct(v.pv99)}, because the worst days in this window were milder than a bell curve predicts. Expected Shortfall at 97.5% (${pct(v.es)}) - the Basel FRTB measure - is close to the 99% VaR, as intended by its calibration.` },
    { h: "Why VaR is Not Enough" },
    { p: `The worst day in the full sample (${pct(v.worst)} on ${fmtDate(v.worst_d)}, general-election results day) was ${(-v.worst / v.hv99).toFixed(1)} times the 99% VaR. VaR says how often a loss threshold is crossed, not how large the loss can be - which is why Expected Shortfall and scenario stress tests complement it.` },
    { p: "Note: the bank's own trading-book VaR is not publicly disclosed; this analysis demonstrates the methodology on an observable position." },
  ], 6.8, 4.35, 5.9, 4.95, 11);
  source(s, "Yahoo Finance daily adjusted closing prices (ICICIBANK.NS, ^NSEI), 1-Nov-2023 to 4-Dec-2026; data validated for gaps, duplicates and outliers (one missing NIFTY value carried forward)");
}

// ======================================================================= 16. MARKET RISK: BACKTEST
{
  const s = page("Market Risk");
  title(s, "Market Risk - VaR Backtesting");
  const b = D.backtest, bt = D.bt;
  const lbl = b.map((r) => new Date(serialToDate(r[0]) + "T00:00:00Z").toLocaleDateString("en-GB", { month: "short", year: "2-digit", timeZone: "UTC" }));
  ctitle(s, "Daily Return vs 99% VaR Estimated from the Prior 250 Days", LM, 1.3, CW);
  s.addChart([
    { type: pres.charts.BAR, data: [{ name: "Daily return", labels: lbl, values: b.map((r) => r[1]) }], options: { chartColors: [GR], barGapWidthPct: 30 } },
    { type: pres.charts.LINE, data: [{ name: "-VaR 99% (loss threshold)", labels: lbl, values: b.map((r) => -r[2]) }], options: { chartColors: [OR], lineSize: 2, lineDataSymbol: "none" } },
  ], opts({ x: LM, y: 1.6, w: CW, h: 4.0, showLegend: true, legendPos: "b",
    valAxes: [{ valAxisLabelFormatCode: "0%", valAxisMinVal: -0.04, valAxisMaxVal: 0.06 }], catAxes: [{ catAxisLabelFrequency: 21, catAxisTitle: "" }] }));
  const exc = b.filter((r) => r[3] === 1);
  const rows = [
    [HDR("Backtest statistic", { align: "left" }), HDR("Value")],
    [C("Observations (T)"), C(bt.T, { align: "right" })],
    [C("Exceptions (x)", { bold: true }), C(bt.x, { align: "right", bold: true })],
    [C("Expected exceptions (T x 1%)"), C(bt.exp.toFixed(1), { align: "right" })],
    [C("Observed exception rate"), C(pct(bt.rate, 1), { align: "right" })],
    [C("Kupiec LR statistic"), C(bt.lr.toFixed(2), { align: "right" })],
    [C("Critical value (chi-square, 1 d.f., 5%)"), C(bt.crit.toFixed(2), { align: "right" })],
    [C("Kupiec result"), C(bt.kres, { align: "right", bold: true })],
    [C("Basel traffic-light zone"), C(bt.zone, { align: "right", bold: true, color: "008000" })],
  ];
  table(s, rows, LM, 5.95, 5.6, [3.5, 2.1], 10.5, 0.31);
  prose(s, [
    { h: "Is the Model Reliable?" },
    { p: `A 99% VaR model should be breached on about 1% of days. Re-estimating VaR each day from the preceding 250 returns only (no look-ahead), actual losses exceeded VaR on ${bt.x} of the last ${bt.T} days (${exc.map((r) => fmtDate(r[0])).join(" and ")}), against ${bt.exp.toFixed(1)} expected.` },
    { p: `The Kupiec proportion-of-failures test gives a likelihood-ratio statistic of ${bt.lr.toFixed(2)}, far below the 5% critical value of ${bt.crit.toFixed(2)}, so the model's coverage is statistically acceptable. Under the Basel traffic-light approach, 0-4 exceptions in 250 days falls in the green zone - no capital add-on would apply.` },
    { p: "Too few exceptions would also be a warning: a model that is never breached is likely too conservative and ties up excess capital. Two exceptions against 2.5 expected indicates a well-calibrated model in the current regime." },
  ], 6.25, 5.9, 6.45, 3.4, 11);
  source(s, "Analyst calculations on Yahoo Finance data; Basel Committee supervisory framework for backtesting (traffic-light approach); Kupiec (1995) proportion-of-failures test");
}

// ======================================================================= 17. CAPITAL ADEQUACY
{
  const s = page("Capital");
  title(s, "Capital Adequacy");
  ctitle(s, "Capital Ratios vs Regulatory Minimum", LM, 1.3, 6.4);
  s.addChart([
    { type: pres.charts.BAR, data: [
      { name: "Total CRAR", labels: Y, values: I.crar },
      { name: "Tier-1 ratio", labels: Y, values: I.tier1 }], options: { barGrouping: "clustered", chartColors: [OR, DK], barGapWidthPct: 60 } },
    { type: pres.charts.LINE, data: [
      { name: "Min. CRAR 11.70%", labels: Y, values: Y.map(() => 0.117) },
      { name: "Min. CET1 8.20%", labels: Y, values: Y.map(() => 0.082) }], options: { chartColors: [GR, "7F7F7F"], lineSize: 1.75, lineDataSymbol: "none", lineDash: "dash" } },
  ], opts({ x: LM, y: 1.6, w: 6.4, h: 4.2, showLegend: true, legendPos: "b",
    valAxes: [{ valAxisMinVal: 0, valAxisMaxVal: 0.22, valAxisLabelFormatCode: "0%" }], catAxes: [{ catAxisTitle: "" }] }));
  const cp = D.capital; const cr = (x) => inr(x / 10);
  const rows = [
    [HDR("Rs crore", { align: "left" }), HDR("FY2025"), HDR("FY2026")],
    [C("CET1 capital"), C(cr(cp.cet1[0]), { align: "right" }), C(cr(cp.cet1[1]), { align: "right" })],
    [C("Additional Tier-1"), C("-", { align: "right" }), C("-", { align: "right" })],
    [C("Tier-2 capital"), C(cr(cp.t2[0]), { align: "right" }), C(cr(cp.t2[1]), { align: "right" })],
    [C("Total capital", { bold: true }), C(cr(cp.tot[0]), { align: "right", bold: true }), C(cr(cp.tot[1]), { align: "right", bold: true })],
    [C("Risk-weighted assets"), C(cr(cp.rwa[0]), { align: "right" }), C(cr(cp.rwa[1]), { align: "right" })],
    [C("CET1 ratio"), C(pct(cp.cet1[0] / cp.rwa[0]), { align: "right" }), C(pct(cp.cet1[1] / cp.rwa[1]), { align: "right" })],
    [C("Total CRAR"), C(pct(cp.tot[0] / cp.rwa[0]), { align: "right" }), C(pct(cp.tot[1] / cp.rwa[1]), { align: "right" })],
    [C("Leverage ratio"), C(pct(cp.lev[0]), { align: "right" }), C(pct(cp.lev[1]), { align: "right" })],
    [C("RWA density (RWA / total assets)"), C(pct(cp.rwa[0] / 10 / I.total_assets[3], 1), { align: "right" }), C(pct(cp.rwa[1] / 10 / last(I.total_assets), 1), { align: "right" })],
  ];
  table(s, rows, LM, 6.1, 6.4, [3.4, 1.5, 1.5], 10.5, 0.3);
  const rwaG = cp.rwa[1] / cp.rwa[0] - 1, cetG = cp.cet1[1] / cp.cet1[0] - 1;
  prose(s, [
    { h: "Capital Position" },
    { p: `At 31 March 2026 ICICI Bank's CET1 ratio was ${pct(cp.cet1[1] / cp.rwa[1])} and total CRAR ${pct(cp.tot[1] / cp.rwa[1])}, against D-SIB minimums of 8.20% and 11.70% - headroom of ${((cp.cet1[1] / cp.rwa[1] - 0.082) * 100).toFixed(2)} pp and ${((cp.tot[1] / cp.rwa[1] - 0.117) * 100).toFixed(2)} pp. All Tier-1 capital is common equity, the highest-quality form of loss-absorbing capital.` },
    { p: `Capital ratios dipped from ${pct(I.crar[0])} (FY2022) to ${pct(I.crar[2])} (FY2024) as rapid loan growth consumed capital, then rebuilt: in FY2026 CET1 capital grew ${pct(cetG, 1)} - from retained earnings (no fresh equity was raised apart from employee stock option exercises) - while risk-weighted assets grew ${pct(rwaG, 1)}.` },
    { h: "Leverage and RWA Density" },
    { p: `The leverage ratio of ${pct(cp.lev[1])} is far above the 4% minimum for D-SIBs. RWA density of about ${pct(cp.rwa[1] / 10 / last(I.total_assets), 0)} reflects a loan-heavy balance sheet. The bank raised Rs 4,945 crore of Tier-2 debt in FY2026, which lifted Tier-2 capital to ${pct(cp.t2[1] / cp.rwa[1])} of RWA.` },
    { h: "Self-Funded Growth" },
    { p: "With a return on equity of about 16% and a dividend payout of roughly 17%, the bank can grow risk-weighted assets by about 13% a year while holding its CET1 ratio broadly stable - growth does not depend on external capital." },
  ], 7.0, 1.35, 5.7, 7.95, 11);
  source(s, "ICICI Bank Annual Report 2025-26, Schedule 18 note 3 (p.172) and highlights (p.4); RWA density and growth are analyst calculations; payout = Rs 12 dividend / Rs 70.21 EPS");
}

// ======================================================================= 18. STRESS TEST: SCENARIOS
{
  const s = page("Stress Testing");
  title(s, "Stress Testing - Scenario Analysis");
  const sc = D.scen, sb = D.stress_base;
  const names = ["Baseline", "Moderate", "Severe credit", "Severe combined"];
  const rows = [
    [HDR("Rs crore", { align: "left" }), ...names.map((n) => HDR(n))],
    [C("Additional GNPA (% of advances)"), ...sc.shk.map((v) => C(pct(v, 1), { align: "right" }))],
    [C("Provision on new NPAs"), ...sc.lgd.map((v) => C(pct(v, 0), { align: "right" }))],
    [C("Yield shock on AFS + FVTPL"), ...sc.bp.map((v) => C(v ? "+" + (v * 10000).toFixed(0) + " bp" : "-", { align: "right" }))],
    [C("Credit loss (pre-tax)"), ...sc.cl.map((v) => C(inr(v), { align: "right" }))],
    [C("MTM loss (pre-tax)"), ...sc.ml.map((v) => C(v ? inr(v) : "-", { align: "right" }))],
    [C("Total loss (post-tax)", { bold: true }), ...sc.tl.map((v) => C(inr(v), { align: "right", bold: true }))],
    [C("Stressed CET1 ratio", { bold: true }), ...sc.cet1r.map((v) => C(pct(v), { align: "right", bold: true }))],
    [C("Stressed total CRAR"), ...sc.crar.map((v) => C(pct(v), { align: "right" }))],
    [C("Headroom over 8.20% CET1 (pp)"), ...sc.hd.map((v) => C(v.toFixed(2), { align: "right" }))],
    [C("Result"), ...sc.res.map((v) => C(v, { align: "right", bold: true, color: v === "Pass" ? "008000" : RED }))],
  ];
  table(s, rows, LM, 1.4, 7.4, [2.6, 1.2, 1.2, 1.2, 1.2], 10.5, 0.33);
  ctitle(s, "Stressed CET1 Ratio by Scenario", LM, 5.3, 7.4);
  const lbl = ["Actual\nMar-26", ...names];
  s.addChart([
    { type: pres.charts.BAR, data: [{ name: "CET1 ratio", labels: lbl, values: [sb.cet1_r, ...sc.cet1r] }], options: { chartColors: [OR], barGapWidthPct: 70 } },
    { type: pres.charts.LINE, data: [{ name: "Regulatory minimum 8.20%", labels: lbl, values: lbl.map(() => 0.082) }], options: { chartColors: [DK], lineSize: 2, lineDataSymbol: "none", lineDash: "dash" } },
  ], opts({ x: LM, y: 5.6, w: 7.4, h: 3.65, showLegend: true, legendPos: "b", showValue: false,
    valAxes: [{ valAxisMinVal: 0, valAxisMaxVal: 0.2, valAxisLabelFormatCode: "0%" }], catAxes: [{ catAxisTitle: "" }] }));
  prose(s, [
    { h: "Scenario Design" },
    { p: "Each scenario applies an instantaneous loss to CET1 capital. Credit loss = gross advances x additional NPAs x provision rate; market loss = AFS and FVTPL book x modified duration (2.5 years) x yield rise; both are taken after tax at the FY2026 effective rate of 24.3%." },
    { r: [{ t: "Baseline ", b: true }, { t: "adds one year of FY2026 net NPA formation (about 0.5% of advances). " }, { t: "Moderate ", b: true }, { t: "is about four years of NPA formation in a single year plus a 100 bp bond sell-off. " }, { t: "Severe ", b: true }, { t: "roughly triples the GNPA ratio to about 5.4% - comparable to the RBI's most adverse system scenario (5.1%) - with a 200 bp yield shock in the combined case." }] },
    { h: "Results" },
    { p: `In the severe combined scenario the bank loses about Rs ${inr(last(sc.tl))} crore after tax, and its CET1 ratio falls from ${pct(sb.cet1_r)} to ${pct(last(sc.cet1r))} - still ${last(sc.hd).toFixed(1)} pp above the regulatory minimum. Every scenario passes both the CET1 and total CRAR tests.` },
    { h: "Conservative by Construction" },
    { p: "The test ignores the bank's annual core operating profit (Rs 70,401 crore in FY2026), the Rs 13,100 crore contingency provision and any fall in risk-weighted assets as loans are provided for. Each of these would add to the reported headroom." },
  ], 8.0, 1.35, 4.7, 7.95, 11);
  source(s, "Analyst stress model on ICICI Bank Annual Report 2025-26 data (capital p.172, investments p.183); RBI Financial Stability Report June 2026 for system scenario comparison");
}

// ======================================================================= 19. STRESS TEST: SENSITIVITY & REVERSE
{
  const s = page("Stress Testing");
  title(s, "Stress Testing - Sensitivity & Reverse Stress");
  const gd = D.grid, rv = D.reverse;
  ctitle(s, "Stressed CET1 Ratio: Additional GNPA (rows) x Provision Rate (columns)", LM, 1.3, 7.3);
  const all = gd.rows.flatMap((r) => r.slice(1)); const mn = Math.min(...all), mx = Math.max(...all);
  const mix = (a, b, t) => a.map((x, i) => Math.round(x + (b[i] - x) * t));
  const hex = (c) => c.map((x) => x.toString(16).padStart(2, "0")).join("").toUpperCase();
  const RC = [248, 105, 107], YC = [255, 235, 132], GC = [99, 190, 123];
  const colr = (v) => { const t = (v - mn) / (mx - mn); return hex(t < 0.5 ? mix(RC, YC, t / 0.5) : mix(YC, GC, (t - 0.5) / 0.5)); };
  const hdr = [HDR("GNPA shock"), ...gd.lgd.map((l) => HDR(pct(l, 0)))];
  const body = gd.rows.map((r) => [C(pct(r[0], 1), { align: "center", bold: true }),
    ...r.slice(1).map((v) => ({ text: pct(v), options: { align: "center", valign: "middle", fill: { color: colr(v) }, border: [{ type: "solid", pt: 0.5, color: "FFFFFF" }, { type: "solid", pt: 0.5, color: "FFFFFF" }, { type: "solid", pt: 0.5, color: "FFFFFF" }, { type: "solid", pt: 0.5, color: "FFFFFF" }] } }))]);
  table(s, [hdr, ...body], LM, 1.7, 7.3, [1.3, 1.0, 1.0, 1.0, 1.0, 1.0, 1.0], 11, 0.36);
  s.addText("Provision rate on new NPAs ->  |  no market shock  |  minimum CET1 8.20%", { x: LM, y: 5.75, w: 7.3, h: 0.28, fontFace: F, fontSize: 9.5, italic: true, color: "595959", margin: 0, isTextBox: true });
  ctitle(s, "Reverse Stress Test: Loss Needed to Breach the Minimum", LM, 6.15, 7.3);
  const rows = [
    [HDR("Provision rate on new NPAs", { align: "left" }), ...rv.lgd.map((l) => HDR(pct(l, 0)))],
    [C("Additional GNPA that breaches CET1 8.20%"), ...rv.cet1.map((v) => C(pct(v, 1), { align: "right", bold: true }))],
    [C("...as a multiple of today's GNPA ratio"), ...rv.mult.map((v) => C(v.toFixed(1) + "x", { align: "right" }))],
    [C("Additional GNPA that breaches CRAR 11.70%"), ...rv.crar.map((v) => C(pct(v, 1), { align: "right" }))],
  ];
  table(s, rows, LM, 6.5, 7.3, [3.3, 1.0, 1.0, 1.0, 1.0], 10.5, 0.33);
  prose(s, [
    { h: "Sensitivity" },
    { p: `The grid shows stressed CET1 for 60 combinations of loss frequency (0.5% to 5% of advances turning bad) and loss severity (40% to 90% provisioning). Even the most extreme cell - 5% of the loan book defaulting with 90% provisioning - leaves CET1 at ${pct(mn)}, well above the 8.20% minimum.` },
    { h: "Reverse Stress Test" },
    { p: `Instead of asking "what happens if", a reverse stress test asks "how bad must it get to fail?". Solving CET1 capital - shock x advances x provision rate x (1 - tax) = 8.20% x RWA: at 70% provisioning, about ${pct(rv.cet1[2], 1)} of all advances would have to turn non-performing at once - roughly ${rv.mult[2].toFixed(0)} times today's gross NPA ratio - before the bank breached its CET1 minimum.` },
    { p: `The binding constraint is total CRAR rather than CET1, because the bank carries little Tier-2 capital: CRAR would breach 11.70% at about ${pct(rv.crar[2], 1)} of advances at the same provisioning rate.` },
    { h: "Interpretation" },
    { p: "Capital is not the binding risk for ICICI Bank. The realistic watch-points are earnings quality (falling provision coverage, normalising credit cost) and the funding mix, which would show up in profitability long before they threatened solvency." },
  ], 7.9, 1.35, 4.8, 7.95, 11);
  source(s, "Analyst stress model on ICICI Bank Annual Report 2025-26 data; colour scale red (lowest) to green (highest) within the grid");
}

// ======================================================================= 20. PEERS
{
  const s = page("Peers");
  title(s, "Peer Benchmarking");
  const P = D.peers, med = D.peer_median;
  const rows = [
    [HDR("Bank (31-Mar-2026)", { align: "left" }), HDR("Gross NPA"), HDR("Net NPA"), HDR("PCR"), HDR("Total CRAR"), HDR("CET1"), HDR("Avg. LCR"), HDR("Data")],
    ...P.map((r, i) => [C(r[0], { bold: i === 0, color: i === 0 ? OR : BK }), ...[1, 2, 3, 4, 5, 6].map((j) => C(r[j] == null ? "n.a." : pct(r[j], j === 3 || j === 6 ? 1 : 2), { align: "right", bold: i === 0 })), C(r[7], { align: "center", color: "595959" })]),
    [C("Peer median", { bold: true }), ...med.map((v, j) => C(pct(v, j === 2 || j === 5 ? 1 : 2), { align: "right", bold: true })), C("")],
  ];
  table(s, rows, LM, 1.4, CW, [2.9, 1.3, 1.3, 1.3, 1.3, 1.3, 1.3, 1.7], 11, 0.34);
  const names = P.map((r) => r[0].replace(" Mahindra", "").replace("State Bank of India", "SBI"));
  ctitle(s, "Gross and Net NPA Ratio (%)", LM, 4.25, 6.0);
  s.addChart(pres.charts.BAR, [
    { name: "Gross NPA", labels: names, values: P.map((r) => +(r[1] * 100).toFixed(2)) },
    { name: "Net NPA", labels: names, values: P.map((r) => +(r[2] * 100).toFixed(2)) },
  ], opts({ x: LM, y: 4.55, w: 6.0, h: 3.0, barDir: "col", barGrouping: "clustered", chartColors: [OR, DK], showValue: true, dataLabelPosition: "outEnd",
    dataLabelFormatCode: "0.00", valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 1.8, showLegend: true, legendPos: "b", barGapWidthPct: 60 }));
  ctitle(s, "CET1 and Total CRAR (%)", 6.7, 4.25, 6.0);
  s.addChart(pres.charts.BAR, [
    { name: "CET1", labels: names, values: P.map((r) => +(r[5] * 100).toFixed(2)) },
    { name: "Total CRAR", labels: names, values: P.map((r) => +(r[4] * 100).toFixed(2)) },
  ], opts({ x: 6.7, y: 4.55, w: 6.0, h: 3.0, barDir: "col", barGrouping: "clustered", chartColors: [OR, DK], showValue: true, dataLabelPosition: "outEnd",
    dataLabelFormatCode: "0.0", valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 26, showLegend: true, legendPos: "b", barGapWidthPct: 60 }));
  prose(s, [
    { p: `ICICI Bank's gross NPA ratio (${pct(P[0][1])}, loans basis) is the second-highest of the five banks, yet its net NPA ratio (${pct(P[0][2])}) and provision coverage (${pct(P[0][3], 1)}) are among the best - it carries more bad loans but has provided for them more fully than HDFC Bank or Axis Bank. Its LCR (${pct(P[0][6], 1)}) is the highest among banks with disclosed figures, while its capital ratios sit mid-table: Kotak Mahindra Bank and HDFC Bank hold more CET1, Axis Bank and SBI less. Ratios use the gross/net advances basis for comparability; HDFC, Kotak and SBI figures are from press reports of their results.` },
  ], LM, 7.75, CW, 1.55, 11);
  source(s, "ICICI Bank and Axis Bank results disclosures (primary); HDFC Bank, Kotak Mahindra Bank and SBI from press coverage of Q4 FY2026 results (secondary); SBI PCR excludes AUCA");
}

// ======================================================================= 21. DASHBOARD
{
  const s = page("Dashboard");
  title(s, "Risk Dashboard");
  const fmtV = (d) => (d.fmt.includes("%") ? pct(d.value, d.fmt.startsWith("0.0%") ? 1 : 2) : String(Math.round(d.value)));
  const fmtT = (d, v) => (d.fmt.includes("%") ? pct(v, d.fmt.startsWith("0.0%") ? 1 : 2) : String(v));
  const st = { Green: ["C6EFCE", "006100"], Amber: ["FFEB9C", "9C5700"], Red: ["FFC7CE", "9C0006"] };
  const rows = [[HDR("#"), HDR("Risk metric", { align: "left" }), HDR("Value"), HDR("Better"), HDR("Green if"), HDR("Amber if"), HDR("Status")]];
  D.dashboard.forEach((d) => {
    if (d.section) { rows.push([{ text: d.section, options: { colspan: 7, bold: true, color: OR, valign: "bottom", border: [NONE, NONE, NONE, NONE] } }]); return; }
    const sym = d.better === "Lower" ? "<= " : ">= ";
    rows.push([C(d.n, { align: "center" }), C(d.metric), C(fmtV(d), { align: "right", bold: true }), C(d.better, { align: "center" }),
      C(sym + fmtT(d, d.green), { align: "right" }), C(sym + fmtT(d, d.amber), { align: "right" }),
      { text: d.status, options: { align: "center", valign: "middle", bold: true, color: st[d.status][1], fill: { color: st[d.status][0] }, border: [NONE, NONE, DOT, NONE] } }]);
  });
  table(s, rows, LM, 1.4, 8.4, [0.4, 3.6, 0.95, 0.75, 0.9, 0.9, 0.9], 10.5, 0.33);
  const g = D.dashboard.filter((d) => d.status === "Green").length, n = D.dashboard.filter((d) => d.n).length;
  s.addText(String(g) + " / " + n, { x: 9.0, y: 1.45, w: 3.7, h: 0.9, fontFace: F, fontSize: 44, bold: true, color: OR, align: "center", margin: 0, isTextBox: true });
  s.addText("metrics rated Green", { x: 9.0, y: 2.3, w: 3.7, h: 0.3, fontFace: F, fontSize: 12, color: "404040", align: "center", margin: 0, isTextBox: true });
  s.addText(String(D.recon.ok) + " / " + D.recon.n, { x: 9.0, y: 2.85, w: 3.7, h: 0.9, fontFace: F, fontSize: 44, bold: true, color: DK, align: "center", margin: 0, isTextBox: true });
  s.addText("reconciliation checks passed", { x: 9.0, y: 3.7, w: 3.7, h: 0.3, fontFace: F, fontSize: 12, color: "404040", align: "center", margin: 0, isTextBox: true });
  prose(s, [
    { h: "How to Read" },
    { p: "Each metric is compared with a Green and an Amber threshold. Regulatory limits are used where they exist (capital, LCR, liquidity gaps, Basel backtest zones); other thresholds are analyst-set and documented in the workbook." },
    { p: "All fifteen metrics are Green: on every current measure ICICI Bank is comfortably inside its limits. The value of the dashboard lies in what is moving, not only where it stands - see the watch list on the next page." },
  ], 9.0, 4.4, 3.7, 4.8, 11);
  source(s, "Accompanying Excel workbook (Dashboard and Assumptions sheets); values as at 31-Mar-2026, market risk to 4-Dec-2026");
}

// ======================================================================= 22. RISK SUMMARY & WATCH LIST
{
  const s = page("Summary");
  title(s, "Risk Summary");
  const sb = D.stress_base;
  const items = [
    ["CET1 ratio", sb.cet1_r, 0.082], ["Total CRAR", sb.crar, 0.117], ["Severe-stress CET1", last(D.scen.cet1r), 0.082],
    ["Leverage ratio", D.capital.lev[1], 0.04], ["LCR (/10)", last(D.lcr.lcr) / 10, 0.1],
  ];
  ctitle(s, "Actual vs Regulatory Minimum", LM, 1.3, 6.2);
  s.addChart(pres.charts.BAR, [
    { name: "Regulatory minimum", labels: items.map((x) => x[0]), values: items.map((x) => x[2]) },
    { name: "Actual", labels: items.map((x) => x[0]), values: items.map((x) => x[1]) },
  ], opts({ x: LM, y: 1.6, w: 6.2, h: 3.9, barDir: "bar", barGrouping: "clustered", chartColors: [GR, OR], catAxisOrientation: "maxMin",
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0%", valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 0.21, showLegend: true, legendPos: "b", barGapWidthPct: 40 }));
  s.addText("LCR shown divided by 10 to fit the scale (125.6% actual vs 100% minimum).", { x: LM, y: 5.5, w: 6.2, h: 0.26, fontFace: F, fontSize: 9, italic: true, color: "595959", margin: 0, isTextBox: true });
  prose(s, [
    { h: "Analysis" },
    { b: `Solvency is not the binding risk. CET1 headroom of ${((sb.cet1_r - 0.082) * 100).toFixed(1)} pp survives a severe combined credit-and-rates shock with ${last(D.scen.hd).toFixed(1)} pp to spare, and the reverse stress test puts the breaking point at roughly ${D.reverse.mult[2].toFixed(0)}x today's bad-loan ratio.` },
    { b: `Liquidity is the strongest dimension: LCR of ${pct(last(D.lcr.lcr), 1)}, granular deposits and no breach of RBI liquidity-gap tolerances (worst utilisation ${pct(D.gap_util, 0)}).` },
    { b: `Market and interest-rate exposures are modest: earnings-at-risk is about ${pct(D.irr_sum.ear_pct, 0)} of NII and a 200 bp bond sell-off costs ${pct(D.irr_sum.mtm200_pct, 1)} of CET1; the VaR model passes backtesting in the Basel green zone.` },
    { b: "The forward-looking risks are earnings quality and funding: provision coverage is falling, credit cost is normalising, the CASA share is shrinking and loans are outgrowing deposits." },
  ], 6.8, 1.35, 5.9, 4.4, 11.5);
  const wl = D.watch;
  const fmtW = (w) => (w.unit === "%" ? pct(w.value) : w.unit === "Rs cr" ? "Rs " + inr(w.value) + " cr" : (w.value > 0 ? "+" : "") + (w.unit === "bps" ? w.value.toFixed(0) : w.value.toFixed(w.unit === "pp" && Math.abs(w.value) < 1 ? 2 : 1)) + " " + w.unit);
  const rows = [[HDR("Watch list - still Green, moving the wrong way", { align: "left" }), HDR("Value"), HDR("Why it matters", { align: "left" })],
    ...wl.map((w) => [C(w.item), C(fmtW(w), { align: "right", bold: true, color: RED }), C(w.why, { fontSize: 10 })])];
  table(s, rows, LM, 5.95, CW, [4.3, 1.4, 6.7], 10.5, 0.4);
  source(s, "Accompanying Excel workbook (Dashboard, Capital_Stress, Liquidity_Risk, Interest_Rate_Risk sheets)");
}

// ======================================================================= 23. ANNEX: ASSUMPTIONS
{
  const s = page("Annexure");
  title(s, "Annexure - Methodology & Key Assumptions");
  const A = [
    ["Market risk", "Position: Rs 1 crore long in ICICI Bank shares", "VaR scales linearly with position size; the bank's trading VaR is not disclosed"],
    ["", "Confidence 99% / 95%; ES at 97.5%", "Basel market-risk standard; FRTB Expected Shortfall"],
    ["", "Look-back 250 trading days; daily log returns", "Basel minimum one-year observation period"],
    ["", "10-day VaR = 1-day x sqrt(10)", "Basel holding period; assumes i.i.d. returns"],
    ["Interest rate", "Parallel shock of 100 bp; maturity used as repricing date", "Standard earnings-at-risk shock; understates floating-rate repricing"],
    ["", "Modified duration of AFS + FVTPL book: 2.5 years", "Not disclosed; typical for a government-securities book"],
    ["Stress test", "Additional GNPA: 0.5% / 2% / 4% of gross advances", "One year / four years of FY2026 net NPA formation / ~3x current GNPA"],
    ["", "Provision on new NPAs: 60% / 65% / 70%", "Below to near the current PCR of 75.8%"],
    ["", "RWA constant; no profits or contingency provision used", "Conservative simplification"],
    ["", "Tax at FY2026 effective rate (24.3%)", "Tax expense / profit before tax"],
    ["Liquidity", "RBI gap tolerances 5% / 10% / 15% / 20%", "RBI circular of 7 November 2012"],
    ["", "Gap built from loans, investments, deposits, borrowings", "Only lines disclosed by maturity bucket"],
    ["Thresholds", "Regulatory where available; else analyst-set", "Rationale recorded in workbook 'Assumptions' sheet"],
    ["Data", "Standalone, as published; Rs crore", "Basel III and RBI norms apply at standalone level"],
  ];
  const rows = [[HDR("Area", { align: "left" }), HDR("Assumption", { align: "left" }), HDR("Basis / rationale", { align: "left" })],
    ...A.map((r) => [C(r[0], { bold: true }), C(r[1]), C(r[2])])];
  table(s, rows, LM, 1.4, CW, [1.7, 5.0, 5.7], 11, 0.4);
  prose(s, [
    { sh: "Key Formulae" },
    { p: "Gross slippage ratio = additions to NPAs / opening standard advances  |  PCR = 1 - net NPAs / gross NPAs  |  Credit cost = provisions / average net advances  |  LCR = HQLA / net cash outflows over 30 days  |  Earnings-at-risk = Sum of (gap x shock x (1 - bucket mid-point))  |  Historical VaR = -1st percentile of returns  |  Parametric VaR = z x sigma - mu  |  Kupiec LR = -2 ln[(1-p)^(T-x) p^x] + 2 ln[(1-x/T)^(T-x) (x/T)^x]  |  Stressed CET1 = (CET1 - loss after tax) / RWA" },
  ], LM, 7.55, CW, 1.7, 11);
  source(s, "Accompanying Excel workbook (Assumptions sheet) and GUIDE.md");
}

// ======================================================================= 24. ANNEX: RECONCILIATION
{
  const s = page("Annexure");
  title(s, "Annexure - Data Reconciliation");
  const R = [
    ["Core operating profit = NII + other income - opex (FY22-26)", "Press releases", "Recomputed", "Matched, all 5 years"],
    ["PAT, deposits, advances, net worth, total assets, NII (FY22-26)", "Press releases", "AR ten-year table", "Matched (Rs 1 cr rounding)"],
    ["CET1 ratio 16.35% / CRAR 17.18%", "Reported", "Capital / RWA (AR p.172)", "Matched"],
    ["LCR 125.64% (Q4 FY26)", "Reported", "HQLA / net outflows", "Matched"],
    ["PCR 75.8% (FY24-26)", "Reported", "1 - NNPA / GNPA", "Matched on advances basis*"],
    ["GNPA ratio 1.44% / 1.73% (advances)", "Audited results note", "AR NPA schedule", "Matched"],
    ["NPA roll-forward FY25 and FY26", "Opening + adds - reductions", "Reported closing", "Matched (zero difference)"],
    ["Net NPAs Rs 5,459.46 crore", "Audited results", "AR schedule", "Matched"],
    ["Net NPA additions FY26", "Schedule: Rs 76.34 bn", "MD&A: Rs 76.55 bn", "Basis difference*"],
    ["Sector-wise advances and GNPA totals", "Sum of sectors", "Printed totals", "Matched"],
    ["Maturity table vs balance sheet", "Loans, deposits, borrowings", "Balance sheet", "Matched"],
    ["Maturity table investments", "Rs 4,91,219 crore", "Rs 4,92,217 crore", "0.2% gap, explained*"],
    ["Investment categories (HTM/AFS/FVTPL/Subs)", "Sum of categories", "Balance sheet", "Matched"],
    ["Price data: counts, duplicates, ordering", "763 prices / 762 returns", "No gaps or duplicates", "Passed"],
  ];
  const rows = [[HDR("Check", { align: "left" }), HDR("Value A", { align: "left" }), HDR("Value B", { align: "left" }), HDR("Outcome", { align: "left" })],
    ...R.map((r) => [C(r[0]), C(r[1]), C(r[2]), C(r[3], { bold: true, color: r[3].includes("*") ? "9C5700" : "008000" })])];
  table(s, rows, LM, 1.4, CW, [5.0, 2.4, 2.4, 2.6], 10.5, 0.37);
  prose(s, [
    { sh: `Summary: ${D.recon.ok} of ${D.recon.n} automated checks pass in the workbook (Reconciliation sheet).` },
    { r: [{ t: "* Explained differences. ", b: true }, { t: "(1) ICICI reports headline NPA ratios on 'customer assets' (advances plus credit substitutes) but PCR on advances only; recomputing PCR on customer assets gives about 76.3% against 75.8% reported. (2) The NPA schedule is on an advances basis and the MD&A on a customer-assets basis, explaining a Rs 0.21 billion difference in net additions. (3) The maturity note buckets 'investment securities', leaving about Rs 1,000 crore of investments unslotted." }] },
  ], LM, 7.15, CW, 2.1, 11);
  source(s, "ICICI Bank Q4 press releases FY2023-FY2026, audited results Q4 FY2026, Annual Report 2025-26; accompanying Excel workbook");
}

// ======================================================================= 25. SOURCES & DISCLAIMER
{
  const s = page("Annexure");
  title(s, "Sources & Disclaimer");
  prose(s, [
    { p: "This report has been prepared using publicly available information obtained from the following sources:" },
    { b: "ICICI Bank - Annual Report 2025-26; audited financial results and press releases for the quarters ended 31 March 2023 to 31 March 2026; Q4 FY2026 earnings call transcript" },
    { b: "Reserve Bank of India - Financial Stability Report (June 2026), Monetary Policy Statements, Annual Report 2025-26, sectoral deployment of bank credit, Liquidity Risk Management guidelines (2012)" },
    { b: "Ministry of Statistics and Programme Implementation (MoSPI) / PIB - national accounts estimates" },
    { b: "Axis Bank - Q4 FY2026 results; HDFC Bank, Kotak Mahindra Bank and State Bank of India - press coverage of Q4 FY2026 results" },
    { b: "Yahoo Finance - daily share price and index data (ICICIBANK.NS, ^NSEI)" },
    { b: "Basel Committee on Banking Supervision - Basel III framework, FRTB and backtesting standards" },
  ], LM, 1.4, 6.6, 5.0, 11.5);
  prose(s, [
    { p: "https://www.icici.bank.in/about-us/annual/2026" },
    { p: "https://www.icici.bank.in/about-us/news-room" },
    { p: "https://www.rbi.org.in" },
    { p: "https://www.mospi.gov.in" },
    { p: "https://pib.gov.in" },
    { p: "https://www.axis.bank.in" },
    { p: "https://finance.yahoo.com" },
    { p: "https://www.bis.org/bcbs" },
  ], 7.2, 1.45, 5.5, 4.0, 11.5);
  prose(s, [
    { sh: "Disclaimer" },
    { p: "This report has been prepared solely for academic and educational purposes. The analysis and opinions presented are based on publicly available information and are not intended to constitute investment advice or a recommendation to buy, sell, or hold any security. Thresholds, scenarios and assumptions are the author's own and do not represent the views of ICICI Bank or any regulator. While every effort has been made to ensure the accuracy of the information presented, the author assumes no responsibility for any errors or omissions." },
  ], LM, 5.6, CW, 2.4, 11.5);
}

pres.writeFile({ fileName: OUT }).then((f) => console.log("written", f));
