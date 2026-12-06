const pptxgen = require("pptxgenjs");
// Optional: a helper that writes THEME colours into the deck theme. Without it the deck still builds with default theme colours.
let applyTheme = async () => {};
try { ({ applyTheme } = require("./apply_theme.js")); } catch (e) {}

const THEME = {
  name: "Telecom Benchmark",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1B1F24", lt1: "FFFFFF", dk2: "23395B", lt2: "EEF2F6",
    accent1: "C8102E", accent2: "23395B", accent3: "8A96A8", accent4: "2E8B57",
    accent5: "E0A100", accent6: "5B6B7F", hlink: "23395B", folHlink: "5B6B7F",
  },
};
const HEX = { robi: "C8102E", gp: "8A96A8", navy: "23395B", grid: "D9DEE5", muted: "5B6B7F", light: "EEF2F6" };

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.author = "Tamzid Mashrur Ahmed";
pres.title = "Bangladesh mobile operators: peer benchmarking";
const C = pres.SchemeColor;

pres.defineSlideMaster({
  title: "TITLE_DARK",
  background: { color: HEX.navy },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.2, w: 11.7, h: 1.8, fontSize: 40, bold: true, color: C.background1, valign: "bottom" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 4.2, w: 11.7, h: 1.4, fontSize: 18, color: C.background2, valign: "top" }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: "FFFFFF" },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.35, w: 12.1, h: 1.1, fontSize: 28, bold: true, color: C.text2, valign: "top" }, text: "" } },
    { text: { text: "Independent analysis from public data. Not affiliated with any operator.", options: { x: 0.6, y: 7.0, w: 9, h: 0.3, fontSize: 10, color: C.accent6, fontFace: "Calibri" } } },
  ],
  slideNumber: { x: 12.3, y: 7.0, w: 0.5, h: 0.3, fontSize: 10, color: HEX.muted },
});

const axis = {
  catAxisLabelColor: HEX.muted, valAxisLabelColor: HEX.muted,
  catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt", dataLabelFontFace: "+mn-lt", legendFontFace: "+mn-lt",
  catAxisLabelFontSize: 12, valAxisLabelFontSize: 11, dataLabelFontSize: 12, legendFontSize: 12,
  valGridLine: { color: HEX.grid, size: 0.5 }, catGridLine: { style: "none" },
};
function note(slide, text, y = 6.45) {
  slide.addText(text, { x: 0.6, y, w: 12.1, h: 0.45, fontSize: 11, color: C.accent6, italic: true, isTextBox: true, margin: 0 });
}

// 1 Title
let s = pres.addSlide({ masterName: "TITLE_DARK" });
s.addText("Where Robi leads, where it trails: Bangladesh mobile peer benchmark", { placeholder: "title" });
s.addText("Peer benchmarking and revenue scenarios built from public disclosures and BTRC data  |  December 2026\nPrepared by Tamzid Mashrur Ahmed", { placeholder: "body" });

// 2 Executive summary
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("Robi is winning on growth and data adoption; profitability per subscriber is the gap to close", { placeholder: "title" });
const cards = [
  { h: "Where Robi leads", c: HEX.robi, pts: ["36% of industry net adds in Jan-Sep 2026, against a 31% share of the base", "77.5% of subscribers use data vs 58.1% at GP", "Revenue up 7.1% in 9M 2026 after +0.4% in 2025"] },
  { h: "Where Robi trails", c: HEX.navy, pts: ["PAT margin 9.4% vs 18.7% at GP", "Revenue per subscriber BDT 10.7 a month below GP, twice the headline ARPU gap", "Capex intensity 13.0% vs 8.2%"] },
  { h: "What the range looks like", c: HEX.muted, pts: ["FY2026 revenue BDT 105.9-107.5bn (+6.0% to +7.6%)", "FY2027 revenue BDT 104.6-117.6bn across 15 scenarios", "Each 1pp of ARPU growth is worth about BDT 1.1bn"] },
];
cards.forEach((cd, i) => {
  const x = 0.6 + i * 4.1;
  s.addShape(pres.shapes.RECTANGLE, { x, y: 1.7, w: 3.8, h: 3.9, fill: { color: HEX.light }, line: { color: HEX.light }, objectName: `card${i}` });
  s.addShape(pres.shapes.OVAL, { x: x + 0.3, y: 1.95, w: 0.45, h: 0.45, fill: { color: cd.c }, line: { color: cd.c } });
  s.addText(String(i + 1), { x: x + 0.3, y: 1.95, w: 0.45, h: 0.45, align: "center", valign: "middle", fontSize: 16, bold: true, color: C.background1, isTextBox: true, margin: 0 });
  s.addText(cd.h, { x: x + 0.9, y: 1.95, w: 2.8, h: 0.45, fontSize: 18, bold: true, color: C.text2, valign: "middle", isTextBox: true, margin: 0 });
  s.addText(cd.pts.map((p, j) => ({ text: p, options: { bullet: true, breakLine: j < cd.pts.length - 1 } })),
    { x: x + 0.3, y: 2.65, w: 3.3, h: 3.4, fontSize: 15, color: C.text1, valign: "top", paraSpaceAfter: 10, isTextBox: true });
});
note(s, "Facts: company results and BTRC statistics. Ratios and ranges: estimates from the accompanying Excel model. FY2025 unless stated.");

// 3 Market share
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("Robi is taking more than its share of new subscribers: 36% of 2026 net adds vs 31% of the base", { placeholder: "title" });
s.addChart(pres.charts.BAR, [
  { name: "Share of subscribers, Jan 2026", labels: ["Grameenphone", "Robi", "Banglalink", "Teletalk"], values: [0.454, 0.308, 0.201, 0.037] },
  { name: "Share of net additions, Jan-Sep 2026", labels: ["Grameenphone", "Robi", "Banglalink", "Teletalk"], values: [0.506, 0.356, 0.120, 0.018] },
], { x: 0.6, y: 1.6, w: 7.6, h: 4.7, barDir: "col", barGapWidthPct: 60, chartColors: [HEX.gp, HEX.robi],
  showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0%", valAxisLabelFormatCode: "0%", valAxisMaxVal: 0.6, valAxisMinVal: 0,
  showLegend: true, legendPos: "b", ...axis });
s.addText([
  { text: "+1.99m", options: { fontSize: 44, bold: true, color: C.accent1, breakLine: true } },
  { text: "Robi net adds, Jan-Sep 2026 (59.23m in Sep)", options: { fontSize: 14, color: C.text1, breakLine: true } },
  { text: " ", options: { fontSize: 10, breakLine: true } },
  { text: "+4.8pp", options: { fontSize: 44, bold: true, color: C.text2, breakLine: true } },
  { text: "Robi's share of net adds above its share of the base. Banglalink added 0.67m, 8.1pp below its share", options: { fontSize: 14, color: C.text1 } },
], { x: 8.7, y: 1.8, w: 4.0, h: 4.4, valign: "top", isTextBox: true, margin: 0 });
note(s, "Source: BTRC operator subscriber statistics (Jan, Jun, Sep 2026). Operator sums reconcile to the BTRC totals within 0.05m.");

// 4 Peer benchmark
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("Robi leads on data adoption but keeps less profit from each taka of revenue", { placeholder: "title" });
s.addChart(pres.charts.BAR, [
  { name: "Grameenphone", labels: ["Data user penetration", "4G user penetration", "PAT margin", "Capex intensity"], values: [0.581, 0.532, 0.187, 0.082] },
  { name: "Robi", labels: ["Data user penetration", "4G user penetration", "PAT margin", "Capex intensity"], values: [0.775, 0.695, 0.094, 0.130] },
], { x: 0.6, y: 1.6, w: 8.0, h: 4.7, barDir: "col", barGapWidthPct: 60, chartColors: [HEX.gp, HEX.robi],
  showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0%", valAxisLabelFormatCode: "0%", valAxisMaxVal: 0.9,
  showLegend: true, legendPos: "b", ...axis });
s.addText([
  { text: "So what", options: { fontSize: 18, bold: true, color: C.text2, breakLine: true } },
  { text: "Robi's base is more digital: 19.5pp more of its subscribers use data.", options: { bullet: true, breakLine: true } },
  { text: "GP converts revenue to profit at twice Robi's rate (18.7% vs 9.4%).", options: { bullet: true, breakLine: true } },
  { text: "On a standardised basis, EBITDA margins are close (45.3% vs 43.8%), so the profit gap sits mostly below EBITDA: depreciation and financing.", options: { bullet: true } },
], { x: 9.0, y: 1.8, w: 3.7, h: 4.4, fontSize: 14, color: C.text1, valign: "top", paraSpaceAfter: 8, isTextBox: true });
note(s, "Source: FY2025 company results; EBITDA margins from one standardised source (StockAnalysis) because company definitions differ.");

// 5 ARPU gap
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("On a like-for-like basis the revenue-per-subscriber gap is twice the headline ARPU gap", { placeholder: "title" });
const stats = [
  { v: "BDT 5.2", l: "Reported ARPU gap (Robi 145.8 vs GP 151.0), down from BDT 13 in 2024", c: HEX.navy },
  { v: "BDT 10.7", l: "Revenue per average subscriber gap (145.96 vs 156.62 a month)", c: HEX.robi },
  { v: "3.6%", l: "GP's reported ARPU fails to reconcile to its revenue; Robi's reconciles within 0.1%", c: HEX.muted },
];
stats.forEach((st, i) => {
  const x = 0.6 + i * 4.1;
  s.addShape(pres.shapes.RECTANGLE, { x, y: 1.75, w: 3.8, h: 2.7, fill: { color: HEX.light }, line: { color: HEX.light }, objectName: `stat${i}` });
  s.addText(st.v, { x: x + 0.3, y: 1.95, w: 3.2, h: 1.0, fontSize: 40, bold: true, color: st.c, isTextBox: true, margin: 0 });
  s.addText(st.l, { x: x + 0.3, y: 3.0, w: 3.2, h: 1.3, fontSize: 14, color: C.text1, valign: "top", isTextBox: true, margin: 0 });
});
s.addText([
  { text: "Validation step: ", options: { bold: true } },
  { text: "implied revenue = ARPU x average subscribers x 12. Robi: BDT 99.8bn vs 99.9bn reported. GP: BDT 152.4bn vs 158.1bn reported, so GP's ARPU likely excludes some revenue lines. Before this comparison reaches management, confirm both definitions with Finance." },
], { x: 0.6, y: 4.75, w: 12.1, h: 1.3, fontSize: 15, color: C.text1, valign: "top", isTextBox: true, margin: 0 });
note(s, "Source: FY2025 company reports. Revenue per subscriber uses average of opening and closing subscribers (estimate).");

// 6 Scenarios
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("FY2026 revenue should land at BDT 106-107bn; FY2027 spans BDT 105-118bn across growth scenarios", { placeholder: "title" });
s.addChart(pres.charts.BAR, [
  { name: "Revenue (BDT bn)", labels: ["FY2025 actual", "FY2026 low", "FY2026 base", "FY2026 high"], values: [99.9, 105.9, 106.7, 107.5] },
], { x: 0.6, y: 1.6, w: 5.6, h: 4.6, barDir: "col", barGapWidthPct: 50, chartColors: [HEX.gp, HEX.robi, HEX.robi, HEX.robi],
  showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0", valAxisMinVal: 90, valAxisMaxVal: 110,
  showLegend: false, showTitle: true, title: "Robi revenue, BDT bn", titleFontSize: 14, titleColor: HEX.navy, titleFontFace: "+mn-lt", ...axis });
const hdr = (t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: HEX.navy }, align: "center" } });
const cell = (t, hi) => ({ text: t, options: { align: "center", fill: { color: hi ? "F6D5DA" : "FFFFFF" } } });
const grid = [
  [hdr("Subs growth \\ ARPU growth"), hdr("-2%"), hdr("0%"), hdr("+2%"), hdr("+4%"), hdr("+6%")],
  [hdr("0%"), cell("104.6"), cell("106.7"), cell("108.8"), cell("111.0"), cell("113.1")],
  [hdr("+2%"), cell("106.7"), cell("108.8"), cell("111.0", true), cell("113.2"), cell("115.4")],
  [hdr("+4%"), cell("108.8"), cell("111.0"), cell("113.2"), cell("115.4"), cell("117.6")],
];
s.addText("FY2027 revenue sensitivity, BDT bn (from FY2026 base of 106.7)", { x: 6.6, y: 1.6, w: 6.1, h: 0.4, fontSize: 14, bold: true, color: C.text2, isTextBox: true, margin: 0 });
s.addTable(grid, { x: 6.6, y: 2.1, w: 6.1, colW: [1.6, 0.9, 0.9, 0.9, 0.9, 0.9], fontSize: 13, color: HEX.navy, border: { type: "solid", pt: 0.5, color: HEX.grid }, rowH: 0.45 });
s.addText([
  { text: "Moving ARPU growth by 2pp shifts revenue by about BDT 2.1bn, the same as 2pp of subscriber growth. With 77.5% of the base already on data, ARPU may be the cheaper lever (hypothesis to test).", options: { bullet: true, breakLine: true } },
  { text: "Q4 2026 growth assumptions: 3%, 6% and 9% YoY (9M 2026 ran at 7.1%).", options: { bullet: true } },
], { x: 6.6, y: 4.3, w: 6.1, h: 1.9, fontSize: 14, color: C.text1, valign: "top", paraSpaceAfter: 6, isTextBox: true });
note(s, "Hypotheses, not forecasts. FY2026 = 9M 2026 actual (BDT 79.3bn) + Q4 scenario. FY2027 = FY2026 x (1 + subscriber growth) x (1 + ARPU growth).");

// 7 Next steps
s = pres.addSlide({ masterName: "CONTENT" });
s.addText("Three questions to settle before these numbers go into a management discussion", { placeholder: "title" });
const qs = [
  ["Definitions", "Align ARPU and subscriber definitions across operators with Finance, so the like-for-like gap is agreed before it is quoted."],
  ["Below-EBITDA gap", "Split the PAT margin gap into depreciation, financing and tax to show which part management can act on."],
  ["ARPU levers", "Test which offers lift ARPU without slowing net adds, then rerun the FY2027 grid with those assumptions."],
];
qs.forEach((q, i) => {
  const y = 1.7 + i * 1.5;
  s.addShape(pres.shapes.OVAL, { x: 0.6, y, w: 0.8, h: 0.8, fill: { color: i === 0 ? HEX.robi : HEX.navy }, line: { color: i === 0 ? HEX.robi : HEX.navy } });
  s.addText(String(i + 1), { x: 0.6, y, w: 0.8, h: 0.8, align: "center", valign: "middle", fontSize: 22, bold: true, color: C.background1, isTextBox: true, margin: 0 });
  s.addText([
    { text: q[0], options: { fontSize: 18, bold: true, color: C.text2, breakLine: true } },
    { text: q[1], options: { fontSize: 15, color: C.text1 } },
  ], { x: 1.7, y: y - 0.05, w: 11.0, h: 1.2, valign: "top", isTextBox: true, margin: 0 });
});
note(s, "Workbook: Telecom_Peer_Benchmark_Model.xlsx (inputs, ratios, validation checks, scenarios, sources).");

(async () => {
  await pres.writeFile({ fileName: "Telecom_Peer_Benchmark_Deck.pptx" });
  await applyTheme("Telecom_Peer_Benchmark_Deck.pptx", THEME);
  console.log("done");
})();
