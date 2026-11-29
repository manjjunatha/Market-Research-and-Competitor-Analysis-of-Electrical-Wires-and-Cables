// 12-slide deck: Market Research and Competitor Analysis of Electrical Wires and Cables
const pptxgen = require("pptxgenjs");
const fs = require("fs");
const SK = "/root/.claude/skills/synced/012d41ad-c383-4c08-bb30-21c524a27807_463e4c4b-a68d-4b6a-9065-d4cf1914a8f9/pptx";
const { applyTheme } = require(SK + "/scripts/apply_theme.js");
const D = JSON.parse(fs.readFileSync("/home/claude/build/deck_data.json"));
const OUT = "/home/claude/build/outputs/Wires_Cables_Deck.pptx";

const THEME = {
  name: "Copper Charcoal", headFontFace: "Cambria", bodyFontFace: "Calibri",
  colors: { dk1: "1F2328", lt1: "FFFFFF", dk2: "2F3B45", lt2: "F3F4F5", accent1: "C0661B", accent2: "12997F",
            accent3: "2B6CD4", accent4: "C2185B", accent5: "7E57C2", accent6: "7A8500", hlink: "2B6CD4", folHlink: "7E57C2" } };
const HEX = THEME.colors;
const CO = { "Polycab": HEX.accent1, "KEI": HEX.accent3, "RR Kabel": HEX.accent2, "Havells": HEX.accent4, "Finolex": HEX.accent5, "Ultravolt": HEX.accent6 };

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.author = "Manjunatha P"; pres.title = "Market Research and Competitor Analysis of Electrical Wires and Cables";
const C = pres.SchemeColor;

// ---------- helpers
const inr = (x) => { x = Math.round(x); const s = String(x); if (s.length <= 3) return s;
  let head = s.slice(0, -3), tail = s.slice(-3); const parts = []; while (head.length > 2) { parts.unshift(head.slice(-2)); head = head.slice(0, -2); }
  if (head) parts.unshift(head); return parts.join(",") + "," + tail; };
const pct = (x, d = 1) => (x * 100).toFixed(d) + "%";
const cr = (x) => "₹" + inr(x) + " Cr";

// ---------- layouts
pres.defineSlideMaster({
  title: "DARK", background: { color: HEX.dk2 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 1.35, w: 8.8, h: 1.5, fontSize: 34, bold: true, color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.6, y: 3.05, w: 8.8, h: 1.3, fontSize: 16, color: "F3D9C2", valign: "top", align: "left", margin: 0 }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT", background: { color: HEX.lt1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.28, w: 9.0, h: 0.75, fontSize: 22, bold: true, color: C.text2, valign: "top", align: "left", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "src", type: "body", x: 0.5, y: 5.17, w: 8.3, h: 0.3, fontSize: 9, color: "5B636B", valign: "middle", margin: 0 }, text: "" } },
  ],
  slideNumber: { x: 9.1, y: 5.17, w: 0.4, h: 0.3, fontSize: 9, color: "5B636B", align: "right" },
});

const chartText = { catAxisLabelColor: "5B636B", valAxisLabelColor: "5B636B", catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
  dataLabelFontFace: "+mn-lt", legendFontFace: "+mn-lt", catAxisLabelFontSize: 11, valAxisLabelFontSize: 10, dataLabelFontSize: 10,
  dataLabelColor: HEX.dk1, legendFontSize: 10, legendColor: "5B636B" };
const grid = () => ({ valGridLine: { color: "E3E6E8", size: 0.75 }, catGridLine: { style: "none" } });

function content(sec, title, src) {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: sec });
  s.addText(title, { placeholder: "title" });
  if (src) s.addText("Source: " + src, { placeholder: "src" });
  return s;
}
function card(s, x, y, w, h, head, body, color, objectName) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: HEX.lt2 }, line: { color: HEX.lt2 }, objectName });
  s.addShape(pres.shapes.OVAL, { x: x + 0.18, y: y + 0.2, w: 0.32, h: 0.32, fill: { color }, line: { color } });
  s.addText(head, { x: x + 0.6, y: y + 0.14, w: w - 0.75, h: 0.42, fontSize: 15, bold: true, color: C.text2, margin: 0, valign: "middle", isTextBox: true });
  s.addText(body, { x: x + 0.18, y: y + 0.65, w: w - 0.36, h: h - 0.8, fontSize: 12, color: C.text1, margin: 0, valign: "top", isTextBox: true });
}

// ================= 1. Title
pres.addSection({ title: "Opening" });
let s = pres.addSlide({ masterName: "DARK", sectionTitle: "Opening" });
s.addText("Market Research and Competitor Analysis of Electrical Wires and Cables", { placeholder: "title" });
s.addText([
  { text: "Verdict: Polycab's lead is safe in scale, exposed at the retail house-wire counter — and ", options: {} },
  { text: Math.round(D.pc_pm) + " pp of its " + pct(D.pc_g, 0) + " Q2 FY27 growth is copper, not volume.", options: { bold: true } },
  { text: "\nManjunatha P · Sales & Business Development portfolio project · data checked 29 Nov 2026", options: { fontSize: 12, color: "C9CDD1", breakLine: false } },
], { placeholder: "body" });
s.addNotes("One-line verdict up front. Everything in this deck comes from the Excel model Wires_Cables_Competitor_Model.xlsx.");

// ================= 2. Executive summary
pres.addSection({ title: "Summary" });
s = content("Summary", "Polycab's lead is real, but growth is mostly price and the retail counter is the weak flank",
  "Wires_Cables_Competitor_Model.xlsx, tabs 4_Analysis §A, §B, §F");
card(s, 0.5, 1.2, 2.85, 2.05, "Safe", `${pct(D.pc_share_peer)} of five listed peers' W&C sales; ${D.pc_x.toFixed(1)}x the next player; ${(D.pc_os_lo*100).toFixed(0)}–${(D.pc_os_hi*100).toFixed(0)}% of the organised market.`, HEX.accent2, "cardSafe");
card(s, 3.575, 1.2, 2.85, 2.05, "Exposed", `Retail house wires: Polycab's volume engine, and Ultravolt's first target via ${inr(D.uv_ubs)}+ UBS outlets.`, HEX.accent1, "cardExposed");
card(s, 6.65, 1.2, 2.85, 2.05, "Biggest risk", `Reading copper inflation as share gain: ~${Math.round(D.pc_pm)} pp of ${pct(D.pc_g, 0)} Q2 FY27 growth is price/mix; volume only ${Math.round(D.pc_vlo*100)}–${Math.round(D.pc_vhi*100)}%.`, HEX.accent4, "cardRisk");
s.addText("Three actions for a Karnataka sales officer next quarter", { x: 0.5, y: 3.45, w: 9, h: 0.35, fontSize: 14, bold: true, color: C.text2, margin: 0, isTextBox: true });
s.addText([
  { text: "Track coils sold per dealer, not just rupees", options: { bullet: { type: "number" }, breakLine: true } },
  { text: "Defend counters near cement / UBS outlets first: weekly visits, stocking norms, channel finance", options: { bullet: { type: "number" }, breakLine: true } },
  { text: "Enrol every active electrician on Polycab Experts; request a Utkarsh batch for Mangalore–Udupi", options: { bullet: { type: "number" } } },
], { x: 0.5, y: 3.82, w: 9, h: 1.25, fontSize: 14, color: C.text1, margin: 0, paraSpaceAfter: 4, valign: "top", isTextBox: true });

// ================= 3. Market
pres.addSection({ title: "Market" });
s = content("Market", "The market nearly doubles by FY31 and branded players take a bigger slice",
  "Industry report in an IPO RHP via Multibagg (secondary); model 4_Analysis §C");
s.addChart(pres.charts.BAR, [
  { name: "Organised (branded)", labels: ["FY26", "FY31 (projected)"], values: [Math.round(D.mkt26 * D.org26), Math.round(D.mkt31 * D.org31)] },
  { name: "Unorganised", labels: ["FY26", "FY31 (projected)"], values: [Math.round(D.mkt26 * (1 - D.org26)), Math.round(D.mkt31 * (1 - D.org31))] },
], { x: 0.4, y: 1.1, w: 5.4, h: 3.95, barDir: "col", barGrouping: "stacked", chartColors: [HEX.accent1, "B9BEC3"], barGapWidthPct: 70,
     showValue: true, dataLabelPosition: "ctr", dataLabelFormatCode: "#,##0", ...chartText, dataLabelColor: "FFFFFF",
     showLegend: true, legendPos: "b", valAxisLabelFormatCode: "#,##0", showValAxisTitle: true, valAxisTitle: "₹ crore", valAxisTitleColor: "5B636B", valAxisTitleFontSize: 10, ...grid() });
const stats = [[cr(D.mkt26), "Total market, FY26"], [cr(D.mkt31), "Projected, FY31 (" + pct(D.mkt_cagr) + " a year)"], [pct(D.org19) + " → " + pct(D.org31), "Branded share, FY19 → FY31P"]];
stats.forEach((t, i) => {
  s.addText(t[0], { x: 6.15, y: 1.2 + i * 1.28, w: 3.35, h: 0.6, fontSize: 26, bold: true, color: C.accent1, margin: 0, fontFace: "Cambria", isTextBox: true });
  s.addText(t[1], { x: 6.15, y: 1.78 + i * 1.28, w: 3.35, h: 0.35, fontSize: 12, color: "5B636B", margin: 0, isTextBox: true });
});

// ================= 4. Players table
s = content("Market", "Six players: five listed incumbents and one cash-rich new entrant",
  "Company results FY26–Q2 FY27 (mix of primary & secondary); model 3_Matrix. *Share of 5 listed peers' TTM W&C, not market share");
const hdrO = { bold: true, color: "FFFFFF", fill: { color: HEX.dk2 }, fontSize: 12 };
const rows = [[{ text: "Brand", options: hdrO }, { text: "FY26 revenue", options: hdrO }, { text: "FY26 W&C", options: hdrO }, { text: "H1 FY27 W&C growth", options: hdrO }, { text: "Peer share*", options: hdrO }, { text: "Focus", options: hdrO }]];
const focus = { "Polycab": "Full range, EHV to house wire", "KEI": "EHV & power cables; retail rising", "RR Kabel": "House wires; top exporter", "Havells": "Premium consumer brand", "Finolex": "House & agri wires, OFC" };
D.peer.forEach(([co, ttm, sh, g, fy]) => rows.push([{ text: co, options: { bold: true, color: CO[co] } }, cr(D.fy26[co]), cr(fy), pct(g), pct(sh), focus[co]]));
rows.push([{ text: "Ultravolt", options: { bold: true, color: CO.Ultravolt } }, "—", "—", "—", "—", "Launched 3 Sep 2026; " + cr(D.uv_inv)]);
s.addTable(rows, { x: 0.5, y: 1.15, w: 9.0, colW: [1.25, 1.45, 1.35, 1.45, 1.15, 2.35], fontSize: 12, color: HEX.dk1, border: { type: "solid", pt: 0.5, color: "D5D9DC" },
  rowH: 0.47, valign: "middle", align: "left", fill: { color: "FFFFFF" } });

// ================= 5. CAGR
pres.addSection({ title: "Growth" });
s = content("Growth", "Every listed leader grew faster than the industry; Polycab fastest at 24% a year",
  "Motilal Oswal via Business Today, 18 Jun 2026 (secondary). Finolex not in source set");
s.addChart(pres.charts.BAR, [{ name: "Revenue CAGR FY22–26", labels: ["Polycab", "KEI", "RR Kabel", "Havells", "Industry"], values: [0.24, 0.21, 0.21, 0.17, D.ind_cagr] }],
  { x: 0.4, y: 1.1, w: 6.0, h: 3.95, barDir: "col", chartColors: [HEX.accent1, HEX.accent3, HEX.accent2, HEX.accent4, "8C939A"], showValue: true,
    dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0%", valAxisLabelFormatCode: "0%", valAxisMaxVal: 0.3, showLegend: false, barGapWidthPct: 60, ...chartText, ...grid() });
s.addText([
  { text: "1.4–1.9x", options: { fontSize: 30, bold: true, color: C.accent1, fontFace: "Cambria", breakLine: true } },
  { text: "industry growth for the four listed leaders, FY22–26", options: { fontSize: 13, color: "5B636B", breakLine: true } },
  { text: " ", options: { fontSize: 8, breakLine: true } },
  { text: `In FY26 Polycab's domestic volume grew ${Math.round(D.pc_vol26*100)}% vs ${Math.round(D.ind_vol26*100)}% for the industry — the source of its 3–4 pp share gain.`, options: { fontSize: 13, color: C.text1 } },
], { x: 6.7, y: 1.4, w: 2.8, h: 3.3, margin: 0, valign: "top", isTextBox: true });

// ================= 6. Quarterly
s = content("Growth", "Quarterly W&C sales: Polycab added more in a year than Finolex sells in a quarter",
  "Company results filings; derived quarters flagged in model tab 2_Quarterly_Panel. Segment definitions differ by company");
const coList = ["Polycab", "KEI", "RR Kabel", "Havells", "Finolex"];
s.addChart(pres.charts.LINE, coList.map(co => ({ name: co, labels: D.qlabels, values: D.quarterly[co] })),
  { x: 0.4, y: 1.1, w: 9.2, h: 3.95, lineSize: 2, lineDataSymbol: "circle", lineDataSymbolSize: 6, chartColors: coList.map(c => CO[c]), showValue: false,
    showLegend: true, legendPos: "r", valAxisLabelFormatCode: "#,##0", showValAxisTitle: true, valAxisTitle: "W&C revenue, ₹ crore", valAxisTitleColor: "5B636B", valAxisTitleFontSize: 10,
    ...chartText, ...grid() });

// ================= 7. Value vs volume
s = content("Growth", `Growth flipped to price: ~${Math.round(D.pc_pm)} pp of Polycab's ${pct(D.pc_g, 0)} Q2 FY27 growth is price and mix`,
  "Polycab: NSE call transcript Q2 FY27 (primary); others: results & call summaries. Volume ranges read as midpoints (assumption). Model 4_Analysis §B");
const vvl = D.vvrows.map(r => r[0]);
s.addChart(pres.charts.BAR, [
  { name: "Volume growth (midpoint)", labels: vvl, values: D.vvrows.map(r => +(r[2]).toFixed(3)) },
  { name: "Price / mix effect", labels: vvl, values: D.vvrows.map(r => +(r[3]).toFixed(3)) },
], { x: 0.4, y: 1.1, w: 6.1, h: 3.95, barDir: "bar", barGrouping: "stacked", catAxisOrientation: "maxMin", chartColors: [HEX.accent3, HEX.accent1], showValue: true, dataLabelPosition: "ctr",
     dataLabelFormatCode: "0%", dataLabelColor: "FFFFFF", valAxisLabelFormatCode: "0%", valAxisMaxVal: 0.6, showLegend: true, legendPos: "b", barGapWidthPct: 55, ...chartText, dataLabelColor: "FFFFFF", ...grid() });
s.addText([
  { text: pct(D.pc_pm_share, 0), options: { fontSize: 36, bold: true, color: C.accent1, fontFace: "Cambria", breakLine: true } },
  { text: "of Polycab's Q2 FY27 W&C growth was price and mix (range " + Math.round(D.pc_pm_lo) + "–" + Math.round(D.pc_pm_hi) + " pp)", options: { fontSize: 13, color: "5B636B", breakLine: true } },
  { text: " ", options: { fontSize: 8, breakLine: true } },
  { text: "A year earlier only about a third of growth was price (Havells Q2 FY25, RR Kabel Q3 FY26). If copper falls, reported growth falls with it.", options: { fontSize: 13, color: C.text1 } },
], { x: 6.75, y: 1.3, w: 2.75, h: 3.6, margin: 0, valign: "top", isTextBox: true });

// ================= 8. Channel strength
pres.addSection({ title: "Competition" });
s = content("Competition", "Channel strength: Polycab has reach, RR Kabel has electricians, Ultravolt has cement dealers",
  "Polycab AR 2025-26 (primary); KEI Q2 FY27; Eastern Financiers note (RR, secondary); company websites; Aditya Birla Group. NOT FOUND = not disclosed");
const h2 = { bold: true, color: "FFFFFF", fill: { color: HEX.dk2 }, fontSize: 12 };
const ch = [[{ text: "Brand", options: h2 }, { text: "Dealers / distributors", options: h2 }, { text: "Retail reach", options: h2 }, { text: "Electrician / loyalty programme", options: h2 }],
  [{ text: "Polycab", options: { bold: true, color: CO.Polycab } }, inr(D.pc_dealers) + "+ (FY25: " + inr(D.pc_dealers25) + "+)", inr(D.pc_outlets) + "+ outlets (FY25: " + inr(D.pc_outlets25) + ")", "Experts app " + inr(D.pc_experts) + "+; Utkarsh " + inr(D.pc_utkarsh) + "+ trained"],
  [{ text: "KEI", options: { bold: true, color: CO.KEI } }, inr(D.kei_dealers) + " active dealers", "Dealer share " + pct(D.kei_d27) + " of sales", "NOT FOUND"],
  [{ text: "RR Kabel", options: { bold: true, color: CO["RR Kabel"] } }, "NOT FOUND", "NOT FOUND", "RR Connect, 5.8 lakh+ electricians (secondary)"],
  [{ text: "Havells", options: { bold: true, color: CO.Havells } }, "~18,000 dealers (all products)", "Exclusive Galaxy stores", "NOT FOUND (scheme-level only)"],
  [{ text: "Finolex", options: { bold: true, color: CO.Finolex } }, "600 distributors", "2,00,000+ retailers (undated)", "NOT FOUND"],
  [{ text: "Ultravolt", options: { bold: true, color: CO.Ultravolt } }, "New network", "Target " + inr(D.uv_ret) + "+ retailers + " + inr(D.uv_ubs) + "+ UBS outlets", "None found"]];
s.addTable(ch, { x: 0.5, y: 1.15, w: 9.0, colW: [1.2, 2.3, 2.7, 2.8], fontSize: 11.5, color: HEX.dk1, border: { type: "solid", pt: 0.5, color: "D5D9DC" }, rowH: 0.47, valign: "middle", fill: { color: "FFFFFF" } });
s.addText("Watch: Polycab's reported dealer and outlet counts fell vs FY25 — check whether definitions changed before quoting.", { x: 0.5, y: 4.6, w: 9, h: 0.4, fontSize: 12, italic: true, color: C.accent1, margin: 0, isTextBox: true });

// ================= 9. Positioning map
s = content("Competition", "Ultravolt enters the crowded retail-led corner where Havells, Finolex and RR Kabel already sit",
  "ASSUMPTION: author's judgement from 3_Matrix; Ultravolt price not observed (hollow marker). Validate with shop-survey prices");
s.addImage({ path: "/home/claude/build/charts/c5_positioning.png", x: 0.5, y: 1.05, w: 5.0, h: 3.94, altText: "Positioning map of six wire brands by price and channel" });
card(s, 5.85, 1.15, 3.65, 1.75, "What the map says", "Polycab sits in the middle on both axes — it can be undercut on price at the counter and out-premiumed by Havells.", HEX.accent1, "mapSays");
card(s, 5.85, 3.1, 3.65, 1.85, "How to prove it", "Replace judgement with observed prices: a 90 m coil of 1.5 sq mm FR wire, five brands, ten shops (tab 5_Survey).", HEX.accent2, "mapProve");

// ================= 10. Ultravolt scenarios
s = content("Competition", `Ultravolt threat: about ${cr(D.risk[1])} a year at risk in the base case — small in rupees, real at the counter`,
  "Model 4_Analysis §F. ALL DRIVERS ARE ASSUMPTIONS: capture share 1/3/5% (stretch 10%), share from Polycab 20/30/40%, organised growth 10/13/15%");
s.addChart(pres.charts.BAR, [{ name: "Polycab revenue at risk (₹ Cr p.a.)", labels: ["Low", "Base", "High", "Stretch 10%"], values: D.risk.map(v => Math.round(v)) }],
  { x: 0.4, y: 1.1, w: 5.6, h: 3.95, barDir: "col", chartColors: ["E0B48A", HEX.accent1, "8A4512", "B9BEC3"], showValue: true, dataLabelPosition: "outEnd",
    dataLabelFormatCode: "₹#,##0", valAxisLabelFormatCode: "#,##0", showLegend: false, barGapWidthPct: 55, showValAxisTitle: true, valAxisTitle: "₹ crore a year", valAxisTitleColor: "5B636B", valAxisTitleFontSize: 10, ...chartText, ...grid() });
s.addText([
  { text: pct(D.riskp[1]), options: { fontSize: 34, bold: true, color: C.accent1, fontFace: "Cambria", breakLine: true } },
  { text: "of Polycab's TTM W&C sales at risk in the base case (" + pct(D.riskp[2]) + " high)", options: { fontSize: 13, color: "5B636B", breakLine: true } },
  { text: " ", options: { fontSize: 8, breakLine: true } },
  { text: "Biggest lever: how much share Ultravolt captures (" + cr(D.sens[0][1]) + " swing). The real threat is price schemes to retailers and electricians, not lost rupees.", options: { fontSize: 13, color: C.text1 } },
], { x: 6.3, y: 1.3, w: 3.2, h: 3.6, margin: 0, valign: "top", isTextBox: true });

// ================= 11. Ground check (not done)
pres.addSection({ title: "Next steps" });
s = content("Next steps", "Next step: a 10-shop ground check in Mangalore and Udupi to replace judgement with prices",
  "Survey not yet done — no result in this deck relies on it. Survey sheet with formulas: model tab 5_Survey");
const qs = ["Which wire brand sells most here? Which is second?", "Which brand does the electrician ask for, and why?",
  "Today's price of a 90 m coil, 1.5 sq mm FR wire, for five brands", "Credit days offered, and by which brand", "Has anyone offered Ultravolt? At what price?"];
qs.forEach((q, i) => {
  const y = 1.2 + i * 0.74;
  s.addShape(pres.shapes.OVAL, { x: 0.5, y, w: 0.5, h: 0.5, fill: { color: HEX.accent1 }, line: { color: HEX.accent1 } });
  s.addText(String(i + 1), { x: 0.5, y, w: 0.5, h: 0.5, fontSize: 16, bold: true, color: "FFFFFF", align: "center", valign: "middle", margin: 0, isTextBox: true });
  s.addText(q, { x: 1.2, y, w: 4.6, h: 0.5, fontSize: 14, color: C.text1, valign: "middle", margin: 0, isTextBox: true });
});
card(s, 6.15, 1.2, 3.35, 3.65, "What it will settle", "• Price axis of the positioning map\n• Whether Ultravolt is already on Karnataka counters\n• Which brand electricians actually ask for\n• Credit terms — the hidden price", HEX.accent2, "surveyWhy");

// ================= 12. Recommendations, risks, sources
s = content("Next steps", "Recommendations, risks to this view, and sources", null);
card(s, 0.5, 1.1, 4.4, 2.55, "Do next quarter", "1. Measure coils per dealer, not only rupees\n2. Defend counters near cement / UBS outlets first\n3. Enrol electricians on Experts; Utkarsh batch for Mangalore–Udupi", HEX.accent1, "recs");
card(s, 5.1, 1.1, 4.4, 2.55, "What could make this wrong", "• Volume ranges are midpoints of management words\n• Several figures are secondary — verify in filings\n• Ultravolt scenarios and map are judgement\n• Segment definitions differ across companies", HEX.accent4, "risks");
s.addText([
  { text: "Sources: ", options: { bold: true } },
  { text: "Polycab Annual Report 2025-26 and Q1/Q2 FY27 results; KEI Q1 FY27 call transcript & Q2 FY27 results; RR Kabel Q1 FY27 call transcript, FY26 directors' report & Q2 FY27 results; Havells Q4 FY26 Information Update & NSE call transcript, Q1/Q2 FY27 results; Finolex Q1/Q2 FY27 results; Aditya Birla Group (Ultravolt); IPO RHP industry data via Multibagg; Motilal Oswal via Business Today. Every number, URL and Primary/Secondary flag: model tab 1_Facts. Not investment advice." },
], { x: 0.5, y: 3.85, w: 9.0, h: 1.2, fontSize: 10.5, color: "5B636B", margin: 0, valign: "top", isTextBox: true });

(async () => {
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("written", OUT);
})();
