// build_deck.js – Inclusive Digital KPR deck, v2 design (pptxgenjs, structured)
// Run: PPTX_SKILL=<pptx skill dir> node deck/build_deck.js
const path = require("path");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const R = require("../outputs/results.json");
const CD = require("../outputs/chart_data.json");
const NOTES = require("./notes.json");
const RES = R.results;
const ART = (f) => path.join(__dirname, "art", f);

const THEME = {
  name: "Inclusive KPR", headFontFace: "Calibri", bodyFontFace: "Calibri",
  colors: { dk1: "0B1F33", lt1: "FFFFFF", dk2: "5A6878", lt2: "F4F6F9",
    accent1: "C8553D", accent2: "2A9D8F", accent3: "F2A600", accent4: "257DE0",
    accent5: "D6409F", accent6: "F2CC8F", hlink: "257DE0", folHlink: "6A4CE2" },
};
const HEX = THEME.colors;
const MODEL_COL = { LogReg: "C8553D", DecisionTree: "F2A600", RandomForest: "00B894", GradBoost: "257DE0", MLP: "D6409F" };
const MODELS = ["LogReg", "DecisionTree", "RandomForest", "GradBoost", "MLP"];
const MLAB = { LogReg: "Logistic Regression", DecisionTree: "Decision Tree", RandomForest: "Random Forest", GradBoost: "Gradient Boosting", MLP: "MLP Neural Net" };
const SECTIONS = ["Context", "Data", "Models", "Results", "Wrap-up"];
const GRID = "E6EAEF";
const LIGHT_ON_DARK = "C9D6E2", MUTED_ON_DARK = "8FA5B8", PEACH = "F4B9A6", SAND = "F2CC8F";

const pct = (v, d = 1) => (v * 100).toFixed(d) + "%";
const f3 = (v) => Number(v).toFixed(3);
const iconCache = {};
async function icon(name, color, size = 256) {
  const k = name + color; if (iconCache[k]) return iconCache[k];
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(fa[name], { color: "#" + color, size: String(size) }));
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return (iconCache[k] = "image/png;base64," + buf.toString("base64"));
}

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
  pres.title = "Inclusive Digital KPR – Predicting Informal-Sector Mortgage Credit Risk";
  pres.author = "Individual Project – Introduction to Data Science for Economists";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  const C = pres.SchemeColor;

  // ---------------- layouts ----------------
  pres.defineSlideMaster({
    title: "COVER", background: { path: ART("title_bg.png") },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.75, y: 2.15, w: 6.6, h: 1.9, fontSize: 50, bold: true, color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.75, y: 4.25, w: 4.9, h: 1.1, fontSize: 19, color: LIGHT_ON_DARK, valign: "top", align: "left", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "CLOSING", background: { path: ART("closing_bg.png") },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.75, y: 1.6, w: 6.6, h: 1.3, fontSize: 46, bold: true, color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.75, y: 3.1, w: 5.6, h: 1.3, fontSize: 19, color: LIGHT_ON_DARK, valign: "top", align: "left", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "DARK", background: { path: ART("dark_bg.png") },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.72, w: 12.1, h: 0.65, fontSize: 30, bold: true, color: C.background1, valign: "top", align: "left", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.6, y: 1.38, w: 12.1, h: 0.4, fontSize: 15, color: LIGHT_ON_DARK, valign: "top", align: "left", margin: 0 }, text: "" } },
      { text: { text: "Inclusive Digital KPR  ·  Introduction to Data Science for Economists", options: { x: 0.6, y: 7.05, w: 8, h: 0.3, fontSize: 10, color: MUTED_ON_DARK, margin: 0 } } },
    ],
    slideNumber: { x: 12.2, y: 7.05, w: 0.5, h: 0.3, fontSize: 10, color: MUTED_ON_DARK, align: "right" },
  });
  pres.defineSlideMaster({
    title: "CONTENT", background: { color: C.background2 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.72, w: 12.1, h: 0.65, fontSize: 30, bold: true, color: C.text1, valign: "top", align: "left", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.6, y: 1.38, w: 12.1, h: 0.4, fontSize: 15, color: C.text2, valign: "top", align: "left", margin: 0 }, text: "" } },
      { text: { text: "Inclusive Digital KPR  ·  Introduction to Data Science for Economists", options: { x: 0.6, y: 7.05, w: 8, h: 0.3, fontSize: 10, color: C.text2, margin: 0 } } },
    ],
    slideNumber: { x: 12.2, y: 7.05, w: 0.5, h: 0.3, fontSize: 10, color: C.text2, align: "right" },
  });

  // ---------------- helpers ----------------
  const T = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, margin: 0, fontSize: 14, color: C.text1, valign: "top" }, o));
  const shadow = () => ({ type: "outer", color: "0B1F33", opacity: 0.10, blur: 10, offset: 2, angle: 90 });
  const card = (s, x, y, w, h, o = {}) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x, y, w, h, rectRadius: o.r ?? 0.14, fill: { color: o.fill ?? C.background1, transparency: o.transparency ?? 0 },
    line: o.line ? { color: o.line, width: 1 } : { color: o.fill ?? C.background1, width: 0 }, shadow: o.flat ? undefined : shadow(), objectName: o.name ?? "card" });
  const dot = async (s, x, y, d, ic, bg = C.accent1, fg = "FFFFFF") => {
    s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: bg }, line: { color: bg, width: 0 }, objectName: "icon-dot" });
    s.addImage({ data: await icon(ic, fg), x: x + d * 0.26, y: y + d * 0.26, w: d * 0.48, h: d * 0.48, objectName: "icon" });
  };
  const tracker = (s, secIdx, dark) => {
    const x0 = 7.55, w = 1.03;
    SECTIONS.forEach((n, i) => {
      const x = x0 + i * w, on = i === secIdx;
      if (on) s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 0.3, w: w - 0.08, h: 0.32, rectRadius: 0.16, fill: { color: C.accent1 }, line: { color: C.accent1, width: 0 }, objectName: "tracker-on" });
      T(s, `${i + 1} ${n}`, { x, y: 0.3, w: w - 0.08, h: 0.32, fontSize: 10, bold: on, align: "center", valign: "middle", color: on ? C.background1 : (dark ? MUTED_ON_DARK : C.text2) });
    });
  };
  const content = (secIdx, chip, title, kicker, dark = false) => {
    const s = pres.addSlide({ masterName: dark ? "DARK" : "CONTENT", sectionTitle: SECTIONS[secIdx] });
    s.addText(title, { placeholder: "title" });
    if (kicker) s.addText(kicker, { placeholder: "body" });
    T(s, chip.toUpperCase(), { x: 0.6, y: 0.33, w: 6, h: 0.3, fontSize: 11, bold: true, color: dark ? PEACH : C.accent1, charSpacing: 2, valign: "middle" });
    tracker(s, secIdx, dark);
    return s;
  };
  const source = (s, text, dark) => T(s, text, { x: 0.6, y: 6.68, w: 12.1, h: 0.3, fontSize: 10, color: dark ? MUTED_ON_DARK : C.text2, italic: true });
  const chartBase = (extra) => Object.assign({
    catAxisLabelColor: HEX.dk2, valAxisLabelColor: HEX.dk2, catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
    catAxisLabelFontSize: 11, valAxisLabelFontSize: 11, valGridLine: { color: GRID, size: 0.75 }, catGridLine: { style: "none" },
    catAxisLineShow: true, catAxisLineColor: "C9D1DA", valAxisLineShow: false, dataLabelFontFace: "+mn-lt", dataLabelFontSize: 11, dataLabelColor: HEX.dk1,
    titleFontFace: "+mn-lt", titleFontSize: 13, titleColor: HEX.dk1, titleBold: true, legendFontFace: "+mn-lt", legendFontSize: 11, legendColor: HEX.dk1,
    plotArea: { fill: { color: "FFFFFF" } },
  }, extra);
  const banner = (s, x, y, w, h, lead, rest, o = {}) => {
    card(s, x, y, w, h, { fill: o.fill ?? C.text1, name: "banner" });
    T(s, [{ text: lead, options: { bold: true, color: o.lead ?? PEACH } }, { text: rest, options: { color: o.color ?? C.background1 } }], { x: x + 0.35, y, w: w - 0.7, h, fontSize: o.size ?? 15, valign: "middle" });
  };

  let s;
  // ======================= 1. COVER =======================
  pres.addSection({ title: "Context" });
  s = pres.addSlide({ masterName: "COVER", sectionTitle: "Context" });
  T(s, "INDIVIDUAL PROJECT  ·  DATA SCIENCE FOR ECONOMISTS", { x: 0.75, y: 1.55, w: 6.5, h: 0.35, fontSize: 12, bold: true, color: PEACH, charSpacing: 3 });
  s.addText("Inclusive Digital Mortgages", { placeholder: "title" });
  s.addText("Predicting the credit risk of informal-sector KPR applicants with alternative digital data", { placeholder: "body" });
  s.addShape(pres.shapes.LINE, { x: 0.75, y: 5.55, w: 0.6, h: 0, line: { color: C.accent1, width: 3 }, objectName: "cover-rule" });
  T(s, "[Your Name]  ·  [Student ID]\n[University]  ·  November 2026", { x: 0.75, y: 5.75, w: 6, h: 0.7, fontSize: 14, color: LIGHT_ON_DARK });
  s.addNotes(NOTES[0]);

  // ======================= 2. AGENDA =======================
  s = content(0, "Agenda", "One question, five steps", null);
  card(s, 0.6, 1.65, 5.0, 5.0, { fill: C.text1, name: "question-card" });
  await dot(s, 0.95, 2.0, 0.8, "FaHome", C.accent1);
  T(s, "THE QUESTION", { x: 0.95, y: 3.05, w: 4.3, h: 0.3, fontSize: 11, bold: true, color: PEACH, charSpacing: 2 });
  T(s, "Can the digital footprint an informal worker already leaves replace the payslip a mortgage asks for?", { x: 0.95, y: 3.4, w: 4.35, h: 2.0, fontSize: 24, bold: true, color: C.background1 });
  T(s, "6,000 applicants  ·  5 models  ·  1 economic verdict", { x: 0.95, y: 5.85, w: 4.3, h: 0.4, fontSize: 13, color: MUTED_ON_DARK });
  const ag = [["FaGlobeAsia", "Context", "Why informal workers can’t get a KPR — and why that is changing"], ["FaDatabase", "Data", "A calibrated applicant dataset and what EDA reveals"],
    ["FaCogs", "Models", "Methodology and five machine-learning models"], ["FaChartLine", "Results", "Accuracy, value of digital data, rupiah impact, forecast"], ["FaFlagCheckered", "Wrap-up", "Best model, why it won, and what comes next"]];
  for (let i = 0; i < 5; i++) {
    const y = 1.65 + i * 1.0;
    card(s, 5.9, y, 6.8, 0.84);
    T(s, String(i + 1).padStart(2, "0"), { x: 6.15, y, w: 0.7, h: 0.84, fontSize: 26, bold: true, color: C.accent1, valign: "middle" });
    await dot(s, 6.95, y + 0.17, 0.5, ag[i][0], C.background2, HEX.dk1);
    T(s, ag[i][1], { x: 7.65, y: y + 0.1, w: 4.8, h: 0.35, fontSize: 17, bold: true });
    T(s, ag[i][2], { x: 7.65, y: y + 0.44, w: 4.85, h: 0.32, fontSize: 13, color: C.text2 });
  }
  s.addNotes("Here is the roadmap. Everything revolves around one question: can the digital footprint an informal worker already leaves replace the payslip a mortgage requires? I first set the context, then describe the dataset and exploratory analysis, then the methodology and five models, then the results — including the value of digital data, the impact in rupiah, and a forecast — and I close with the best model and future work.");

  // ======================= 3. BACKGROUND (dark) =======================
  s = content(0, "Background", "The housing gap is an informal-work gap", "Most Indonesian workers have no payslip — and a KPR application still starts with one", true);
  const stats = [
    ["57.9%", "of workers are informal", "85.7 million traders, ojol drivers, freelancers and casual labourers (BPS, Aug 2026)", "FaMotorcycle"],
    ["9.29 m", "households own no home", "Backlog 1 = 12.4% of households — the target of the 3-million-homes programme (BPS, 2026)", "FaHome"],
    ["93.6%", "financial inclusion index", "People use financial services, yet mortgage credit stays gated by payslips & SLIK history (SNLIK 2026)", "FaWallet"],
  ];
  for (let i = 0; i < 3; i++) {
    const x = 0.6 + i * 4.1;
    card(s, x, 2.05, 3.8, 3.45, { fill: "FFFFFF", transparency: 92, flat: true, line: "33506B", name: "glass-card" });
    await dot(s, x + 0.35, 2.35, 0.66, stats[i][3]);
    T(s, stats[i][0], { x: x + 0.35, y: 3.15, w: 3.2, h: 0.95, fontSize: 56, bold: true, color: C.background1 });
    T(s, stats[i][1], { x: x + 0.35, y: 4.1, w: 3.2, h: 0.4, fontSize: 17, bold: true, color: PEACH });
    T(s, stats[i][2], { x: x + 0.35, y: 4.55, w: 3.15, h: 0.85, fontSize: 13, color: LIGHT_ON_DARK });
  }
  banner(s, 0.6, 5.75, 12.1, 0.8, "The problem:  ", "traditional underwriting makes most informal workers “credit-invisible” — not necessarily high-risk, just unmeasured.", { fill: C.accent1, lead: C.background1 });
  source(s, "Sources: BPS Keadaan Ketenagakerjaan Aug-2026; BPS Statistik Perumahan 2026; OJK–LPS–BPS SNLIK 2026.", true);
  s.addNotes(NOTES[1]);

  // ======================= 4. POLICY =======================
  s = content(0, "Background", "Policy is opening the door", "Regulators now allow alternative data — but no open, evidence-based scoring model exists for informal KPR");
  const tl = [
    ["FaGavel", "Jan 2025", "POJK 29/2024", "OJK regulates Alternative Credit Scoring: telco, utility & e-commerce data may assess unbanked borrowers."],
    ["FaHome", "Aug 2026", "FLPP 40-year tenor", "Subsidised KPR at 5% fixed, DP from 1%, tenor up to 40 years for first-time buyers (Kepmen PKP 1722/2026)."],
    ["FaMotorcycle", "Jul 2026", "BP Tapera × GoTo", "0% DP KPR for Gojek drivers; 3,000+ queued — still screened by BI-checking and payslip review."],
    ["FaSearch", "Now", "The gap", "Platform data is used informally (“consistent trips”), but no transparent, validated model exists."],
  ];
  s.addShape(pres.shapes.LINE, { x: 1.0, y: 2.35, w: 11.3, h: 0, line: { color: "C9D1DA", width: 2, dashType: "dash" }, objectName: "timeline" });
  for (let i = 0; i < 4; i++) {
    const x = 0.6 + i * 3.08, last = i === 3;
    await dot(s, x + 0.08, 2.0, 0.7, tl[i][0], last ? C.accent1 : C.text1);
    card(s, x, 2.95, 2.85, 2.6, last ? { fill: "FBEDE9", name: "gap-card" } : {});
    T(s, tl[i][1].toUpperCase(), { x: x + 0.25, y: 3.15, w: 2.4, h: 0.3, fontSize: 11, bold: true, color: last ? C.accent1 : C.text2, charSpacing: 1 });
    T(s, tl[i][2], { x: x + 0.25, y: 3.45, w: 2.45, h: 0.45, fontSize: 19, bold: true });
    T(s, tl[i][3], { x: x + 0.25, y: 3.95, w: 2.4, h: 1.5, fontSize: 13, color: C.text2 });
  }
  banner(s, 0.6, 5.8, 12.1, 0.8, "This project fills the gap:  ", "a reproducible ML pipeline that scores informal mortgage applicants on digital data — and evaluates it in rupiah.");
  s.addNotes(NOTES[2]);

  // ======================= 5. OBJECTIVES =======================
  s = content(0, "Objectives", "Three research questions", "And four reasons this project is different from typical credit-scoring studies");
  const rq = [
    ["Predictive value", "Can digital-footprint data predict 24-month KPR default better than traditional data alone?"],
    ["Model choice", "Which of five ML models best balances accuracy, calibration and explainability?"],
    ["Inclusion", "How many more informal households can be approved at the same risk as today’s bank rule?"],
  ];
  for (let i = 0; i < 3; i++) {
    const y = 1.95 + i * 1.6;
    card(s, 0.6, y, 6.5, 1.42);
    T(s, String(i + 1).padStart(2, "0"), { x: 0.85, y, w: 1.0, h: 1.42, fontSize: 40, bold: true, color: C.accent1, valign: "middle" });
    T(s, rq[i][0], { x: 1.95, y: y + 0.2, w: 4.9, h: 0.35, fontSize: 17, bold: true });
    T(s, rq[i][1], { x: 1.95, y: y + 0.57, w: 4.95, h: 0.8, fontSize: 14, color: C.text2 });
  }
  card(s, 7.4, 1.95, 5.3, 4.62, { fill: C.text1, name: "unique-card" });
  T(s, "WHAT MAKES IT UNIQUE", { x: 7.75, y: 2.2, w: 4.6, h: 0.3, fontSize: 11, bold: true, color: PEACH, charSpacing: 2 });
  const uniq = [["FaHome", "Mortgages, not micro-loans", "Most alt-data studies score short P2P loans; we model 15–40-year KPR."],
    ["FaMotorcycle", "Informal-specific signals", "Ride-hailing rating, QRIS share, income volatility, risky spending."],
    ["FaBalanceScale", "An economist’s lens", "Profit-based cut-off and “inclusion gain at equal risk”."],
    ["FaCalendarAlt", "Forward-looking test", "Scores a drifted 2027 cohort to test stability."]];
  for (let i = 0; i < 4; i++) {
    const y = 2.7 + i * 0.95;
    await dot(s, 7.75, y + 0.05, 0.55, uniq[i][0], "1D3A57", SAND);
    T(s, [{ text: uniq[i][1] + "\n", options: { bold: true, color: C.background1, fontSize: 15 } }, { text: uniq[i][2], options: { color: LIGHT_ON_DARK, fontSize: 13 } }], { x: 8.5, y, w: 3.95, h: 0.9 });
  }
  s.addNotes(NOTES[3]);

  pres.addSection({ title: "Data" });
  // ======================= 6. DATASET =======================
  s = content(1, "Dataset", "A calibrated synthetic applicant file", "Built for this project — every parameter anchored to a published Indonesian source");
  const ds = [["6,000", "applicants"], ["30", "variables"], [pct(R.default_rate), "default rate (90+ DPD, 24 m)"], ["+2,000", "2027 forecast cohort"]];
  for (let i = 0; i < 4; i++) {
    const x = 0.6 + (i % 2) * 1.95, y = 1.95 + Math.floor(i / 2) * 1.62;
    card(s, x, y, 1.8, 1.45);
    T(s, ds[i][0], { x: x + 0.2, y: y + 0.18, w: 1.45, h: 0.6, fontSize: 28, bold: true, color: C.accent1 });
    T(s, ds[i][1], { x: x + 0.2, y: y + 0.8, w: 1.5, h: 0.55, fontSize: 12, color: C.text2 });
  }
  card(s, 0.6, 5.2, 3.75, 1.37, { fill: C.text1, name: "target-card" });
  T(s, [{ text: "Target\n", options: { bold: true, color: PEACH, fontSize: 13 } }, { text: "default_24m = 1 if 90+ days past due within 24 months", options: { color: C.background1, fontSize: 14 } }], { x: 0.85, y: 5.2, w: 3.3, h: 1.37, valign: "middle" });
  card(s, 4.6, 1.95, 4.4, 4.62);
  T(s, "Calibration anchors", { x: 4.85, y: 2.15, w: 3.9, h: 0.4, fontSize: 17, bold: true });
  const anchors = [["Occupation mix (5 groups)", "BPS Sakernas"], ["Income by occupation & region", "BPS Statistik Pendapatan"], ["5% rate · DP 0–20% · 15–40 yrs", "FLPP, Kepmen PKP 2026, GoTo 0% DP"],
    ["Price caps Rp300 / 400 / 500 m", "Kepmen PKP 2026"], ["Alternative-data families", "POJK 29/2024"]];
  anchors.forEach((a, i) => {
    const y = 2.7 + i * 0.75;
    if (i) s.addShape(pres.shapes.LINE, { x: 4.85, y: y - 0.08, w: 3.9, h: 0, line: { color: GRID, width: 1 }, objectName: "row-rule" });
    T(s, [{ text: a[0] + "\n", options: { bold: true, fontSize: 13 } }, { text: a[1], options: { color: C.accent2, fontSize: 12 } }], { x: 4.85, y, w: 3.95, h: 0.65 });
  });
  card(s, 9.25, 1.95, 3.45, 4.62, { fill: "FBEDE9", name: "why-card" });
  await dot(s, 9.5, 2.2, 0.62, "FaUserShield");
  T(s, "Why synthetic?", { x: 9.5, y: 2.95, w: 3, h: 0.4, fontSize: 17, bold: true });
  T(s, [
    { text: "Real e-wallet & telco records are personal data under UU PDP 27/2022 — no public release exists.", options: { bullet: true, breakLine: true } },
    { text: "Default comes from a structural risk model with thresholds, interactions and shocks.", options: { bullet: true, breakLine: true } },
    { text: "Reproducible (seed 42); swap in real PKA data later.", options: { bullet: true } },
  ], { x: 9.5, y: 3.45, w: 3.0, h: 3.0, fontSize: 13, paraSpaceAfter: 8 });
  s.addNotes(NOTES[4]);

  // ======================= 7. FEATURES =======================
  s = content(1, "Features", "29 predictors in three families", "Digital-footprint data replaces the payslip as evidence of income, discipline and stability");
  const fam = [
    ["Traditional", "14", "FaFileInvoiceDollar", "5A6878", ["Occupation · region", "Age · dependents · marital status", "Declared income", "SLIK history & bad record", "House price · DP % · tenor", "Loan amount · installment · declared DTI"]],
    ["Digital footprint", "14", "FaMobileAlt", "2A9D8F", ["E-wallet inflow & income volatility", "Active income days · txns / month", "Bill on-time rate · savings ratio", "Paylater use & late payments", "High-risk merchant share", "SIM & platform tenure · rating · QRIS · BPJS-TK"]],
    ["Engineered", "1", "FaCogs", "C8553D", ["DTI from e-wallet =", "installment ÷ verified e-wallet inflow", "", "Cannot be inflated by the applicant,", "unlike declared income"]],
  ];
  for (let i = 0; i < 3; i++) {
    const x = 0.6 + i * 4.1;
    card(s, x, 1.95, 3.8, 3.85);
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.95, w: 3.8, h: 1.05, rectRadius: 0.14, fill: { color: fam[i][3] }, line: { color: fam[i][3], width: 0 }, objectName: "card-head" });
    s.addShape(pres.shapes.RECTANGLE, { x, y: 2.7, w: 3.8, h: 0.3, fill: { color: fam[i][3] }, line: { color: fam[i][3], width: 0 }, objectName: "card-head-fill" });
    await dot(s, x + 0.3, 2.15, 0.65, fam[i][2], "FFFFFF", fam[i][3]);
    T(s, fam[i][0], { x: x + 1.12, y: 2.17, w: 2.0, h: 0.6, fontSize: 18, bold: true, color: C.background1, valign: "middle" });
    T(s, fam[i][1], { x: x + 2.75, y: 2.1, w: 0.85, h: 0.75, fontSize: 34, bold: true, color: C.background1, align: "right", valign: "middle" });
    T(s, fam[i][4].map((t, k, a) => ({ text: t, options: { breakLine: k < a.length - 1, bold: i === 2 && k < 2 } })), { x: x + 0.3, y: 3.2, w: 3.25, h: 2.5, fontSize: 14, lineSpacingMultiple: 1.25, color: C.text1 });
  }
  banner(s, 0.6, 6.0, 12.1, 0.6, "Missing data:  ", `rating (${R.missing_pct.platform_rating}%) and QRIS (${R.missing_pct.qris_revenue_share}%) are structurally missing; ~3% random gaps → median imputation + missing-indicator flags.`, { size: 13, fill: "E7EBF0", lead: C.accent1, color: C.text1 });
  s.addNotes(NOTES[5]);

  // ======================= 8. EDA occupation =======================
  s = content(1, "Exploratory analysis", "Who defaults?", "Casual labourers default about three times as often as other informal groups");
  card(s, 0.6, 1.95, 7.6, 4.62);
  const occ = CD.occ;
  s.addChart(pres.charts.BAR, [{ name: "Default rate (%)", labels: occ.map((o) => `${o.occupation}  (n=${o.size.toLocaleString("en-US")})`), values: occ.map((o) => o.mean) }],
    chartBase({ x: 0.8, y: 2.1, w: 7.2, h: 4.35, barDir: "bar", chartColors: ["A9B4C0", "A9B4C0", "A9B4C0", "A9B4C0", "C8553D"], showValue: true, dataLabelPosition: "outEnd",
      dataLabelFormatCode: '0.0"%"', valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, showTitle: true, title: "Default rate within 24 months, by occupation", catAxisLabelFontSize: 12, barGapWidthPct: 50, objectName: "chart-occ" }));
  const ins = [["FaExclamationTriangle", pct(R.default_rate), "overall default rate — classes are imbalanced (1 : 7)", C.text1],
    ["FaHardHat", "27.3%", "casual labourers: low, volatile income → high DTI", C.accent1], ["FaMotorcycle", "8.8%", "ride-hailing drivers: lowest risk, despite no payslip", C.accent2]];
  for (let i = 0; i < 3; i++) {
    const y = 1.95 + i * 1.57;
    card(s, 8.45, y, 4.25, 1.42);
    await dot(s, 8.7, y + 0.36, 0.7, ins[i][0], ins[i][3]);
    T(s, ins[i][1], { x: 9.6, y: y + 0.15, w: 2.9, h: 0.55, fontSize: 28, bold: true, color: ins[i][3] });
    T(s, ins[i][2], { x: 9.6, y: y + 0.72, w: 2.95, h: 0.6, fontSize: 12, color: C.text2 });
  }
  source(s, "Imbalance makes accuracy misleading (predicting “no default” for everyone ≈ 88% accurate) → we evaluate with ROC-AUC, KS, PR-AUC and profit.");
  s.addNotes(NOTES[6]);

  // ======================= 9. EDA quintiles =======================
  s = content(1, "Exploratory analysis", "Risk gradients are non-linear", "Debt burden is harmless until it crosses a threshold; on-time bill payment is the strongest protective signal");
  const qn = [["dti_declared", "Debt-to-income (declared)", "0B1F33"], ["income_volatility_cv", "Income volatility (CV)", "0B1F33"], ["bill_ontime_rate", "Bill on-time rate", "2A9D8F"], ["paylater_utilization", "Paylater utilisation", "0B1F33"]];
  qn.forEach((q, i) => {
    const x = 0.6 + i * 3.08;
    card(s, x, 1.95, 2.9, 3.5);
    s.addChart(pres.charts.BAR, [{ name: q[1], labels: ["Q1", "Q2", "Q3", "Q4", "Q5"], values: CD.quint[q[0]] }],
      chartBase({ x: x + 0.1, y: 2.05, w: 2.7, h: 3.3, barDir: "col", chartColors: [q[2]], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0.0',
        valAxisHidden: true, valGridLine: { style: "none" }, valAxisMaxVal: 26, valAxisMinVal: 0, showLegend: false, showTitle: true, title: q[1], titleFontSize: 12, dataLabelFontSize: 10, barGapWidthPct: 40, objectName: "chart-q" + i }));
  });
  T(s, "Default rate (%) by quintile of each feature  ·  Q1 = lowest 20% of values, Q5 = highest 20%", { x: 0.6, y: 5.55, w: 12.1, h: 0.3, fontSize: 12, color: C.text2, italic: true });
  banner(s, 0.6, 5.95, 12.1, 0.65, "Implication for modelling:  ", "DTI risk jumps from 12% to 23% only in the top quintile → threshold effects that a linear model needs an engineered ratio to capture.", { size: 14, fill: C.accent2, lead: C.background1 });
  s.addNotes(NOTES[7]);

  // ======================= 10. EDA behaviour =======================
  s = content(1, "Exploratory analysis", "Behavioural red flags", "Digital spending behaviour reveals risks that a payslip never shows");
  card(s, 0.6, 1.95, 5.95, 3.85); card(s, 6.75, 1.95, 5.95, 3.85);
  s.addChart(pres.charts.BAR, [{ name: "Default rate (%)", labels: ["0%", "0–5%", "5–15%", ">15%"], values: CD.risky }],
    chartBase({ x: 0.75, y: 2.05, w: 5.65, h: 3.65, barDir: "col", chartColors: ["2A9D8F", "F2A600", "E07B39", "C8553D"], showValue: true, dataLabelPosition: "outEnd",
      dataLabelFormatCode: '0"%"', valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, showTitle: true, title: "Default rate by share of spending at high-risk merchants*", barGapWidthPct: 40, objectName: "chart-risky" }));
  s.addChart(pres.charts.BAR, [{ name: "Default rate (%)", labels: ["0", "1", "2", "3", "4+"], values: CD.late }],
    chartBase({ x: 6.9, y: 2.05, w: 5.65, h: 3.65, barDir: "col", chartColors: ["0B1F33"], showValue: true, dataLabelPosition: "outEnd",
      dataLabelFormatCode: '0"%"', valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, showTitle: true, title: "Default rate by late paylater payments (last 12 months)", barGapWidthPct: 40, objectName: "chart-late" }));
  banner(s, 0.6, 5.95, 12.1, 0.65, "Risk more than doubles  ", "when >15% of spending goes to high-risk merchants (11% → 26%) or with 4+ late paylater payments (10% → 30%).", { size: 14 });
  source(s, "* High-risk merchants = e.g. payment channels linked to online gambling, flagged at aggregate category level (no transaction content is read).");
  s.addNotes(NOTES[8]);

  // ======================= 11. METHOD =======================
  pres.addSection({ title: "Models" });
  s = content(2, "Methodology", "One pipeline for every model", "Tuned, validated and evaluated in rupiah — not just accuracy");
  const steps = [["FaDatabase", "Data", "6,000 applicants\n29 + 1 features"], ["FaRandom", "Split", "75 / 25 stratified\ntrain–test"], ["FaBroom", "Preprocess", "Impute + missing flags,\none-hot, scaling"],
    ["FaSlidersH", "Tune", "Randomized search,\n5-fold stratified CV"], ["FaChartLine", "Evaluate", "AUC · KS · PR-AUC ·\nBrier · bootstrap CI"], ["FaBullseye", "Decide", "Profit-maximising\ncut-off"]];
  s.addShape(pres.shapes.LINE, { x: 1.4, y: 2.45, w: 10.5, h: 0, line: { color: "C9D1DA", width: 2 }, objectName: "flow-line" });
  for (let i = 0; i < 6; i++) {
    const cx = 0.6 + i * 2.05 + 0.925;
    await dot(s, cx - 0.42, 2.03, 0.84, steps[i][0], i === 5 ? C.accent1 : C.text1);
    T(s, `${i + 1}`, { x: cx + 0.2, y: 1.95, w: 0.34, h: 0.34, fontSize: 11, bold: true, align: "center", valign: "middle", color: C.text1, fill: { color: SAND } });
    T(s, steps[i][1], { x: cx - 0.92, y: 3.0, w: 1.85, h: 0.4, fontSize: 17, bold: true, align: "center" });
    T(s, steps[i][2], { x: cx - 0.92, y: 3.4, w: 1.85, h: 0.7, fontSize: 12, color: C.text2, align: "center" });
  }
  card(s, 0.6, 4.4, 12.1, 2.2, { fill: C.text1, name: "loss-card" });
  T(s, "ECONOMIC LOSS FUNCTION  ·  PER LOAN, 24 MONTHS", { x: 0.95, y: 4.6, w: 7, h: 0.3, fontSize: 11, bold: true, color: PEACH, charSpacing: 2 });
  const lf = [["+8%", "approve a good borrower", "net interest + fees"], ["−35%", "approve a defaulter", "loss given default after collateral"], ["0", "reject", "no gain, no loss"]];
  lf.forEach((l, i) => {
    const x = 0.95 + i * 2.35;
    T(s, l[0], { x, y: 5.0, w: 2.2, h: 0.7, fontSize: 34, bold: true, color: i === 2 ? LIGHT_ON_DARK : (i === 0 ? "5FD3C2" : PEACH) });
    T(s, [{ text: l[1] + "\n", options: { bold: true, color: C.background1 } }, { text: l[2], options: { color: MUTED_ON_DARK } }], { x, y: 5.7, w: 2.2, h: 0.75, fontSize: 12 });
  });
  s.addShape(pres.shapes.LINE, { x: 8.15, y: 4.75, w: 0, h: 1.55, line: { color: "33506B", width: 1 }, objectName: "divider" });
  T(s, [{ text: "Approve if PD < p*\n", options: { fontSize: 15, color: LIGHT_ON_DARK } }, { text: "p* = G / (G + L) ≈ 0.19\n", options: { fontSize: 26, bold: true, color: SAND } }, { text: "then tuned on the empirical profit curve", options: { fontSize: 12, color: MUTED_ON_DARK } }],
    { x: 8.5, y: 4.65, w: 4.0, h: 1.8, valign: "middle" });
  s.addNotes(NOTES[9]);

  // ======================= 12. MODELS =======================
  s = content(2, "Models", "Five machine-learning models", "From a transparent linear scorecard to a neural network — increasing flexibility, decreasing interpretability");
  const md = [
    ["LogReg", "Logistic Regression", "FaBalanceScale", "P(y=1|x) = σ(β₀ + βᵀx)\nσ(z) = 1 / (1 + e⁻ᶻ)", "Log-loss + λ‖β‖² (L2). The banking scorecard; coefficients are log-odds effects.", "C = 0.03"],
    ["DecisionTree", "Decision Tree", "FaSitemap", "Split minimising\nGini = 1 − Σₖ pₖ²", "Recursive if–then rules; captures thresholds but has high variance.", "depth 6 · leaf ≥ 100"],
    ["RandomForest", "Random Forest", "FaTree", "p̂(x) = (1/B) Σᵇ Tᵇ(x)", "Averages bootstrapped trees on random feature subsets → lower variance.", "400 trees · depth 14"],
    ["GradBoost", "Gradient Boosting", "FaLayerGroup", "Fₘ(x) =\nFₘ₋₁(x) + η·hₘ(x)", "Each shallow tree hₘ fits the negative gradient of log-loss.", "500 iters · η 0.03 · depth 3"],
    ["MLP", "MLP Neural Net", "FaProjectDiagram", "ŷ = σ(W₂h + b₂)\nh = ReLU(W₁x + b₁)", "Two hidden layers trained with Adam; learns arbitrary interactions.", "(64, 32) · α = 0.05"],
  ];
  for (let i = 0; i < 5; i++) {
    const x = 0.6 + i * 2.45, col = MODEL_COL[md[i][0]];
    card(s, x, 1.95, 2.3, 4.65);
    await dot(s, x + 0.25, 2.2, 0.62, md[i][2], col);
    T(s, md[i][1], { x: x + 0.25, y: 2.95, w: 1.9, h: 0.65, fontSize: 16, bold: true });
    card(s, x + 0.15, 3.6, 2.0, 0.95, { fill: C.background2, flat: true, name: "formula-box" });
    T(s, md[i][3], { x: x + 0.2, y: 3.6, w: 1.9, h: 0.95, fontSize: 13, fontFace: "Cambria", align: "center", valign: "middle" });
    T(s, md[i][4], { x: x + 0.25, y: 4.72, w: 1.85, h: 1.2, fontSize: 12, color: C.text2 });
    T(s, md[i][5], { x: x + 0.25, y: 6.0, w: 1.9, h: 0.4, fontSize: 11, bold: true, color: col === "F2A600" ? "B37A00" : col });
  }
  s.addNotes(NOTES[10]);

  // ======================= 13. COMPARISON TABLE =======================
  pres.addSection({ title: "Results" });
  s = content(3, "Model comparison", "Logistic Regression leads on 6 of 8 metrics", "Gradient Boosting edges it on F1 and profit — by a margin that is not statistically meaningful");
  const metrics = [["cv_auc_mean", 1], ["test_auc", 1], ["gini", 1], ["ks", 1], ["pr_auc", 1], ["brier", -1], ["f1", 1], ["profit_bn", 1]];
  const bestOf = {}; metrics.forEach(([m, d]) => { bestOf[m] = MODELS.reduce((a, b) => (d * RES[b][m] > d * RES[a][m] ? b : a)); });
  const th = (t, al = "center") => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.text1 }, align: al, fontSize: 13 } });
  const tbl = [[th("Model", "left"), th("CV AUC (±sd)"), th("Test AUC [95% CI]"), th("Gini"), th("KS"), th("PR-AUC"), th("Brier ↓"), th("F1"), th("Profit (Rp bn)")]];
  for (const m of MODELS) {
    const r = RES[m], hl = m === "LogReg", bg = hl ? "FBEDE9" : "FFFFFF";
    const cell = (txt, key) => ({ text: txt, options: { align: "center", bold: bestOf[key] === m, color: bestOf[key] === m ? C.accent1 : C.text1, fill: { color: bg } } });
    tbl.push([{ text: [{ text: "● ", options: { color: MODEL_COL[m] } }, { text: MLAB[m], options: { bold: true } }], options: { fill: { color: bg } } },
      cell(`${f3(r.cv_auc_mean)} ± ${r.cv_auc_sd.toFixed(3)}`, "cv_auc_mean"), cell(`${f3(r.test_auc)} [${r.auc_ci_low.toFixed(2)}–${r.auc_ci_high.toFixed(2)}]`, "test_auc"),
      cell(f3(r.gini), "gini"), cell(f3(r.ks), "ks"), cell(f3(r.pr_auc), "pr_auc"), cell(f3(r.brier), "brier"), cell(f3(r.f1), "f1"), cell(r.profit_bn.toFixed(2), "profit_bn")]);
  }
  card(s, 0.6, 1.95, 12.1, 3.35);
  s.addTable(tbl, { x: 0.75, y: 2.1, w: 11.8, colW: [2.35, 1.45, 1.85, 0.9, 0.9, 1.0, 1.0, 0.9, 1.45], fontSize: 13, color: HEX.dk1, fontFace: "Calibri",
    border: { type: "solid", pt: 0.75, color: "E1E6EB" }, rowH: 0.5, valign: "middle", margin: 0.06, objectName: "comparison-table" });
  const d = R.auc_diff_best_vs_2nd;
  const notes3 = [["FaTrophy", "Bold red = column best", "All on the untouched 1,500-loan test set, except CV AUC (training folds).", C.accent1],
    ["FaRulerHorizontal", "KS ≈ 0.49", "Above the ≈0.40 level commonly read as strong discrimination in retail credit scoring.", C.accent2],
    ["FaBalanceScale", "Statistical tie at the top", `Bootstrap (1,000×): LR − GB = +${d.mean.toFixed(3)} AUC, 95% CI [${d.ci[0].toFixed(3)}, ${d.ci[1].toFixed(3)}].`, C.text1]];
  for (let i = 0; i < 3; i++) {
    const x = 0.6 + i * 4.1;
    card(s, x, 5.5, 3.8, 1.1);
    await dot(s, x + 0.22, 5.7, 0.7, notes3[i][0], notes3[i][3]);
    T(s, [{ text: notes3[i][1] + "\n", options: { bold: true, fontSize: 14 } }, { text: notes3[i][2], options: { fontSize: 11, color: C.text2 } }], { x: x + 1.08, y: 5.5, w: 2.55, h: 1.1, valign: "middle" });
  }
  s.addNotes(NOTES[11]);

  // ======================= 14. ROC =======================
  s = content(3, "Discrimination", "ROC curves: four models cluster near 0.80", "The single decision tree lags behind; the rest overlap within their confidence bands");
  card(s, 0.6, 1.95, 7.9, 4.65);
  const fgrid = CD.fpr_grid;
  const scat = [{ name: "FPR", values: fgrid }].concat(MODELS.map((m) => ({ name: `${MLAB[m]} (${f3(RES[m].test_auc)})`, values: CD.roc[m] }))).concat([{ name: "Random (0.500)", values: fgrid }]);
  s.addChart(pres.charts.SCATTER, scat, chartBase({ x: 0.75, y: 2.05, w: 7.6, h: 4.45, chartColors: MODELS.map((m) => MODEL_COL[m]).concat(["B9C3CC"]), lineSize: 2, lineDataSymbol: "none",
    showLegend: true, legendPos: "r", showTitle: false, valAxisMaxVal: 1, valAxisMinVal: 0, catAxisMaxVal: 1, catAxisMinVal: 0, valAxisMajorUnit: 0.2, catAxisMajorUnit: 0.2,
    showValAxisTitle: true, valAxisTitle: "True positive rate (defaults caught)", showCatAxisTitle: true, catAxisTitle: "False positive rate (good borrowers rejected)",
    valAxisTitleFontSize: 11, catAxisTitleFontSize: 11, valAxisTitleColor: HEX.dk2, catAxisTitleColor: HEX.dk2, valAxisTitleFontFace: "+mn-lt", catAxisTitleFontFace: "+mn-lt",
    valAxisLabelFormatCode: "0.0", catAxisLabelFormatCode: "0.0", catGridLine: { color: GRID, size: 0.75 }, objectName: "chart-roc" }));
  card(s, 8.75, 1.95, 3.95, 4.65, { fill: C.text1, name: "read-card" });
  T(s, "HOW TO READ IT", { x: 9.05, y: 2.2, w: 3.4, h: 0.3, fontSize: 11, bold: true, color: PEACH, charSpacing: 2 });
  const rd = [["~50%", "of defaulters caught by Logistic Regression…"], ["~10%", "…while rejecting only this share of good borrowers"], ["4 of 5", "models overlap → calibration & explainability decide"]];
  rd.forEach((r, i) => {
    T(s, r[0], { x: 9.05, y: 2.65 + i * 1.3, w: 3.4, h: 0.6, fontSize: 30, bold: true, color: i === 2 ? SAND : C.background1 });
    T(s, r[1], { x: 9.05, y: 3.25 + i * 1.3, w: 3.4, h: 0.55, fontSize: 13, color: LIGHT_ON_DARK });
  });
  s.addNotes(NOTES[12]);

  // ======================= 15. ALT DATA VALUE =======================
  s = content(3, "Value of digital data", "Does digital data add value? Yes.", "Same model, same tuning — adding the digital footprint lifts AUC from 0.67 to 0.81");
  const av = R.alt_value;
  card(s, 0.6, 1.95, 4.7, 4.65, { fill: C.text1, name: "alt-card" });
  T(s, "LOGISTIC REGRESSION  ·  SAME TUNING", { x: 0.95, y: 2.2, w: 4.1, h: 0.3, fontSize: 11, bold: true, color: PEACH, charSpacing: 1 });
  const bars = [["Traditional only", av["Traditional only"].auc, "5A6878"], ["+ Digital footprint", av["Traditional + Digital"].auc, "C8553D"]];
  bars.forEach((b, i) => {
    const y = 2.7 + i * 1.05;
    T(s, b[0], { x: 0.95, y, w: 2.6, h: 0.3, fontSize: 13, color: LIGHT_ON_DARK });
    T(s, `AUC ${f3(b[1])}`, { x: 3.3, y, w: 1.7, h: 0.3, fontSize: 13, bold: true, color: C.background1, align: "right" });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.95, y: y + 0.38, w: 4.05, h: 0.32, rectRadius: 0.16, fill: { color: "1D3A57" }, line: { color: "1D3A57", width: 0 }, objectName: "bar-track" });
    const w = 4.05 * (b[1] - 0.5) / 0.4;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.95, y: y + 0.38, w, h: 0.32, rectRadius: 0.16, fill: { color: b[2] }, line: { color: b[2], width: 0 }, objectName: "bar-fill" });
  });
  T(s, "bars scaled from AUC 0.5 (random) to 0.9", { x: 0.95, y: 4.75, w: 4, h: 0.25, fontSize: 10, italic: true, color: MUTED_ON_DARK });
  T(s, `+${(av["Traditional + Digital"].auc - av["Traditional only"].auc).toFixed(3)}`, { x: 0.95, y: 5.0, w: 2.6, h: 0.9, fontSize: 48, bold: true, color: SAND });
  T(s, `AUC gained\nKS ${av["Traditional only"].ks.toFixed(2)} → ${av["Traditional + Digital"].ks.toFixed(2)}`, { x: 3.4, y: 5.15, w: 1.7, h: 0.75, fontSize: 13, color: LIGHT_ON_DARK });
  card(s, 5.55, 1.95, 7.15, 4.65);
  const PRETTY = { bill_ontime_rate: "Bill on-time rate", dti_ewallet: "DTI from e-wallet", income_volatility_cv: "Income volatility", risky_merchant_share: "High-risk merchant share", savings_ratio: "Savings ratio",
    platform_tenure_months: "Platform tenure", declared_income_m: "Declared income", paylater_utilization: "Paylater utilisation", active_income_days: "Active income days", tenor_years: "Tenor (years)" };
  const TRADSET = ["declared_income_m", "tenor_years"];
  const impK = Object.keys(R.importance_top10).reverse();
  s.addChart(pres.charts.BAR, [
    { name: "Digital footprint", labels: impK.map((k) => PRETTY[k] || k), values: impK.map((k) => (TRADSET.includes(k) ? 0 : R.importance_top10[k])) },
    { name: "Traditional", labels: impK.map((k) => PRETTY[k] || k), values: impK.map((k) => (TRADSET.includes(k) ? R.importance_top10[k] : 0)) },
  ], chartBase({ x: 5.7, y: 2.05, w: 6.85, h: 4.45, barDir: "bar", barGrouping: "stacked", chartColors: ["2A9D8F", "A9B4C0"], showLegend: true, legendPos: "b",
    showTitle: true, title: "Top-10 drivers · permutation importance (AUC drop when shuffled)", valAxisLabelFormatCode: "0.00", catAxisLabelFontSize: 12, barGapWidthPct: 35, objectName: "chart-importance" }));
  s.addNotes(NOTES[13]);

  // ======================= 16. ECONOMICS =======================
  const lr = RES.LogReg;
  s = content(3, "Economic evaluation", "Evaluation in rupiah", "Every ML model beats the traditional rule; Logistic Regression earns 63% more profit on the same applicants");
  card(s, 0.6, 1.95, 7.9, 4.65);
  const prof = MODELS.map((m) => ({ name: MLAB[m], labels: CD.thr.map((t) => t.toFixed(2)), values: CD.profit[m] }))
    .concat([{ name: "Traditional rule", labels: CD.thr.map((t) => t.toFixed(2)), values: CD.thr.map(() => +R.rule.profit_bn.toFixed(3)) }]);
  s.addChart(pres.charts.LINE, prof, chartBase({ x: 0.75, y: 2.05, w: 7.6, h: 4.45, chartColors: MODELS.map((m) => MODEL_COL[m]).concat(["5A6878"]), lineSize: 2, lineDataSymbol: "none",
    showLegend: true, legendPos: "b", showTitle: true, title: "Expected profit on 1,500 test loans (Rp bn) by approval cut-off (PD)", catAxisLabelFrequency: 4, catAxisLabelRotate: 0, valAxisLabelFormatCode: "0", valAxisMinVal: 0, objectName: "chart-profit" }));
  const eco = [["FaCoins", `Rp ${lr.profit_bn.toFixed(1)} bn`, `profit vs Rp ${R.rule.profit_bn.toFixed(1)} bn under the rule “no bad SLIK & declared DTI ≤ 30%”`, C.accent1],
    ["FaUserCheck", `${pct(lr.approval_rate)}`, `approved vs ${pct(R.rule.approval_rate)} under the rule — more access`, C.accent2],
    ["FaShieldAlt", `${pct(lr.default_among_approved)}`, `default among approved vs ${pct(R.rule.default_among_approved)} — safer, not riskier`, C.text1]];
  for (let i = 0; i < 3; i++) {
    const y = 1.95 + i * 1.57;
    card(s, 8.75, y, 3.95, 1.42);
    await dot(s, 8.97, y + 0.36, 0.7, eco[i][0], eco[i][3]);
    T(s, eco[i][1], { x: 9.85, y: y + 0.13, w: 2.7, h: 0.55, fontSize: 26, bold: true, color: eco[i][3] });
    T(s, eco[i][2], { x: 9.85, y: y + 0.68, w: 2.72, h: 0.7, fontSize: 11, color: C.text2 });
  }
  source(s, `Profit-maximising cut-off for Logistic Regression: PD < ${lr.threshold.toFixed(3)} (theory: ${R.thr_theory.toFixed(2)}). Gain = 8%, loss = 35% of loan amount.`);
  s.addNotes(NOTES[14]);

  // ======================= 17. PREDICTION =======================
  s = content(3, "Prediction", "Three applicants, two different verdicts", "The model includes the invisible good borrower — and flags the risky one a payslip-style rule would approve");
  const P = R.personas;
  const pers = [
    { ic: "FaMotorcycle", nm: "Pak Budi, 34", role: "Ride-hailing driver · Bekasi", facts: ["Rp230 m house · 0% DP · 30 yrs", "Rating 4.9 · 48 months on platform", "Bills 96% on time · BPJS-TK"], pdv: P[0], tag: "BOTH APPROVE", col: "2A9D8F" },
    { ic: "FaStore", nm: "Bu Sari, 41", role: "Warung owner · Solo", facts: ["Declares Rp3.3 m → DTI 36%", "E-wallet shows Rp4.4 m → DTI 27%", "210 QRIS / e-wallet txns a month"], pdv: P[1], tag: "INCLUSION WIN", col: "2A9D8F" },
    { ic: "FaLaptopCode", nm: "Dimas, 27", role: "Freelance designer · Makassar", facts: ["Declares Rp7.5 m → DTI 13%", "Volatility 0.62 · 3 late paylater", "12% spend at high-risk merchants"], pdv: P[2], tag: "RISK CAUGHT", col: "C8553D" },
  ];
  for (let i = 0; i < 3; i++) {
    const x = 0.6 + i * 4.1, p = pers[i];
    card(s, x, 1.95, 3.8, 4.65);
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.95, w: 3.8, h: 1.25, rectRadius: 0.14, fill: { color: C.text1 }, line: { color: C.text1, width: 0 }, objectName: "card-head" });
    s.addShape(pres.shapes.RECTANGLE, { x, y: 2.9, w: 3.8, h: 0.3, fill: { color: C.text1 }, line: { color: C.text1, width: 0 }, objectName: "card-head-fill" });
    await dot(s, x + 0.25, 2.2, 0.78, p.ic, "1D3A57", SAND);
    T(s, p.nm, { x: x + 1.2, y: 2.22, w: 2.5, h: 0.4, fontSize: 18, bold: true, color: C.background1 });
    T(s, p.role, { x: x + 1.2, y: 2.62, w: 2.5, h: 0.35, fontSize: 12, color: LIGHT_ON_DARK });
    T(s, p.facts.map((t, k, a) => ({ text: t, options: { bullet: true, breakLine: k < a.length - 1 } })), { x: x + 0.3, y: 3.4, w: 3.3, h: 1.1, fontSize: 13, paraSpaceAfter: 3 });
    s.addShape(pres.shapes.LINE, { x: x + 0.3, y: 4.6, w: 3.2, h: 0, line: { color: GRID, width: 1 }, objectName: "rule" });
    T(s, "PREDICTED PD", { x: x + 0.3, y: 4.75, w: 1.6, h: 0.25, fontSize: 10, bold: true, color: C.text2, charSpacing: 1 });
    T(s, pct(p.pdv.PD), { x: x + 0.3, y: 5.0, w: 1.7, h: 0.65, fontSize: 34, bold: true, color: p.col });
    const ok = (v) => v.startsWith("APPROVE");
    T(s, [{ text: "ML  ", options: { color: C.text2 } }, { text: ok(p.pdv.decision) ? "APPROVE" : "REVIEW", options: { bold: true, color: ok(p.pdv.decision) ? C.accent2 : C.accent1, breakLine: true } },
      { text: "Rule  ", options: { color: C.text2 } }, { text: p.pdv.trad_rule, options: { bold: true, color: ok(p.pdv.trad_rule) ? C.accent2 : C.accent1 } }],
      { x: x + 2.05, y: 4.85, w: 1.5, h: 0.75, fontSize: 13, align: "right" });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x + 0.3, y: 5.85, w: 3.2, h: 0.45, rectRadius: 0.22, fill: { color: p.col }, line: { color: p.col, width: 0 }, objectName: "tag" });
    T(s, p.tag, { x: x + 0.3, y: 5.85, w: 3.2, h: 0.45, fontSize: 12, bold: true, color: C.background1, align: "center", valign: "middle", charSpacing: 2 });
  }
  source(s, "Illustrative applicants scored by the trained Logistic Regression; approve if PD < 0.235. Rule = no bad SLIK record and declared DTI ≤ 30%.");
  s.addNotes(NOTES[15]);

  // ======================= 18. FORECAST =======================
  const F = R.forecast;
  s = content(3, "Forecast", "Scoring the 2027 applicant cohort", "At the same risk as today’s rule, the model would approve 17 percentage points more informal households");
  card(s, 0.6, 1.95, 7.9, 4.65);
  const flabs = ["Traditional rule", "ML model (PD < 0.235)", "ML at the rule’s risk level"];
  s.addChart(pres.charts.BAR, [
    { name: "Approval rate (%)", labels: flabs, values: [+(F.rule_approval * 100).toFixed(1), +(F.ml_approval * 100).toFixed(1), +(F.same_risk_ml_approval * 100).toFixed(1)] },
    { name: "Realised default among approved (%)", labels: flabs, values: [+(F.rule_realised_default * 100).toFixed(1), +(F.ml_realised_default * 100).toFixed(1), +(F.rule_realised_default * 100).toFixed(1)] },
  ], chartBase({ x: 0.75, y: 2.05, w: 7.6, h: 4.45, barDir: "col", barGrouping: "clustered", chartColors: ["0B1F33", "C8553D"], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0.0"%"',
    valAxisHidden: true, valGridLine: { style: "none" }, showLegend: true, legendPos: "b", showTitle: true, title: `${F.n.toLocaleString("en-US")} new applicants, drifted (more paylater use & risky spending)`, barGapWidthPct: 55, objectName: "chart-forecast" }));
  const fc = [["FaUsers", `+${((F.same_risk_ml_approval - F.rule_approval) * 100).toFixed(1)} pp`, `≈ ${Math.round((F.same_risk_ml_approval - F.rule_approval) * F.n)} more households per ${F.n.toLocaleString("en-US")} applicants, at equal risk`, C.accent1],
    ["FaCheckCircle", `AUC ${f3(F.auc_new)}`, "discrimination holds on unseen, drifted data", C.accent2],
    ["FaSyncAlt", `${pct(F.mean_pd)} vs ${pct(F.actual_rate)}`, "forecast vs realised default — drift → recalibrate quarterly", C.text1]];
  for (let i = 0; i < 3; i++) {
    const y = 1.95 + i * 1.57;
    card(s, 8.75, y, 3.95, 1.42);
    await dot(s, 8.97, y + 0.36, 0.7, fc[i][0], fc[i][3]);
    T(s, fc[i][1], { x: 9.85, y: y + 0.13, w: 2.75, h: 0.55, fontSize: i === 2 ? 22 : 26, bold: true, color: fc[i][3] });
    T(s, fc[i][2], { x: 9.85, y: y + 0.68, w: 2.72, h: 0.7, fontSize: 11, color: C.text2 });
  }
  source(s, `Forecast portfolio: Rp ${F.ml_loan_volume_bn.toFixed(0)} bn approved, expected loss Rp ${F.ml_expected_loss_bn.toFixed(1)} bn (Σ PD × LGD × loan).`);
  s.addNotes(NOTES[16]);

  // ======================= 19. SUMMARY =======================
  pres.addSection({ title: "Wrap-up" });
  s = content(4, "Summary", "Logistic Regression is the best model", "Simple, well-regularised and transparent beats complex when the signal is mostly additive and data is limited");
  card(s, 0.6, 1.95, 3.7, 4.65, { fill: C.text1, name: "winner-card" });
  await dot(s, 0.95, 2.25, 0.85, "FaTrophy", C.accent1);
  T(s, "BEST MODEL", { x: 0.95, y: 3.25, w: 3, h: 0.3, fontSize: 11, bold: true, color: PEACH, charSpacing: 2 });
  T(s, "Logistic Regression", { x: 0.95, y: 3.55, w: 3.1, h: 0.5, fontSize: 24, bold: true, color: C.background1 });
  const kp = [[f3(lr.test_auc), "test AUC"], [f3(lr.ks), "KS"], [f3(lr.brier), "Brier"], ["+63%", "profit vs rule"]];
  kp.forEach((k, i) => {
    const x = 0.95 + (i % 2) * 1.6, y = 4.35 + Math.floor(i / 2) * 1.0;
    T(s, k[0], { x, y, w: 1.5, h: 0.5, fontSize: 24, bold: true, color: SAND });
    T(s, k[1], { x, y: y + 0.48, w: 1.5, h: 0.3, fontSize: 12, color: LIGHT_ON_DARK });
  });
  const colBlock = async (x, head, ic, colr, items) => {
    card(s, x, 1.95, 4.0, 4.65);
    await dot(s, x + 0.25, 2.18, 0.6, ic, colr);
    T(s, head, { x: x + 1.0, y: 2.18, w: 2.85, h: 0.6, fontSize: 18, bold: true, valign: "middle" });
    items.forEach((it, i) => {
      T(s, [{ text: it[0] + "\n", options: { bold: true, fontSize: 13, color: colr } }, { text: it[1], options: { fontSize: 12, color: C.text2 } }], { x: x + 0.3, y: 3.0 + i * 0.85, w: 3.5, h: 0.8 });
    });
  };
  await colBlock(4.5, "Why it outperformed", "FaLightbulb", C.accent2, [
    ["Bias–variance", "~550 training defaults: regularised LR generalises best (CV AUC 0.793, highest)."],
    ["Additive signal", "Risk is mostly monotone in log-odds; e-wallet DTI absorbs the threshold."],
    ["Calibration", "Lowest Brier → PDs usable for pricing & PSAK 71 provisioning."],
    ["Parsimony", "AUC gap to Gradient Boosting not significant → Occam + OJK explainability."],
  ]);
  await colBlock(8.7, "Challenges & future work", "FaRoute", C.accent1, [
    ["Hand-made interactions", "Test GAM / EBM or monotone-constrained boosting."],
    ["Drift", "Quarterly recalibration and PSI monitoring."],
    ["Fairness", `Casual labourers approved only ${pct(R.fairness.approval_rate["Casual labourer"], 0)} → audit outcomes.`],
    ["Real data & gaming", "Licensed PKA partner under UU PDP; hard-to-fake signals."],
  ]);
  s.addNotes(NOTES[17]);

  // ======================= 20. CLOSING =======================
  s = pres.addSlide({ masterName: "CLOSING", sectionTitle: "Wrap-up" });
  T(s, "THANK YOU", { x: 0.75, y: 1.2, w: 6, h: 0.35, fontSize: 12, bold: true, color: PEACH, charSpacing: 3 });
  s.addText("Questions & discussion", { placeholder: "title" });
  s.addText("A payslip measures employment. A digital footprint measures behaviour. For 85 million informal workers, that difference decides who gets a home.", { placeholder: "body" });
  card(s, 0.75, 4.85, 5.9, 1.2, { fill: "FFFFFF", transparency: 90, flat: true, line: "33506B", name: "link-card" });
  s.addImage({ data: await icon("FaGithub", "FFFFFF"), x: 1.0, y: 5.13, w: 0.62, h: 0.62, objectName: "gh-icon" });
  T(s, [{ text: "Code, data & notebook\n", options: { fontSize: 12, color: MUTED_ON_DARK } }, { text: "github.com/Maeckyy/Individual-Project", options: { fontSize: 17, bold: true, color: C.background1, hyperlink: { url: "https://github.com/Maeckyy/Individual-Project" } } }],
    { x: 1.85, y: 4.85, w: 4.7, h: 1.2, valign: "middle" });
  T(s, "[Your Name]  ·  [University]", { x: 0.75, y: 6.35, w: 6, h: 0.35, fontSize: 13, color: LIGHT_ON_DARK });
  s.addNotes(NOTES[18]);

  const out = path.join(__dirname, "Inclusive_Digital_KPR.pptx");
  await pres.writeFile({ fileName: out });
  await applyTheme(out, THEME);
  console.log("wrote", out);
})();
