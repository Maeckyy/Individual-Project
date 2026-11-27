// build_deck.js – Inclusive Digital KPR deck (pptxgenjs, structured)
const path = require("path");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const R = require("../outputs/results.json");
const CD = require("../outputs/chart_data.json");
const RES = R.results;

const THEME = {
  name: "Inclusive KPR", headFontFace: "Calibri", bodyFontFace: "Calibri",
  colors: { dk1: "0F2A3D", lt1: "FFFFFF", dk2: "4A5868", lt2: "F1F5F7",
    accent1: "C8553D", accent2: "2A9D8F", accent3: "F2A600", accent4: "257DE0",
    accent5: "D6409F", accent6: "00B894", hlink: "257DE0", folHlink: "6A4CE2" },
};
const HEX = THEME.colors;
const MODEL_COL = { LogReg: "C8553D", DecisionTree: "F2A600", RandomForest: "00B894", GradBoost: "257DE0", MLP: "D6409F" };
const MODELS = ["LogReg", "DecisionTree", "RandomForest", "GradBoost", "MLP"];
const MLAB = { LogReg: "Logistic Regression", DecisionTree: "Decision Tree", RandomForest: "Random Forest", GradBoost: "Gradient Boosting", MLP: "MLP Neural Net" };
const GRID = "E3E7EB";

const pct = (v, d = 1) => (v * 100).toFixed(d) + "%";
const f3 = (v) => Number(v).toFixed(3);

async function icon(name, color, size = 256) {
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(fa[name], { color: "#" + color, size: String(size) }));
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
  pres.title = "Inclusive Digital KPR – Predicting Informal-Sector Mortgage Credit Risk";
  pres.author = "Individual Project – Introduction to Data Science for Economists";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  const C = pres.SchemeColor;

  // ---------------- layouts ----------------
  pres.defineSlideMaster({
    title: "TITLE_DARK", background: { color: C.text1 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.7, y: 2.0, w: 7.9, h: 1.9, fontSize: 48, bold: true, color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.7, y: 4.05, w: 7.6, h: 1.1, fontSize: 20, color: "CADCE6", valign: "top", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "CONTENT", background: { color: C.background1 },
    margin: [0.5, 0.6, 0.55, 0.6],
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.35, w: 12.1, h: 0.7, fontSize: 34, bold: true, color: C.text1, valign: "top", align: "left", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.6, y: 1.08, w: 12.1, h: 0.45, fontSize: 17, color: C.accent1, valign: "top", margin: 0 }, text: "" } },
      { text: { text: "Inclusive Digital KPR  ·  Introduction to Data Science for Economists", options: { x: 0.6, y: 7.05, w: 8, h: 0.3, fontSize: 10, color: C.text2, margin: 0 } } },
    ],
    slideNumber: { x: 12.2, y: 7.05, w: 0.5, h: 0.3, fontSize: 10, color: C.text2, align: "right" },
  });

  const content = (sec, title, kicker) => {
    const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: sec });
    s.addText(title, { placeholder: "title" });
    if (kicker) s.addText(kicker, { placeholder: "body" });
    return s;
  };
  const card = (s, x, y, w, h, fill = C.background2, name = "card") =>
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, fill: { color: fill }, line: { color: fill, width: 0 }, rectRadius: 0.12, objectName: name });
  const iconDot = async (s, x, y, d, ic, bg = C.accent1, fg = "FFFFFF") => {
    s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: bg }, line: { color: bg, width: 0 }, objectName: "icon-dot" });
    s.addImage({ data: await icon(ic, fg), x: x + d * 0.25, y: y + d * 0.25, w: d * 0.5, h: d * 0.5, objectName: "icon" });
  };
  const T = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, margin: 0, fontSize: 14, color: C.text1, valign: "top" }, o));
  const source = (s, text) => T(s, text, { x: 0.6, y: 6.62, w: 12.1, h: 0.35, fontSize: 10, color: C.text2, italic: true });
  const chartBase = (extra) => Object.assign({
    catAxisLabelColor: HEX.dk2, valAxisLabelColor: HEX.dk2, catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
    catAxisLabelFontSize: 11, valAxisLabelFontSize: 11, valGridLine: { color: GRID, size: 0.75 }, catGridLine: { style: "none" },
    catAxisLineShow: true, valAxisLineShow: false, dataLabelFontFace: "+mn-lt", dataLabelFontSize: 11, dataLabelColor: HEX.dk1,
    titleFontFace: "+mn-lt", titleFontSize: 13, titleColor: HEX.dk1, legendFontFace: "+mn-lt", legendFontSize: 11, legendColor: HEX.dk1,
  }, extra);

  // ======================= 1. TITLE =======================
  pres.addSection({ title: "Introduction" });
  let s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "Introduction" });
  s.addText("Inclusive Digital Mortgages", { placeholder: "title" });
  s.addText("Predicting the credit risk of informal-sector KPR applicants with alternative digital data", { placeholder: "body" });
  T(s, "Individual Project  ·  Introduction to Data Science for Economists\n[Your Name]  ·  [Student ID]  ·  [University]  ·  2026", { x: 0.7, y: 5.75, w: 8, h: 0.8, fontSize: 14, color: "9FB3C2" });
  s.addShape(pres.shapes.OVAL, { x: 8.95, y: 1.45, w: 3.7, h: 3.7, fill: { color: C.accent1 }, line: { color: C.accent1, width: 0 }, objectName: "hero-circle" });
  s.addImage({ data: await icon("FaHome", "FFFFFF"), x: 9.85, y: 2.25, w: 1.9, h: 1.9, objectName: "hero-icon" });
  const sats = [["FaMotorcycle", 8.55, 4.75], ["FaStore", 10.25, 5.35], ["FaLaptopCode", 11.95, 4.75]];
  for (const [ic, x, y] of sats) await iconDot(s, x, y, 0.95, ic, "1C4058", "FFFFFF");
  s.addNotes("Good morning. My project asks a simple question: can the digital traces that informal workers already leave every day — e-wallet flows, bill payments, ride-hailing ratings — replace the payslip that banks require for a mortgage? I build a dataset, compare five machine-learning models, and translate the results into economic terms: profit, risk and financial inclusion.");

  // ======================= 2. BACKGROUND =======================
  s = content("Introduction", "Background: the housing gap is an informal gap", "Most Indonesian workers have no payslip — and a KPR application still starts with one");
  const stats = [
    ["57.9%", "of workers are informal", "85.7 million people — traders, ojol drivers, freelancers, casual labourers (BPS, Aug 2026)", "FaMotorcycle"],
    ["9.29 m", "households own no home", "Backlog 1 = 12.4% of households, the target of the 3-million-homes programme (BPS, 2026)", "FaHome"],
    ["93.6%", "financial inclusion index", "People use financial services — but mortgage credit remains gated by payslips & SLIK history (SNLIK, 2026)", "FaWallet"],
  ];
  for (let i = 0; i < 3; i++) {
    const x = 0.6 + i * 4.1;
    card(s, x, 1.85, 3.8, 3.55);
    await iconDot(s, x + 0.35, 2.15, 0.7, stats[i][3]);
    T(s, stats[i][0], { x: x + 0.35, y: 3.0, w: 3.2, h: 0.95, fontSize: 54, bold: true, color: C.accent1 });
    T(s, stats[i][1], { x: x + 0.35, y: 3.95, w: 3.2, h: 0.4, fontSize: 17, bold: true });
    T(s, stats[i][2], { x: x + 0.35, y: 4.4, w: 3.15, h: 0.95, fontSize: 13, color: C.text2 });
  }
  T(s, [{ text: "The problem: ", options: { bold: true, color: C.accent1 } }, { text: "traditional underwriting (payslip + bureau history) makes most informal workers “credit-invisible” — not necessarily high-risk, just unmeasured." }],
    { x: 0.6, y: 5.7, w: 12.1, h: 0.7, fontSize: 16 });
  source(s, "Sources: BPS Keadaan Ketenagakerjaan Aug-2026; BPS Statistik Perumahan 2026; OJK–LPS–BPS SNLIK 2026.");
  s.addNotes("Three numbers frame the problem. Nearly 58 percent of Indonesian workers are informal — about 86 million people. 9.3 million households still do not own a home. And although financial inclusion is above 93 percent, using a bank account is not the same as getting a 20- to 40-year mortgage. Banks underwrite KPR with payslips and SLIK credit history, so most informal workers are not rejected because they are risky — they are rejected because they are invisible.");

  // ======================= 3. POLICY CONTEXT =======================
  s = content("Introduction", "Policy is opening the door", "Regulators now allow alternative data — but there is no open, evidence-based scoring model for informal KPR");
  const tl = [
    ["Jan 2025", "POJK 29/2024", "OJK regulates Alternative Credit Scoring (PKA): telco, utility & e-commerce data may assess unbanked/underbanked borrowers."],
    ["Aug 2026", "FLPP 40-year tenor", "Subsidised KPR at 5% fixed, DP from 1%, tenor up to 40 years for first-time buyers (Kepmen PKP 1722/2026)."],
    ["Jul 2026", "BP Tapera × GoTo", "0% DP KPR for Gojek drivers; 3,000+ drivers queued — yet still screened by BI-checking and payslip review."],
    ["2026 →", "The gap", "Platform data is used informally (“consistent trips & active hours”), but no transparent, validated model exists."],
  ];
  for (let i = 0; i < 4; i++) {
    const x = 0.6 + i * 3.08;
    const last = i === 3;
    s.addShape(pres.shapes.OVAL, { x: x + 0.05, y: 2.0, w: 0.34, h: 0.34, fill: { color: last ? C.accent1 : C.text1 }, line: { color: last ? C.accent1 : C.text1, width: 0 }, objectName: "tl-dot" });
    if (i < 3) s.addShape(pres.shapes.LINE, { x: x + 0.45, y: 2.17, w: 2.6, h: 0, line: { color: "B9C3CC", width: 1.5, dashType: "dash" }, objectName: "tl-line" });
    T(s, tl[i][0], { x, y: 2.55, w: 2.8, h: 0.35, fontSize: 14, bold: true, color: last ? C.accent1 : C.text2 });
    T(s, tl[i][1], { x, y: 2.95, w: 2.8, h: 0.45, fontSize: 20, bold: true });
    T(s, tl[i][2], { x, y: 3.5, w: 2.8, h: 1.7, fontSize: 14, color: C.text2 });
  }
  card(s, 0.6, 5.35, 12.1, 0.95, "FBEDE9", "gap-card");
  T(s, [{ text: "This project fills the gap: ", options: { bold: true, color: C.accent1 } }, { text: "a reproducible ML pipeline that scores informal mortgage applicants on digital-footprint data and evaluates it in rupiah, not just accuracy." }],
    { x: 0.9, y: 5.5, w: 11.6, h: 0.7, fontSize: 16, valign: "middle" });
  source(s, "Sources: OJK press release SP 13/OJK/GKPB/I/2025; JournalArta (28 Sep 2026); Katadata (3 Jul 2026).");
  s.addNotes("The policy environment has moved fast. In January 2025 OJK issued POJK 29/2024, which formally allows alternative credit scoring using telco, utility and e-commerce data. In 2026 the FLPP subsidised mortgage was extended to 40-year tenors at 5 percent. And in July 2026 BP Tapera and GoTo launched a zero-down-payment KPR for Gojek drivers. But even that programme still relies on BI-checking and payslip review, and judges drivers informally on consistent trips. What is missing is an open, validated model. That is the gap I address.");

  // ======================= 4. OBJECTIVES =======================
  s = content("Introduction", "Objectives & what makes this project unique", null);
  T(s, "Research questions", { x: 0.6, y: 1.3, w: 6, h: 0.45, fontSize: 20, bold: true });
  const rq = [
    "Can digital-footprint data predict 24-month mortgage default of informal applicants better than traditional data alone?",
    "Which of five ML models gives the best balance of accuracy, calibration and explainability?",
    "How many more informal households could be approved at the same risk level as today’s bank rule?",
  ];
  for (let i = 0; i < 3; i++) {
    const y = 1.95 + i * 1.5;
    s.addShape(pres.shapes.OVAL, { x: 0.6, y, w: 0.62, h: 0.62, fill: { color: C.text1 }, line: { color: C.text1, width: 0 }, objectName: "rq-num" });
    T(s, String(i + 1), { x: 0.6, y, w: 0.62, h: 0.62, fontSize: 22, bold: true, color: C.background1, align: "center", valign: "middle" });
    T(s, rq[i], { x: 1.45, y: y - 0.02, w: 5.2, h: 1.2, fontSize: 16 });
  }
  card(s, 7.15, 1.3, 5.55, 5.15, C.text1, "unique-card");
  T(s, "Why it is new", { x: 7.5, y: 1.55, w: 4.9, h: 0.5, fontSize: 20, bold: true, color: C.background1 });
  const uniq = [
    ["Mortgages, not micro-loans", "Most alt-data studies score short P2P/paylater loans; we model 15–40-year KPR."],
    ["Informal-specific signals", "Ride-hailing rating, QRIS revenue share, income volatility, high-risk merchant spending."],
    ["An economist’s lens", "Cut-off chosen by expected profit (LGD-based), plus “inclusion gain at equal risk”."],
    ["Forward-looking test", "Scores a drifted 2027 applicant cohort to check stability."],
  ];
  uniq.forEach((u, i) => {
    T(s, [{ text: u[0] + "\n", options: { bold: true, color: "F2B8A8", fontSize: 15 } }, { text: u[1], options: { color: "DCE5EC", fontSize: 13 } }],
      { x: 7.5, y: 2.2 + i * 1.03, w: 4.9, h: 0.98 });
  });
  s.addNotes("I set three research questions. First, does digital-footprint data add predictive power over traditional data? Second, which of five models is best — not only in accuracy, but in calibration and explainability, which regulators care about? Third, the economist's question: how many more informal households can we include without taking more risk? On the right is what makes the project unique: it targets long-tenor mortgages rather than micro-loans, uses features specific to informal work, chooses the decision threshold by expected profit, and tests the model on a future cohort.");

  // ======================= 5. DATASET =======================
  pres.addSection({ title: "Data & EDA" });
  s = content("Data & EDA", "Dataset: calibrated synthetic applicant file", "Built for this project — every parameter anchored to a published Indonesian source");
  const ds = [["6,000", "applicants"], ["30", "variables"], [pct(R.default_rate), "default rate"], ["+2,000", "2027 cohort"]];
  ds.forEach((d, i) => {
    const x = 0.6 + i * 1.95;
    card(s, x, 1.8, 1.8, 1.25);
    T(s, d[0], { x: x + 0.15, y: 1.92, w: 1.5, h: 0.6, fontSize: 28, bold: true, color: C.accent1, align: "center" });
    T(s, d[1], { x: x + 0.15, y: 2.55, w: 1.5, h: 0.35, fontSize: 13, color: C.text2, align: "center" });
  });
  const hdr = (t) => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.text1 }, fontSize: 13 } });
  const rows = [
    [hdr("Anchor"), hdr("Calibrated to")],
    ["Occupation mix (5 groups)", "BPS Sakernas – informal work status"],
    ["Income level by occupation & region", "BPS Statistik Pendapatan (informal net income)"],
    ["Rate 5%, DP 0–20%, tenor 15–40 yrs", "FLPP / Kepmen PKP 2026; GoTo 0% DP"],
    ["House price caps Rp300 / 400 / 500 m", "Kepmen PKP 2026 regional caps"],
    ["Alternative-data families", "POJK 29/2024 (telco, utility, e-commerce)"],
    ["Target: default_24m", "90+ days past due within 24 months"],
  ];
  s.addTable(rows, { x: 0.6, y: 3.3, w: 7.65, colW: [3.5, 4.15], fontSize: 13, color: HEX.dk1, fontFace: "Calibri",
    border: { type: "solid", pt: 0.75, color: "D5DCE2" }, rowH: 0.42, margin: 0.06, objectName: "anchor-table" });
  card(s, 8.6, 1.8, 4.1, 4.65, "FBEDE9", "why-card");
  await iconDot(s, 8.9, 2.05, 0.65, "FaUserShield");
  T(s, "Why synthetic?", { x: 9.7, y: 2.15, w: 2.9, h: 0.45, fontSize: 19, bold: true });
  T(s, [
    { text: "Real e-wallet, ride-hailing and telco records are personal data under UU PDP No. 27/2022 — no public release exists.", options: { bullet: true, breakLine: true } },
    { text: "Default is generated by a structural risk model with thresholds, interactions and unobserved shocks — no model can be perfect.", options: { bullet: true, breakLine: true } },
    { text: "Fully reproducible (seed 42) and replaceable by real PKA data later.", options: { bullet: true } },
  ], { x: 8.9, y: 2.9, w: 3.6, h: 3.4, fontSize: 14, paraSpaceAfter: 8, color: C.text1 });
  s.addNotes("Because real alternative credit data is protected personal data under the PDP Law, no public dataset exists for this question. So I built my own. It contains 6,000 applicants and 30 variables, plus a separate cohort of 2,000 applicants for 2027. Every parameter is anchored to a published Indonesian source — the occupation mix from Sakernas, income from BPS income statistics, mortgage terms from the FLPP rules. The default outcome comes from a structural risk model with non-linear effects and random shocks, so it is realistic and no model can reach perfect accuracy. The code is on GitHub so anyone can reproduce it or swap in real data.");

  // ======================= 6. FEATURES =======================
  s = content("Data & EDA", "29 predictors in three families", "Digital footprint data replaces the payslip as evidence of income, discipline and stability");
  const fam = [
    ["Traditional (14)", "FaFileInvoiceDollar", C.text2, "Occupation · region · age · dependents · marital status · declared income · SLIK history · SLIK bad record · house price · DP % · tenor · loan amount · installment · declared DTI"],
    ["Digital footprint (14)", "FaMobileAlt", C.accent2, "E-wallet inflow · income volatility (CV) · active income days · e-wallet transactions/month · bill on-time rate · paylater utilisation · paylater late payments · savings ratio · high-risk merchant share · SIM tenure · BPJS-TK membership · platform tenure · platform rating · QRIS revenue share"],
    ["Engineered (1)", "FaCogs", C.accent1, "DTI from e-wallet = monthly installment ÷ verified e-wallet inflow.\n\nUnlike declared income, it cannot be inflated by the applicant."],
  ];
  for (let i = 0; i < 3; i++) {
    const x = 0.6 + i * 4.1;
    card(s, x, 1.8, 3.8, 3.85);
    await iconDot(s, x + 0.3, 2.05, 0.65, fam[i][1], fam[i][2]);
    T(s, fam[i][0], { x: x + 1.1, y: 2.17, w: 2.6, h: 0.45, fontSize: 19, bold: true });
    T(s, fam[i][3], { x: x + 0.3, y: 2.95, w: 3.25, h: 2.6, fontSize: 14, color: C.text1 });
  }
  T(s, [{ text: "Missing data: ", options: { bold: true } }, { text: `platform rating (${R.missing_pct.platform_rating}%) and QRIS share (${R.missing_pct.qris_revenue_share}%) are structurally missing (not applicable to that occupation); ~3% random gaps elsewhere → median imputation + missing-indicator flags.` }],
    { x: 0.6, y: 5.9, w: 12.1, h: 0.7, fontSize: 14, color: C.text2 });
  s.addNotes("The 29 predictors fall into three families. Traditional variables are what a bank sees today: demographics, declared income, SLIK bureau history and loan terms. The digital footprint captures income, discipline and stability: e-wallet inflows and their volatility, how often bills are paid on time, paylater behaviour, savings, and platform tenure and rating. Finally I engineered one key feature: the debt-to-income ratio computed from verified e-wallet inflow instead of self-declared income. Missing values are mostly structural — a warung owner has no ride-hailing rating — so I impute medians and add missing-indicator flags so the model can learn from the missingness itself.");

  // ======================= 7. EDA occupation =======================
  s = content("Data & EDA", "EDA: who defaults?", "Casual labourers default about three times as often as other informal groups");
  const occ = CD.occ;
  s.addChart(pres.charts.BAR, [{ name: "Default rate (%)", labels: occ.map((o) => `${o.occupation} (n=${o.size.toLocaleString("en-US")})`), values: occ.map((o) => o.mean) }],
    chartBase({ x: 0.6, y: 1.75, w: 7.4, h: 4.7, barDir: "bar", chartColors: ["9AA6B2", "9AA6B2", "9AA6B2", "9AA6B2", "C8553D"], showValue: true, dataLabelPosition: "outEnd",
      dataLabelFormatCode: '0.0"%"', valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, showTitle: true, title: "Default rate within 24 months, by occupation", catAxisLabelFontSize: 12, barGapWidthPct: 55, objectName: "chart-occ" }));
  card(s, 8.4, 1.75, 4.3, 4.7);
  const ins = [
    [pct(R.default_rate), "overall default rate — imbalanced classes (1 : 7)"],
    ["27.3%", "default rate of casual labourers: low, volatile income → high DTI"],
    ["8.8%", "ride-hailing drivers — the lowest-risk group despite having no payslip"],
  ];
  ins.forEach((v, i) => {
    T(s, v[0], { x: 8.7, y: 1.98 + i * 1.45, w: 3.8, h: 0.6, fontSize: 32, bold: true, color: i === 1 ? C.accent1 : C.text1 });
    T(s, v[1], { x: 8.7, y: 2.6 + i * 1.45, w: 3.8, h: 0.7, fontSize: 14, color: C.text2 });
  });
  source(s, "Imbalance means accuracy is misleading (predicting “no default” for everyone ≈ 88% accuracy) → we evaluate with ROC-AUC, KS, PR-AUC and profit.");
  s.addNotes("First, exploratory analysis. The overall default rate is about 12 percent, so classes are imbalanced roughly one to seven. That is why I never rely on accuracy: a model that predicts nobody defaults is already 88 percent accurate. Casual labourers default about three times as often as other groups, because their income is low and volatile. Interestingly, ride-hailing drivers are the lowest-risk group, even though none of them has a payslip — a first hint that payslips are a poor proxy for risk.");

  // ======================= 8. EDA quintiles =======================
  s = content("Data & EDA", "EDA: risk gradients are non-linear", "Debt burden is harmless until it crosses a threshold; on-time bill payment is the strongest protective signal");
  const qn = [["dti_declared", "Debt-to-income (declared)"], ["income_volatility_cv", "Income volatility (CV)"], ["bill_ontime_rate", "Bill on-time rate"], ["paylater_utilization", "Paylater utilisation"]];
  qn.forEach((q, i) => {
    const x = 0.6 + i * 3.08;
    s.addChart(pres.charts.BAR, [{ name: q[1], labels: ["Q1", "Q2", "Q3", "Q4", "Q5"], values: CD.quint[q[0]] }],
      chartBase({ x, y: 1.75, w: 2.95, h: 3.4, barDir: "col", chartColors: [q[0] === "bill_ontime_rate" ? "2A9D8F" : "0F2A3D"], showValue: true, dataLabelPosition: "outEnd",
        dataLabelFormatCode: '0.0', valAxisHidden: true, valGridLine: { style: "none" }, valAxisMaxVal: 26, valAxisMinVal: 0, showLegend: false, showTitle: true, title: q[1], titleFontSize: 12, dataLabelFontSize: 10, barGapWidthPct: 45, objectName: "chart-q" + i }));
  });
  T(s, "Default rate (%) by quintile of each feature — Q1 = lowest 20% of values, Q5 = highest 20%", { x: 0.6, y: 5.2, w: 12.1, h: 0.35, fontSize: 12, color: C.text2, italic: true });
  card(s, 0.6, 5.7, 12.1, 0.85, "E8F4F2", "takeaway");
  T(s, [{ text: "Implication for modelling: ", options: { bold: true, color: C.accent2 } }, { text: "DTI risk jumps from 12% to 23% only in the top quintile → threshold effects. Tree-based models can learn these automatically; a linear model needs an engineered ratio." }],
    { x: 0.9, y: 5.8, w: 11.6, h: 0.65, fontSize: 15, valign: "middle" });
  s.addNotes("Looking at default rates across quintiles reveals the shape of risk. Debt-to-income is flat for the first three quintiles, then jumps to 23 percent in the top quintile — a threshold effect. Income volatility shows a similar late jump. Bill on-time payment works in reverse: the worst-paying fifth defaults at 23 percent, the best at 7.5. These non-linearities matter for model choice: tree models capture them automatically, while logistic regression needs good feature engineering — which is why I created the e-wallet DTI.");

  // ======================= 9. EDA behaviour =======================
  s = content("Data & EDA", "EDA: behavioural red flags", "Digital spending behaviour reveals risks that a payslip never shows");
  s.addChart(pres.charts.BAR, [{ name: "Default rate (%)", labels: ["0%", "0–5%", "5–15%", ">15%"], values: CD.risky }],
    chartBase({ x: 0.6, y: 1.75, w: 5.6, h: 4.0, barDir: "col", chartColors: ["2A9D8F", "F2A600", "E07B39", "C8553D"], showValue: true, dataLabelPosition: "outEnd",
      dataLabelFormatCode: '0"%"', valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, showTitle: true, title: "Default rate by share of spending at high-risk merchants*", barGapWidthPct: 45, objectName: "chart-risky" }));
  s.addChart(pres.charts.BAR, [{ name: "Default rate (%)", labels: ["0", "1", "2", "3", "4+"], values: CD.late }],
    chartBase({ x: 6.6, y: 1.75, w: 6.1, h: 4.0, barDir: "col", chartColors: ["0F2A3D"], showValue: true, dataLabelPosition: "outEnd",
      dataLabelFormatCode: '0"%"', valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, showTitle: true, title: "Default rate by number of late paylater payments (last 12 months)", barGapWidthPct: 45, objectName: "chart-late" }));
  T(s, [{ text: "Default risk more than doubles ", options: { bold: true, color: C.accent1 } }, { text: "for applicants who send >15% of spending to high-risk merchants (11% → 26%) or have 4+ late paylater payments (10% → 30%)." }],
    { x: 0.6, y: 5.9, w: 12.1, h: 0.6, fontSize: 15 });
  source(s, "* High-risk merchants = e.g. payment channels linked to online gambling, flagged at aggregate category level (no transaction content is read).");
  s.addNotes("Two behavioural signals stand out. On the left, applicants who send more than 15 percent of their spending to high-risk merchants — for example channels linked to online gambling, which is a real policy concern in Indonesia — default at 26 percent versus 11 percent. On the right, four or more late paylater payments triple the default rate. None of this is visible on a payslip, which shows why digital behaviour carries real information.");

  // ======================= 10. METHOD =======================
  pres.addSection({ title: "Modelling" });
  s = content("Modelling", "Methodology", "One pipeline for every model — tuned, validated and evaluated in rupiah");
  const steps = [["FaDatabase", "Data", "6,000 applicants, 29 + 1 features"], ["FaBalanceScale", "Split", "75 / 25 stratified train–test"], ["FaCogs", "Preprocess", "Median impute + missing flags, one-hot, scaling (LR, MLP)"],
    ["FaSearch", "Tune", "RandomizedSearchCV, 5-fold stratified CV, objective ROC-AUC"], ["FaChartLine", "Evaluate", "AUC, Gini, KS, PR-AUC, Brier, F1 + bootstrap CI"], ["FaBullseye", "Decide", "Cut-off that maximises expected profit"]];
  for (let i = 0; i < 6; i++) {
    const x = 0.6 + i * 2.05;
    card(s, x, 1.8, 1.85, 2.75);
    await iconDot(s, x + 0.55, 2.0, 0.75, steps[i][0], i === 5 ? C.accent1 : C.text1);
    T(s, steps[i][1], { x: x + 0.12, y: 2.9, w: 1.6, h: 0.4, fontSize: 17, bold: true, align: "center" });
    T(s, steps[i][2], { x: x + 0.12, y: 3.35, w: 1.6, h: 1.15, fontSize: 12, color: C.text2, align: "center" });
  }
  card(s, 0.6, 4.85, 12.1, 1.65, C.text1, "loss-card");
  T(s, "Economic loss function (per loan, 24-month horizon)", { x: 0.95, y: 5.0, w: 6.5, h: 0.4, fontSize: 16, bold: true, color: C.background1 });
  T(s, [{ text: "Approve good borrower: +8% of loan (net interest + fees)", options: { bullet: true, breakLine: true } }, { text: "Approve defaulter: −35% of loan (loss given default after collateral)", options: { bullet: true, breakLine: true } }, { text: "Reject: 0", options: { bullet: true } }],
    { x: 0.95, y: 5.45, w: 6.8, h: 1.0, fontSize: 14, color: "DCE5EC" });
  T(s, [{ text: "Approve if  PD < p* = G / (G + L)\n", options: { fontSize: 20, bold: true, color: "F2B8A8" } }, { text: "= 0.08 / (0.08 + 0.35) ≈ 0.19 in theory; tuned empirically on the profit curve", options: { fontSize: 13, color: "DCE5EC" } }],
    { x: 7.9, y: 5.1, w: 4.6, h: 1.3, valign: "middle" });
  s.addNotes("All five models go through the same pipeline. I split the data 75/25 with stratification, impute missing values, one-hot encode categories and scale features for the models that need it. Hyper-parameters are tuned with randomized search and 5-fold stratified cross-validation, optimising ROC-AUC. The key economic step is the last one: instead of the default 0.5 threshold, I choose the cut-off that maximises expected profit. Approving a good borrower earns about 8 percent of the loan; approving a defaulter loses about 35 percent after the house is repossessed. Decision theory says approve if PD is below G over G plus L, about 0.19.");

  // ======================= 11. MODELS =======================
  s = content("Modelling", "Five machine-learning models", "From a transparent linear scorecard to a neural network");
  const md = [
    ["LogReg", "Logistic Regression", "P(y=1|x) = σ(β₀ + βᵀx)\nσ(z) = 1 / (1 + e⁻ᶻ)", "Minimises log-loss + λ‖β‖² (L2). Industry-standard scorecard; coefficients = log-odds effects.", "C = 0.03"],
    ["DecisionTree", "Decision Tree", "Split minimising\nGini = 1 − Σₖ pₖ²", "Recursive if–then rules; captures thresholds but high variance.", "depth 6, leaf ≥ 100"],
    ["RandomForest", "Random Forest", "p̂(x) = (1/B) Σᵇ Tᵇ(x)", "Averages B bootstrapped trees with random feature subsets → lower variance.", "400 trees, depth 14"],
    ["GradBoost", "Gradient Boosting", "Fₘ(x) =\nFₘ₋₁(x) + η·hₘ(x)", "Each shallow tree hₘ fits the negative gradient of log-loss (histogram GBM).", "500 iters, η 0.03, depth 3"],
    ["MLP", "MLP Neural Network", "ŷ = σ(W₂h + b₂)\nh = ReLU(W₁x + b₁)", "Two hidden layers trained with Adam; learns arbitrary non-linear interactions.", "(64, 32), α = 0.05"],
  ];
  for (let i = 0; i < 5; i++) {
    const x = 0.6 + i * 2.45;
    card(s, x, 1.75, 2.3, 4.75);
    s.addShape(pres.shapes.OVAL, { x: x + 0.25, y: 2.0, w: 0.32, h: 0.32, fill: { color: MODEL_COL[md[i][0]] }, line: { color: MODEL_COL[md[i][0]], width: 0 }, objectName: "model-key" });
    T(s, md[i][1], { x: x + 0.25, y: 2.45, w: 1.9, h: 0.75, fontSize: 17, bold: true });
    card(s, x + 0.15, 3.25, 2.0, 0.95, C.background1, "formula-box");
    T(s, md[i][2], { x: x + 0.22, y: 3.3, w: 1.86, h: 0.85, fontSize: 13, fontFace: "Cambria", align: "center", valign: "middle", color: C.text1 });
    T(s, md[i][3], { x: x + 0.25, y: 4.35, w: 1.9, h: 1.45, fontSize: 12, color: C.text2 });
    T(s, md[i][4], { x: x + 0.25, y: 5.9, w: 1.9, h: 0.4, fontSize: 12, bold: true, color: C.accent1 });
  }
  s.addNotes("I compare five models of increasing flexibility. Logistic regression is the linear benchmark used in banking scorecards; it models the log-odds of default as a linear function and I add an L2 penalty. A decision tree learns if-then splits by minimising Gini impurity. Random forest averages 400 bootstrapped trees to reduce variance. Gradient boosting adds shallow trees sequentially, each one correcting the errors of the previous ones. And the MLP is a two-layer neural network. The bottom line on each card shows the tuned hyper-parameters.");

  // ======================= 12. COMPARISON TABLE =======================
  pres.addSection({ title: "Results" });
  s = content("Results", "Model comparison", "Logistic Regression ranks first on 6 of 8 metrics; Gradient Boosting edges it on F1 and profit");
  const metrics = [["cv_auc_mean", 1], ["test_auc", 1], ["gini", 1], ["ks", 1], ["pr_auc", 1], ["brier", -1], ["f1", 1], ["profit_bn", 1]];
  const bestOf = {}; metrics.forEach(([m, d]) => { bestOf[m] = MODELS.reduce((a, b) => (d * RES[b][m] > d * RES[a][m] ? b : a)); });
  const th = (t) => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.text1 }, align: "center", fontSize: 13 } });
  const tbl = [[{ text: "Model", options: { bold: true, color: C.background1, fill: { color: C.text1 }, fontSize: 13 } }, th("CV AUC (±sd)"), th("Test AUC [95% CI]"), th("Gini"), th("KS"), th("PR-AUC"), th("Brier ↓"), th("F1"), th("Profit (Rp bn)")]];
  for (const m of MODELS) {
    const r = RES[m], hl = m === "LogReg";
    const cell = (txt, key) => ({ text: txt, options: { align: "center", bold: bestOf[key] === m, color: bestOf[key] === m ? C.accent1 : C.text1, fill: { color: hl ? "FBEDE9" : "FFFFFF" } } });
    tbl.push([{ text: MLAB[m], options: { bold: true, fill: { color: hl ? "FBEDE9" : "FFFFFF" } } },
      cell(`${f3(r.cv_auc_mean)} ± ${r.cv_auc_sd.toFixed(3)}`, "cv_auc_mean"), cell(`${f3(r.test_auc)} [${r.auc_ci_low.toFixed(2)}–${r.auc_ci_high.toFixed(2)}]`, "test_auc"),
      cell(f3(r.gini), "gini"), cell(f3(r.ks), "ks"), cell(f3(r.pr_auc), "pr_auc"), cell(f3(r.brier), "brier"), cell(f3(r.f1), "f1"), cell(r.profit_bn.toFixed(2), "profit_bn")]);
  }
  s.addTable(tbl, { x: 0.6, y: 1.8, w: 12.1, colW: [2.2, 1.45, 1.85, 0.95, 0.95, 1.05, 1.05, 0.95, 1.65], fontSize: 13, color: HEX.dk1, fontFace: "Calibri",
    border: { type: "solid", pt: 0.75, color: "D5DCE2" }, rowH: 0.52, valign: "middle", margin: 0.05, objectName: "comparison-table" });
  const d = R.auc_diff_best_vs_2nd;
  const notes3 = [
    ["Bold red = best", "in each column. All metrics on the untouched 1,500-loan test set except CV AUC (training folds)."],
    ["KS ≈ 0.49", "for the best model — above the ≈0.40 level commonly regarded as strong discrimination in retail credit scoring."],
    ["Statistical tie at the top", `Bootstrap (1,000×): LR − GB = +${d.mean.toFixed(3)} AUC, 95% CI [${d.ci[0].toFixed(3)}, ${d.ci[1].toFixed(3)}].`],
  ];
  notes3.forEach((n, i) => {
    const x = 0.6 + i * 4.1;
    card(s, x, 5.1, 3.8, 1.4);
    T(s, [{ text: n[0] + "\n", options: { bold: true, fontSize: 15, color: i === 2 ? C.accent1 : C.text1 } }, { text: n[1], options: { fontSize: 13, color: C.text2 } }], { x: x + 0.25, y: 5.2, w: 3.35, h: 1.25, valign: "middle" });
  });
  s.addNotes(`Here is the full comparison on the untouched test set. Logistic regression is best on six of eight metrics: cross-validated AUC, test AUC of ${f3(RES.LogReg.test_auc)}, Gini, KS, PR-AUC and the Brier score, which measures calibration. Gradient boosting is marginally better on F1 and profit, but the profit difference is only about nine million rupiah on a 1,500-loan portfolio. A bootstrap test shows the AUC gap between the top two models is not statistically significant — the confidence interval includes zero. The decision tree is clearly the weakest because of its high variance.`);

  // ======================= 13. ROC =======================
  s = content("Results", "Discrimination: ROC curves", "All ensemble and linear models cluster around AUC 0.80; the single tree lags behind");
  const fgrid = CD.fpr_grid;
  const scat = [{ name: "FPR", values: fgrid }].concat(MODELS.map((m) => ({ name: `${MLAB[m]} (${f3(RES[m].test_auc)})`, values: CD.roc[m] })))
    .concat([{ name: "Random (0.500)", values: fgrid }]);
  s.addChart(pres.charts.SCATTER, scat, chartBase({ x: 0.6, y: 1.7, w: 7.3, h: 4.85, chartColors: MODELS.map((m) => MODEL_COL[m]).concat(["B9C3CC"]), lineSize: 2, lineDataSymbol: "none",
    showLegend: true, legendPos: "r", showTitle: false, valAxisMaxVal: 1, valAxisMinVal: 0, catAxisMaxVal: 1, catAxisMinVal: 0, valAxisMajorUnit: 0.2, catAxisMajorUnit: 0.2,
    showValAxisTitle: true, valAxisTitle: "True positive rate (defaults caught)", showCatAxisTitle: true, catAxisTitle: "False positive rate (good borrowers rejected)",
    valAxisTitleFontSize: 11, catAxisTitleFontSize: 11, valAxisTitleColor: HEX.dk2, catAxisTitleColor: HEX.dk2, valAxisTitleFontFace: "+mn-lt", catAxisTitleFontFace: "+mn-lt",
    valAxisLabelFormatCode: "0.0", catAxisLabelFormatCode: "0.0", catGridLine: { color: GRID, size: 0.75 }, objectName: "chart-roc" }));
  card(s, 8.3, 1.7, 4.4, 4.85);
  T(s, "How to read it", { x: 8.6, y: 1.9, w: 3.9, h: 0.4, fontSize: 18, bold: true });
  T(s, [
    { text: "Each curve trades catching defaulters (y) against wrongly rejecting good borrowers (x).", options: { bullet: true, breakLine: true } },
    { text: "Logistic Regression catches ~50% of defaulters while rejecting only ~10% of good borrowers.", options: { bullet: true, breakLine: true } },
    { text: "Four of five models overlap within their confidence bands → model choice must also weigh calibration and explainability.", options: { bullet: true } },
  ], { x: 8.6, y: 2.45, w: 3.85, h: 3.9, fontSize: 14, paraSpaceAfter: 10, color: C.text1 });
  s.addNotes("The ROC curves show the same story visually. Each curve shows how many defaulters we catch, on the vertical axis, against how many good borrowers we wrongly reject. Logistic regression sits slightly on top, catching about half of all defaulters while rejecting only about 10 percent of good borrowers. Four models overlap, so the decision cannot rest on AUC alone — calibration, explainability and economics also matter.");

  // ======================= 14. ALT DATA VALUE =======================
  s = content("Results", "Does digital data add value?", "Yes — adding the digital footprint raises AUC from 0.67 to 0.81 with the same model");
  const av = R.alt_value;
  card(s, 0.6, 1.75, 4.6, 4.8, C.text1, "alt-card");
  T(s, "Logistic Regression, same tuning", { x: 0.95, y: 1.95, w: 4, h: 0.4, fontSize: 14, color: "9FB3C2" });
  T(s, "Traditional data only", { x: 0.95, y: 2.45, w: 4, h: 0.35, fontSize: 15, color: "DCE5EC" });
  T(s, `AUC ${f3(av["Traditional only"].auc)}   ·   KS ${av["Traditional only"].ks.toFixed(2)}`, { x: 0.95, y: 2.8, w: 4, h: 0.55, fontSize: 24, bold: true, color: C.background1 });
  T(s, "+ Digital footprint", { x: 0.95, y: 3.65, w: 4, h: 0.35, fontSize: 15, color: "DCE5EC" });
  T(s, `AUC ${f3(av["Traditional + Digital"].auc)}   ·   KS ${av["Traditional + Digital"].ks.toFixed(2)}`, { x: 0.95, y: 4.0, w: 4, h: 0.55, fontSize: 24, bold: true, color: "F2B8A8" });
  T(s, `+${(av["Traditional + Digital"].auc - av["Traditional only"].auc).toFixed(3)}`, { x: 0.95, y: 4.75, w: 4, h: 0.9, fontSize: 54, bold: true, color: "F2B8A8" });
  T(s, "AUC points gained — KS almost doubles", { x: 0.95, y: 5.7, w: 4, h: 0.4, fontSize: 14, color: "DCE5EC" });
  const PRETTY = { bill_ontime_rate: "Bill on-time rate", dti_ewallet: "DTI from e-wallet", income_volatility_cv: "Income volatility", risky_merchant_share: "High-risk merchant share", savings_ratio: "Savings ratio",
    platform_tenure_months: "Platform tenure", declared_income_m: "Declared income", paylater_utilization: "Paylater utilisation", active_income_days: "Active income days", tenor_years: "Tenor (years)" };
  const TRADSET = ["declared_income_m", "tenor_years"];
  const impK = Object.keys(R.importance_top10).reverse();
  s.addChart(pres.charts.BAR, [
    { name: "Digital footprint", labels: impK.map((k) => PRETTY[k] || k), values: impK.map((k) => (TRADSET.includes(k) ? 0 : R.importance_top10[k])) },
    { name: "Traditional", labels: impK.map((k) => PRETTY[k] || k), values: impK.map((k) => (TRADSET.includes(k) ? R.importance_top10[k] : 0)) },
  ], chartBase({ x: 5.55, y: 1.75, w: 7.15, h: 4.8, barDir: "bar", barGrouping: "stacked", chartColors: ["2A9D8F", "9AA6B2"], showLegend: true, legendPos: "b",
    showTitle: true, title: "Top-10 drivers (permutation importance = AUC drop when shuffled)", valAxisLabelFormatCode: "0.00", catAxisLabelFontSize: 12, barGapWidthPct: 40, objectName: "chart-importance" }));
  s.addNotes(`This slide answers research question one. Keeping the same logistic regression and the same tuning, a model using only traditional data reaches an AUC of ${f3(av["Traditional only"].auc)} — barely better than a coin flip for practical purposes. Adding the digital footprint raises it to ${f3(av["Traditional + Digital"].auc)}, and the KS statistic almost doubles. The permutation importance on the right confirms it: eight of the top ten drivers are digital. Bill on-time rate and the e-wallet-based debt-to-income ratio dominate — they measure discipline and true repayment capacity.`);

  // ======================= 15. ECONOMICS =======================
  s = content("Results", "Evaluation in rupiah: profit & approvals", "Every ML model beats the traditional rule; Logistic Regression earns 63% more profit on the same applicants");
  const prof = MODELS.map((m) => ({ name: MLAB[m], labels: CD.thr.map((t) => t.toFixed(2)), values: CD.profit[m] }))
    .concat([{ name: "Traditional rule", labels: CD.thr.map((t) => t.toFixed(2)), values: CD.thr.map(() => +R.rule.profit_bn.toFixed(3)) }]);
  s.addChart(pres.charts.LINE, prof, chartBase({ x: 0.6, y: 1.7, w: 7.5, h: 4.85, chartColors: MODELS.map((m) => MODEL_COL[m]).concat(["4A5868"]), lineSize: 2, lineDataSymbol: "none",
    showLegend: true, legendPos: "b", showTitle: true, title: "Expected profit on 1,500 test loans (Rp bn) vs approval cut-off (PD)", catAxisLabelFrequency: 4, catAxisLabelRotate: 0, valAxisLabelFormatCode: "0", valAxisMinVal: 0, objectName: "chart-profit" }));
  const lr = RES.LogReg;
  const eco = [
    [`Rp ${lr.profit_bn.toFixed(1)} bn`, `vs Rp ${R.rule.profit_bn.toFixed(1)} bn for the rule “no bad SLIK & declared DTI ≤ 30%”`],
    [`${pct(lr.approval_rate)} approved`, `vs ${pct(R.rule.approval_rate)} under the rule — more access for informal workers`],
    [`${pct(lr.default_among_approved)} default`, `among approved loans vs ${pct(R.rule.default_among_approved)} under the rule — safer, not riskier`],
  ];
  eco.forEach((e, i) => {
    card(s, 8.45, 1.7 + i * 1.65, 4.25, 1.5);
    T(s, e[0], { x: 8.7, y: 1.82 + i * 1.65, w: 3.8, h: 0.55, fontSize: 26, bold: true, color: C.accent1 });
    T(s, e[1], { x: 8.7, y: 2.4 + i * 1.65, w: 3.8, h: 0.7, fontSize: 13, color: C.text2 });
  });
  source(s, `Profit-maximising cut-off for Logistic Regression: PD < ${lr.threshold.toFixed(3)} (theory: ${R.thr_theory.toFixed(2)}). Gain = 8% and loss = 35% of loan amount, as on the methodology slide.`);
  s.addNotes(`Now the economics. Each line shows expected profit on the 1,500 test loans as we move the approval cut-off. The flat grey line is a typical bank rule: no bad SLIK record and declared DTI below 30 percent. Every ML model beats it. Logistic regression peaks at about ${lr.profit_bn.toFixed(1)} billion rupiah versus ${R.rule.profit_bn.toFixed(1)} billion for the rule — 63 percent more. And it does this while approving more people, ${pct(lr.approval_rate)} versus ${pct(R.rule.approval_rate)}, with a lower default rate among those approved. That is the core result: inclusion and prudence are not a trade-off when you measure the right things. The empirical cut-off, 0.235, is close to the theoretical 0.19.`);

  // ======================= 16. PREDICTION =======================
  pres.addSection({ title: "Prediction & Forecast" });
  s = content("Prediction & Forecast", "Prediction: three applicants, two different verdicts", "The model includes the invisible good borrower and flags the risky one a payslip-style rule would approve");
  const P = R.personas;
  const pers = [
    { ic: "FaMotorcycle", nm: "Pak Budi, 34", role: "Ride-hailing driver · Bekasi", facts: "Rp230 m house, 0% DP, 30 yrs\nRating 4.9 · 48 months on platform\nBills 96% on time · BPJS-TK member", pdv: P[0], tag: "Both approve", tagc: C.accent2 },
    { ic: "FaStore", nm: "Bu Sari, 41", role: "Warung owner · Solo", facts: "Declares only Rp3.3 m → DTI 36%\nE-wallet shows Rp4.4 m → DTI 27%\n210 QRIS/e-wallet txns per month", pdv: P[1], tag: "Inclusion win", tagc: C.accent2 },
    { ic: "FaLaptopCode", nm: "Dimas, 27", role: "Freelance designer · Makassar", facts: "Declares Rp7.5 m → DTI 13%\nIncome volatility 0.62 · 3 late paylater\n12% spending at high-risk merchants", pdv: P[2], tag: "Risk caught", tagc: C.accent1 },
  ];
  for (let i = 0; i < 3; i++) {
    const x = 0.6 + i * 4.1, p = pers[i];
    card(s, x, 1.75, 3.8, 4.8);
    await iconDot(s, x + 0.3, 2.0, 0.75, p.ic, C.text1);
    T(s, p.nm, { x: x + 1.2, y: 2.0, w: 2.5, h: 0.4, fontSize: 19, bold: true });
    T(s, p.role, { x: x + 1.2, y: 2.4, w: 2.5, h: 0.35, fontSize: 13, color: C.text2 });
    T(s, p.facts, { x: x + 0.3, y: 2.95, w: 3.3, h: 1.2, fontSize: 13, color: C.text1 });
    T(s, "Predicted PD", { x: x + 0.3, y: 4.25, w: 1.8, h: 0.3, fontSize: 12, color: C.text2 });
    T(s, pct(p.pdv.PD), { x: x + 0.3, y: 4.5, w: 1.8, h: 0.65, fontSize: 32, bold: true, color: p.pdv.PD > 0.235 ? C.accent1 : C.accent2 });
    const ok = (v) => v.startsWith("APPROVE");
    T(s, [{ text: "ML model: ", options: { color: C.text2 } }, { text: ok(p.pdv.decision) ? "APPROVE" : "REJECT / review", options: { bold: true, color: ok(p.pdv.decision) ? C.accent2 : C.accent1, breakLine: true } },
      { text: "Bank rule: ", options: { color: C.text2 } }, { text: p.pdv.trad_rule, options: { bold: true, color: ok(p.pdv.trad_rule) ? C.accent2 : C.accent1 } }],
      { x: x + 0.3, y: 5.25, w: 3.3, h: 0.65, fontSize: 13 });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x + 2.1, y: 4.6, w: 1.5, h: 0.42, fill: { color: p.tagc }, line: { color: p.tagc, width: 0 }, rectRadius: 0.2, objectName: "tag" });
    T(s, p.tag, { x: x + 2.1, y: 4.6, w: 1.5, h: 0.42, fontSize: 12, bold: true, color: C.background1, align: "center", valign: "middle" });
  }
  source(s, "Illustrative applicants scored by the trained Logistic Regression; approval if PD < 0.235. Bank rule = no bad SLIK record and declared DTI ≤ 30%.");
  s.addNotes(`To make the model concrete, I scored three illustrative applicants. Pak Budi, a ride-hailing driver with a 4.9 rating and four years on the platform, is approved by both the model and the bank rule. Bu Sari runs a warung; she under-declares her income, so her declared DTI is 36 percent and the rule rejects her. But her e-wallet shows higher real income and strong payment discipline, so the model predicts only ${pct(P[1].PD)} default probability and approves her — an inclusion win. Dimas is the opposite: his declared income looks great, so the rule approves him, but his income is very volatile, he is behind on paylater and spends at high-risk merchants. The model predicts ${pct(P[2].PD, 0)} and sends him to manual review.`);

  // ======================= 17. FORECAST =======================
  const F = R.forecast;
  s = content("Prediction & Forecast", "Forecast: scoring the 2027 applicant cohort", "At the same risk as today’s rule, the model would approve 17 percentage points more informal households");
  s.addChart(pres.charts.BAR, [
    { name: "Approval rate (%)", labels: ["Traditional rule", "ML model (PD < 0.235)", "ML at the rule's risk level"], values: [+(F.rule_approval * 100).toFixed(1), +(F.ml_approval * 100).toFixed(1), +(F.same_risk_ml_approval * 100).toFixed(1)] },
    { name: "Realised default among approved (%)", labels: ["Traditional rule", "ML model (PD < 0.235)", "ML at the rule's risk level"], values: [+(F.rule_realised_default * 100).toFixed(1), +(F.ml_realised_default * 100).toFixed(1), +(F.rule_realised_default * 100).toFixed(1)] },
  ], chartBase({ x: 0.6, y: 1.7, w: 7.5, h: 4.85, barDir: "col", barGrouping: "clustered", chartColors: ["0F2A3D", "C8553D"], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0.0"%"',
    valAxisHidden: true, valGridLine: { style: "none" }, showLegend: true, legendPos: "b", showTitle: true, title: `2027 cohort: ${F.n.toLocaleString("en-US")} new informal applicants (drifted: more paylater use, more high-risk spending)`, barGapWidthPct: 60, objectName: "chart-forecast" }));
  const fc = [
    [`+${((F.same_risk_ml_approval - F.rule_approval) * 100).toFixed(1)} pp`, `≈ ${Math.round((F.same_risk_ml_approval - F.rule_approval) * F.n)} more households per ${F.n.toLocaleString("en-US")} applicants approved at equal risk`],
    [`AUC ${f3(F.auc_new)}`, "discrimination holds on unseen, drifted data"],
    [`${pct(F.mean_pd)} vs ${pct(F.actual_rate)}`, "forecast vs realised cohort default — drift causes under-prediction → recalibrate quarterly"],
  ];
  fc.forEach((e, i) => {
    card(s, 8.45, 1.7 + i * 1.65, 4.25, 1.5);
    T(s, e[0], { x: 8.7, y: 1.82 + i * 1.65, w: 3.8, h: 0.55, fontSize: 26, bold: true, color: i === 2 ? C.text1 : C.accent1 });
    T(s, e[1], { x: 8.7, y: 2.4 + i * 1.65, w: 3.8, h: 0.75, fontSize: 13, color: C.text2 });
  });
  source(s, `Forecast portfolio: Rp ${F.ml_loan_volume_bn.toFixed(0)} bn of loans approved, expected loss Rp ${F.ml_expected_loss_bn.toFixed(1)} bn (Σ PD × LGD × loan).`);
  s.addNotes(`For the forecast I scored a new cohort of 2,000 applicants for 2027, generated with drift: more paylater use and more high-risk spending. The traditional rule approves ${pct(F.rule_approval)} with a realised default rate of ${pct(F.rule_realised_default)}. The ML model approves ${pct(F.ml_approval)} with a lower default rate of ${pct(F.ml_realised_default)}. If we hold risk exactly at the rule's level, the model could approve ${pct(F.same_risk_ml_approval)} — 17 percentage points more, about 340 additional households per 2,000 applicants. AUC stays at ${f3(F.auc_new)}, so ranking is stable. But the average predicted PD is ${pct(F.mean_pd)} against an actual ${pct(F.actual_rate)}: drift makes the model too optimistic, so it must be recalibrated regularly.`);

  // ======================= 18. SUMMARY =======================
  pres.addSection({ title: "Conclusion" });
  s = content("Conclusion", "Summary: Logistic Regression is the best model", "Simple, well-regularised and transparent beats complex when signal is mostly additive and data is limited");
  card(s, 0.6, 1.75, 3.6, 4.8, C.text1, "winner-card");
  T(s, "Best model", { x: 0.9, y: 1.95, w: 3, h: 0.35, fontSize: 14, color: "9FB3C2" });
  T(s, "Logistic Regression", { x: 0.9, y: 2.3, w: 3.1, h: 0.9, fontSize: 26, bold: true, color: C.background1 });
  T(s, [{ text: `Test AUC ${f3(lr.test_auc)}`, options: { breakLine: true } }, { text: `KS ${f3(lr.ks)} · Gini ${f3(lr.gini)}`, options: { breakLine: true } }, { text: `Brier ${f3(lr.brier)} (best calibrated)`, options: { breakLine: true } }, { text: `Profit Rp ${lr.profit_bn.toFixed(1)} bn (+63% vs rule)` }],
    { x: 0.9, y: 3.35, w: 3.1, h: 1.6, fontSize: 15, color: "F2B8A8", paraSpaceAfter: 4 });
  T(s, "Digital data lifts AUC 0.67 → 0.81 and could include +17 pp more households at equal risk.", { x: 0.9, y: 5.1, w: 3.1, h: 1.2, fontSize: 13, color: "DCE5EC" });
  T(s, "Why it outperformed", { x: 4.55, y: 1.75, w: 3.9, h: 0.45, fontSize: 19, bold: true });
  T(s, [
    { text: "Bias–variance: ", options: { bold: true } }, { text: "~550 defaults in training — L2-regularised LR has the lowest variance (CV AUC 0.793 ± 0.015, highest of all).", options: { breakLine: true } },
    { text: "Additive signal: ", options: { bold: true } }, { text: "risk is mostly monotone in log-odds; the engineered e-wallet DTI absorbs the main threshold effect.", options: { breakLine: true } },
    { text: "Calibration: ", options: { bold: true } }, { text: "lowest Brier score → PDs usable for pricing and PSAK 71 provisioning.", options: { breakLine: true } },
    { text: "Parsimony: ", options: { bold: true } }, { text: "AUC gap to Gradient Boosting is not significant → Occam’s razor + OJK explainability favour LR." },
  ], { x: 4.55, y: 2.3, w: 3.9, h: 4.2, fontSize: 13, paraSpaceAfter: 9 });
  T(s, "Challenges & future work", { x: 8.8, y: 1.75, w: 3.9, h: 0.45, fontSize: 19, bold: true });
  T(s, [
    { text: "Interactions must be hand-engineered", options: { bold: true, breakLine: true } }, { text: "→ test GAM / EBM or monotone-constrained boosting.", options: { breakLine: true } },
    { text: "Drift & calibration", options: { bold: true, breakLine: true } }, { text: "→ quarterly recalibration, PSI monitoring.", options: { breakLine: true } },
    { text: "Fairness", options: { bold: true, breakLine: true } }, { text: `→ casual labourers approved only ${pct(R.fairness.approval_rate["Casual labourer"], 0)}; audit group outcomes.`, options: { breakLine: true } },
    { text: "Real data & privacy", options: { bold: true, breakLine: true } }, { text: "→ partner with a licensed PKA under UU PDP; add reject inference.", options: { breakLine: true } },
    { text: "Gaming of digital signals", options: { bold: true, breakLine: true } }, { text: "→ Goodhart’s law; prefer hard-to-fake features." },
  ], { x: 8.8, y: 2.3, w: 3.9, h: 4.2, fontSize: 13, paraSpaceAfter: 3 });
  s.addNotes("To summarise: logistic regression is the best model. Why did the simplest model win? First, bias and variance: with only about 550 defaults in training, flexible models overfit, while the regularised logistic regression has the highest and most stable cross-validated AUC. Second, the risk signal is mostly additive and monotone in log-odds, and my engineered e-wallet DTI captures the main threshold effect. Third, it is the best calibrated, so its probabilities can be used directly for pricing and IFRS 9 / PSAK 71 provisioning. Fourth, its edge over gradient boosting is not statistically significant, so parsimony and regulatory explainability tip the balance. Challenges remain: interactions must be engineered by hand, drift requires recalibration, casual labourers are still under-served, real data must respect the PDP Law, and applicants may learn to game digital signals.");

  // ======================= 19. CLOSING =======================
  s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "Conclusion" });
  s.addText("Thank you — questions?", { placeholder: "title" });
  s.addText("A payslip measures employment. A digital footprint measures behaviour. For 85 million informal workers, that difference decides who gets a home.", { placeholder: "body" });
  T(s, [{ text: "Code & data: ", options: { bold: true, color: "F2B8A8" } }, { text: "github.com/Maeckyy/Individual-Project", options: { color: C.background1, hyperlink: { url: "https://github.com/Maeckyy/Individual-Project" } } }],
    { x: 0.7, y: 5.55, w: 8, h: 0.4, fontSize: 16 });
  T(s, "Full write-up with model formulas on LinkedIn  ·  [Your Name]", { x: 0.7, y: 6.0, w: 8, h: 0.4, fontSize: 14, color: "9FB3C2" });
  await iconDot(s, 9.6, 2.1, 2.6, "FaGithub", "1C4058");
  s.addNotes("Thank you. The key message: a payslip measures employment, but a digital footprint measures behaviour — and for 85 million informal workers that difference can decide who gets a home. All code and data are on my GitHub. I am happy to take your questions.");

  const out = path.join(__dirname, "Inclusive_Digital_KPR.pptx");
  await pres.writeFile({ fileName: out });
  await applyTheme(out, THEME);
  console.log("wrote", out);
})();
