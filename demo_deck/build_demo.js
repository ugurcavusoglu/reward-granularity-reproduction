// Demo deck: our re-measurement of the paper's released checkpoints (English part).
// Style follows the group's existing demo slides: Cambria/Calibri, navy/teal/orange/red on white.
const pptxgen = require("pptxgenjs");
// Optional: a helper that writes THEME's colors into the .pptx theme (pptxgenjs cannot).
const { applyTheme } = process.env.PPTX_SKILL ? require(process.env.PPTX_SKILL + "/scripts/apply_theme.js") : {};

// ---- Measured numbers (Colab L4, vLLM greedy, GSM8K test n = 1,319; summary.csv 2026-12-05) ----
const MODELS = ["Process", "Hybrid 0.9", "Hybrid 0.5", "Hybrid 0.1", "Outcome"];
const LAMBDA = [1.0, 0.9, 0.5, 0.1, 0.0];
const PAPER = [63.73, 61.10, 57.40, 49.30, 53.75];
const ACC = [48.29, 47.76, 50.72, 51.93, 53.45];
const REWARD = [61.54, 59.86, 57.20, 52.82, 53.45];
const TIERS = ["Easy (2-3 steps, n = 697)", "Medium (4-5, n = 472)", "Hard (6+, n = 150)"];
const TIER_ACC = { Process: [60.0, 39.0, 23.3], Outcome: [64.4, 44.5, 30.7], Base: [52.4, 32.8, 27.3] };
const BASE_ACC = 42.53; // Qwen2.5-0.5B without RL, same step-by-step prompt (paper: 33.13 without chain of thought)

const THEME = {
  name: "G08 Demo",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1B2430", lt1: "FFFFFF", dk2: "14323F", lt2: "EEF3F4",
    accent1: "0F6B7A", accent2: "E0892B", accent3: "D62828", accent4: "2E8B57",
    accent5: "6B7785", accent6: "5B7F95", hlink: "0F6B7A", folHlink: "5B7F95",
  },
};
const HEX = { text: "1B2430", navy: "14323F", panel: "EEF3F4", gray: "6B7785", red: "D62828",
              teal: "0F6B7A", green: "2E8B57", orange: "E0892B", slate: "5B7F95", white: "FFFFFF", grid: "D9E1E4" };

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5 in, same as the existing deck
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = "Reward Granularity in RLVR: our re-measurement";
const C = pres.SchemeColor;

pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: HEX.white },
  objects: [
    { text: { text: "Reward Granularity in RLVR · arXiv 2607.02869",
              options: { x: 0.55, y: 7.0, w: 8, h: 0.3, fontSize: 9, color: C.accent5, fontFace: "Calibri" } } },
  ],
  slideNumber: { x: 12.3, y: 7.0, w: 0.5, h: 0.3, fontSize: 9, color: HEX.gray, align: "right" },
  placeholders: [],
});

function header(slide, num, title, subtitle) {
  let x = 0.55;
  if (num) {
    slide.addShape(pres.shapes.OVAL, { x: 0.55, y: 0.42, w: 0.52, h: 0.52, fill: { color: HEX.white },
      line: { color: HEX.navy, width: 1.5 }, objectName: "section number" });
    slide.addText(String(num), { x: 0.55, y: 0.42, w: 0.52, h: 0.52, align: "center", valign: "middle",
      fontFace: "Cambria", fontSize: 18, bold: true, color: C.text2, margin: 0, isTextBox: true });
    x = 1.2;
  }
  slide.addText(title, { x, y: 0.33, w: 12.6 - x, h: 0.7, fontFace: "Cambria", fontSize: 28, bold: true,
    color: C.text2, margin: 0, valign: "middle", isTextBox: true, objectName: "title" });
  if (subtitle) slide.addText(subtitle, { x: 0.55, y: 1.08, w: 12.2, h: 0.35, fontSize: 11, color: C.accent5,
    margin: 0, isTextBox: true, objectName: "subtitle" });
}

function note(slide, text, y = 6.62) {
  slide.addText(text, { x: 0.55, y, w: 12.2, h: 0.3, fontSize: 9, color: C.accent5, margin: 0, isTextBox: true,
    objectName: "footnote" });
}

// Callout box: fill is a hex color; head bold, body regular.
function callout(slide, x, y, w, h, fill, head, body, dark = true) {
  const fg = dark ? HEX.white : HEX.text;
  slide.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: fill }, line: { color: fill },
    objectName: "callout " + head.slice(0, 20) });
  slide.addText([
    { text: head, options: { bold: true, fontSize: 13, color: fg, breakLine: true } },
    { text: body, options: { fontSize: 12, color: fg } },
  ], { x: x + 0.15, y: y + 0.1, w: w - 0.3, h: h - 0.2, valign: "middle", margin: 0, isTextBox: true,
       paraSpaceAfter: 4 });
}

// Example card: a real model answer with the failing line in red and a one-line diagnosis.
// o = { tag, color, q, lines: [{ t, bad }], head, body, qh, lh }
function exampleCard(slide, x, y, w, h, o) {
  const qh = o.qh || 0.62, lh = o.lh || 0.72;
  slide.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: HEX.panel }, line: { color: HEX.panel },
    objectName: "example " + o.tag.slice(0, 24) });
  slide.addText(o.tag, { x: x + 0.15, y: y + 0.08, w: w - 0.3, h: 0.3, fontSize: 12, bold: true, color: o.color,
    margin: 0, valign: "middle", isTextBox: true });
  slide.addText([{ text: "Q  ", options: { bold: true } }, { text: o.q }], { x: x + 0.15, y: y + 0.42, w: w - 0.3,
    h: qh, fontSize: 11, color: HEX.text, margin: 0, valign: "top", isTextBox: true });
  const ly = y + 0.42 + qh + 0.04;
  slide.addShape(pres.shapes.RECTANGLE, { x: x + 0.15, y: ly, w: w - 0.3, h: lh, fill: { color: HEX.white },
    line: { color: HEX.grid, width: 0.75 } });
  slide.addText(o.lines.map((l, i) => ({ text: l.t, options: { color: l.bad ? HEX.red : HEX.text, bold: !!l.bad,
    breakLine: i < o.lines.length - 1 } })), { x: x + 0.25, y: ly + 0.02, w: w - 0.5, h: lh - 0.04,
    fontFace: "Courier New", fontSize: 10, valign: "middle", margin: 0, isTextBox: true });
  const vy = ly + lh + 0.06;
  slide.addText([{ text: o.head + "  ", options: { bold: true, color: o.color } }, { text: o.body }],
    { x: x + 0.15, y: vy, w: w - 0.3, h: y + h - vy - 0.06, fontSize: 11, color: HEX.text, margin: 0,
      valign: "top", isTextBox: true });
}

const chartBase = () => ({
  catAxisLabelColor: HEX.text, valAxisLabelColor: HEX.gray, catAxisLabelFontSize: 11, valAxisLabelFontSize: 10,
  catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt", dataLabelFontFace: "+mn-lt",
  legendFontFace: "+mn-lt", titleFontFace: "+mn-lt",
  valGridLine: { color: HEX.grid, size: 0.75 }, catGridLine: { style: "none" },
  showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 10, dataLabelColor: HEX.text,
  showLegend: true, legendPos: "b", legendFontSize: 11, legendColor: HEX.text,
  valAxisMinVal: 0, barGapWidthPct: 60,
});

// ---------------- Slide 1: setup ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Our check: setup",
    "We re-measured the paper's own trained models on the same test set · the authors' code is not released");
  const H = (t) => ({ text: t, options: { bold: true, color: HEX.white, fill: { color: HEX.navy }, align: "center" } });
  const L = (t) => ({ text: t, options: { bold: true } });
  const rows = [
    [H(""), H("Paper"), H("Our check")],
    [L("Models"), "Qwen2.5-0.5B + GRPO, 5 reward settings", "The 5 trained checkpoints published on Hugging Face*"],
    [L("Test data"), "GSM8K test, 1,319 questions", "Same 1,319 questions"],
    [L("Prompt"), "VERL GSM8K prompt", "Same instruction (\"Let's think step by step … ####\")"],
    [L("Decoding"), "not stated", "Greedy, up to 1,024 new tokens"],
    [L("Metrics"), "\"Final-answer accuracy\"", "Final-answer accuracy and the paper's training reward"],
    [L("Hardware"), "1× A100 80 GB, VERL + vLLM", "Google Colab L4, vLLM (~2.5 min per model)"],
  ];
  s.addTable(rows, { x: 0.55, y: 1.65, w: 7.6, colW: [1.4, 2.9, 3.3], fontSize: 12, color: HEX.text,
    fontFace: "Calibri", valign: "middle", rowH: 0.56, border: { type: "solid", color: HEX.white, pt: 1 },
    fill: { color: HEX.panel }, objectName: "setup table" });
  const items = [["Accuracy vs Table 2", "what the models really score"],
                 ["One answer, two scores", "accuracy vs partial credit"],
                 ["Table 2 vs the training reward", "which number did the paper report?"],
                 ["By difficulty", "easy, medium, hard questions"]];
  items.forEach(([h, b], i) => {
    const y = 1.65 + i * 1.02;
    s.addShape(pres.shapes.RECTANGLE, { x: 8.6, y, w: 4.2, h: 0.86, fill: { color: HEX.panel }, line: { color: HEX.panel } });
    s.addShape(pres.shapes.OVAL, { x: 8.78, y: y + 0.2, w: 0.46, h: 0.46, fill: { color: HEX.teal }, line: { color: HEX.teal } });
    s.addText(String(i + 1), { x: 8.78, y: y + 0.2, w: 0.46, h: 0.46, align: "center", valign: "middle", bold: true,
      fontSize: 14, color: HEX.white, margin: 0, isTextBox: true });
    s.addText([{ text: h, options: { bold: true, fontSize: 13, color: HEX.text, breakLine: true } },
               { text: b, options: { fontSize: 12, color: HEX.gray } }],
      { x: 9.42, y: y + 0.08, w: 3.3, h: 0.7, valign: "middle", margin: 0, isTextBox: true });
  });
  note(s, "* Hugging Face user palandyeanagha (likely the first author; not confirmed). Process = λ 1.0, outcome = λ 0.0, hybrids = λ·process + (1−λ)·outcome.");
  s.addNotes("We did not retrain. We took the five trained models that appear to be the authors' own, ran them on the same 1,319 GSM8K test questions with the same instruction, and scored each answer two ways: final-answer accuracy, and the reward function the model was trained with.");
}

// ---------------- Slide 2: accuracy vs Table 2 ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, 1, "Accuracy vs the paper's Table 2",
    "Final-answer accuracy on all 1,319 test questions · one greedy answer per question · ±2.7 points 95% CI per bar");
  s.addChart(pres.charts.BAR, [
    { name: "Paper, Table 2", labels: MODELS, values: PAPER },
    { name: "Our measured accuracy", labels: MODELS, values: ACC },
  ], { x: 0.4, y: 1.55, w: 7.9, h: 4.95, barDir: "col", ...chartBase(), chartColors: [HEX.gray, HEX.teal],
       valAxisMaxVal: 70, valAxisMajorUnit: 10, valAxisTitle: "test accuracy (%)", showValAxisTitle: true,
       valAxisTitleColor: HEX.gray, valAxisTitleFontSize: 10, dataLabelFormatCode: "0.0", objectName: "accuracy chart" });
  callout(s, 8.6, 1.65, 4.2, 1.45, HEX.red, "Process: 63.7 → 48.3",
    "The paper's best model loses 15 points when only the final answer counts");
  callout(s, 8.6, 3.25, 4.2, 1.45, HEX.teal, "All five land at 48–53%",
    "Outcome-only is the highest (53.5%), not the lowest");
  callout(s, 8.6, 4.85, 4.2, 1.45, HEX.panel, "Outcome matches the paper",
    "53.5 vs 53.75: for λ = 0 the reward is the accuracy itself", false);
  note(s, "Accuracy = final answer (\\boxed{}, else ####, else last number) within 1e-5 of the ground truth. Base model (not in the chart): 42.5% with the same prompt; the paper's 33.13% was measured without chain of thought.");
  s.addNotes("Gray is what the paper reports, teal is what we measured. Only the outcome model agrees. The more process reward a model was trained with, the bigger the gap, and the ranking flips: outcome is best on real accuracy.");
}

// ---------------- Slide 3: one answer, two scores ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, 2, "One answer, two scores",
    "A real answer of the process model (test question #1128) · scored by final answer and by the step reward");
  s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 1.6, w: 7.7, h: 0.95, fill: { color: HEX.panel }, line: { color: HEX.panel } });
  s.addText([{ text: "Question  ", options: { bold: true } },
             { text: "Liam is 16 years old now. Two years ago, Liam's age was twice the age of Vince. How old is Vince now?" }],
    { x: 0.7, y: 1.65, w: 7.4, h: 0.85, fontSize: 13, color: HEX.text, valign: "middle", margin: 0, isTextBox: true });
  const H = (t) => ({ text: t, options: { bold: true, color: HEX.white, fill: { color: HEX.navy }, align: "center" } });
  const ok = (t) => ({ text: t, options: { color: HEX.green, bold: true, align: "center" } });
  const bad = (t) => ({ text: t, options: { color: HEX.red, bold: true, align: "center" } });
  s.addTable([
    [H("Reference step"), H("Model wrote"), H("Match")],
    ["16 − 2 = 14", { text: "16 − 2 = 14", options: { align: "center" } }, ok("✓")],
    ["14 / 2 = 7", { text: "14 / 2 = 7", options: { align: "center" } }, ok("✓")],
    ["7 + 2 = 9", { text: "(missing)", options: { align: "center", color: HEX.gray } }, bad("✗")],
    [{ text: "Final answer: 9", options: { bold: true } }, bad("7"), bad("✗")],
  ], { x: 0.55, y: 2.8, w: 7.7, colW: [2.9, 2.9, 1.9], fontSize: 14, color: HEX.text, valign: "middle", rowH: 0.62,
       border: { type: "solid", color: HEX.white, pt: 1 }, fill: { color: HEX.panel }, objectName: "step table" });
  callout(s, 8.6, 1.6, 4.2, 1.5, HEX.red, "Accuracy: 0", "The final answer is wrong (7 instead of 9)");
  callout(s, 8.6, 3.25, 4.2, 1.5, HEX.teal, "Process reward: 0.67", "2 of 3 reference steps appear in the answer");
  callout(s, 8.6, 4.9, 4.2, 1.3, HEX.panel, "Same answer, different number",
    "A table built from the reward counts this answer as two-thirds right", false);
  note(s, "Process reward (paper Eq. 1, our reading): share of the reference <<calc>> results found among the model's step results, ×0.95 if it writes > 1.5× the reference step count.");
  s.addNotes("This is why the two scores differ. The model solved the first two steps and forgot the last one. Accuracy gives zero. The process reward gives 0.67. Averaged over the test set, process-trained models score far higher on reward than on accuracy.");
}

// ---------------- Slide 4: Table 2 vs training reward ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, 3, "Table 2 tracks the training reward",
    "Same answers, scored with the reward each model was trained with (λ·process + (1−λ)·outcome)");
  const H = (t) => ({ text: t, options: { bold: true, color: HEX.white, fill: { color: HEX.navy }, align: "center" } });
  const c = (t, o = {}) => ({ text: t, options: { align: "center", ...o } });
  const rows = [[H("Model"), H("λ"), H("Paper, Table 2"), H("Our mean reward"), H("Our accuracy")]];
  MODELS.forEach((m, i) => {
    const gap = Math.abs(REWARD[i] - PAPER[i]);
    rows.push([{ text: m, options: { bold: true } }, c(LAMBDA[i].toFixed(1)), c(PAPER[i].toFixed(2)),
      c(REWARD[i].toFixed(1), { bold: true, color: gap <= 2.5 ? HEX.green : HEX.orange }), c(ACC[i].toFixed(1))]);
  });
  s.addTable(rows, { x: 0.55, y: 1.65, w: 7.7, colW: [1.7, 0.8, 1.75, 1.8, 1.65], fontSize: 14, color: HEX.text,
    valign: "middle", rowH: 0.62, border: { type: "solid", color: HEX.white, pt: 1 }, fill: { color: HEX.panel },
    objectName: "reward table" });
  callout(s, 8.6, 1.65, 4.2, 1.45, HEX.green, "4 of 5 within 2.2 points",
    "The paper's numbers follow the mean training reward, not accuracy");
  callout(s, 8.6, 3.25, 4.2, 1.45, HEX.orange, "Hybrid 0.1 is the exception",
    "52.8 vs 49.3: the paper's \"anomaly\" does not show up in our numbers");
  callout(s, 8.6, 4.85, 4.2, 1.45, HEX.panel, "Why this can happen",
    "Fig. 4 calls the curves \"validation accuracy\"; VERL's validation score is the mean of the reward function", false);
  note(s, "Green = within 2.5 points of Table 2. Our step matcher is a reconstruction; the authors' exact matcher may differ slightly.", 5.6);
  s.addNotes("If we score the same answers with the training reward, the paper's numbers come back for four of the five models. Our reading: Table 2 reports the mean validation reward that VERL logs, which for process-weighted models includes partial credit. Hybrid 0.1 does not fit, so we say 'likely', not 'certainly'.");
}

// ---------------- Slide 4b: why are our numbers lower? ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Why are our numbers lower than the paper's?",
    "Seven possible explanations for the 15-point gap of the process model, and what we did to test each");
  const H = (t) => ({ text: t, options: { bold: true, color: HEX.white, fill: { color: HEX.navy }, align: "center" } });
  const V = (t, color) => ({ text: t, options: { bold: true, color, align: "center" } });
  const yes = (t) => V(t, HEX.green), no = (t) => V(t, HEX.red), open = (t) => V(t, HEX.orange);
  const B = (t) => ({ text: t, options: { bold: true } });
  s.addTable([
    [H("Possible explanation"), H("What we checked"), H("Verdict")],
    [B("Table 2 reports the training reward"), "Mean reward of the same answers: within 2.2 points of Table 2 for 4 of 5 models", yes("Explains it")],
    [B("Our scoring is too strict"), "Four looser scorers, up to \"answer anywhere in the text\": process tops out at 58.7, outcome jumps to 63.0", no("Ruled out")],
    [B("Our hardware or library"), "Two setups (Mac/MLX and Colab/vLLM) agree within 1.5 points", no("Ruled out")],
    [B("Answers cut off at 1,024 tokens"), "Only 13 of 1,319 process answers hit the limit", no("Ruled out")],
    [B("Wrong prompt format"), "Chat template vs raw prompt on 64 questions: raw is better (50.0 vs 45.3); we use raw", no("Ruled out")],
    [B("Not the paper's checkpoints"), "Names match the 5 settings; outcome reproduces Table 2 (53.5 vs 53.75)", open("Unlikely")],
    [B("Different decoding"), "The paper does not state it; we use greedy, the usual choice for evaluation", open("Not tested")],
  ], { x: 0.55, y: 1.6, w: 12.25, colW: [3.4, 7.05, 1.8], fontSize: 12, color: HEX.text, valign: "middle", rowH: 0.6,
       border: { type: "solid", color: HEX.white, pt: 1 }, fill: { color: HEX.panel }, objectName: "explanations table" });
  note(s, "Sources: results/colab_l4/summary.csv, lenient_scoring.csv, results/mlx_mac/summary.md (pilot) in the project repository.");
  s.addNotes("The obvious question is whether our setup is the problem. We tested each explanation we could think of. Looser scoring, a different machine, truncation and the prompt format all fail to close the gap. The one explanation that reproduces the paper's numbers is that Table 2 reports the mean training reward. Two things remain open: we cannot prove the checkpoints are the authors', and the paper does not state its decoding settings.");
}

// ---------------- Slide 5: by difficulty ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, 4, "By difficulty",
    "Accuracy by the number of solution steps (the paper's difficulty definition) · all 1,319 test questions");
  const series = [
    { name: "Process", labels: TIERS, values: TIER_ACC.Process },
    { name: "Outcome", labels: TIERS, values: TIER_ACC.Outcome },
  ];
  const colors = [HEX.teal, HEX.orange];
  if (TIER_ACC.Base[0] !== null) { series.unshift({ name: "Base (no RL)", labels: TIERS, values: TIER_ACC.Base }); colors.unshift(HEX.gray); }
  s.addChart(pres.charts.BAR, series, { x: 0.4, y: 1.55, w: 7.9, h: 4.95, barDir: "col", ...chartBase(),
    chartColors: colors, valAxisMaxVal: 80, valAxisMajorUnit: 10, dataLabelFormatCode: "0.0",
    valAxisTitle: "test accuracy (%)", showValAxisTitle: true, valAxisTitleColor: HEX.gray, valAxisTitleFontSize: 10,
    objectName: "difficulty chart" });
  callout(s, 8.6, 1.65, 4.2, 1.45, HEX.orange, "Outcome ≥ process at every level",
    "+4.4 easy, +5.5 medium, +7.4 hard");
  callout(s, 8.6, 3.25, 4.2, 1.45, HEX.red, "Hard: process ≤ untrained base",
    "23.3% vs 27.3% for the base model (within noise); outcome adds only +3.4");
  callout(s, 8.6, 4.85, 4.2, 1.45, HEX.panel, "Small hard group",
    "Only 150 hard questions: ±7 points 95% CI there", false);
  note(s, "Steps = non-empty solution lines before \"####\" in the reference answer; our split gives 697 / 472 / 150 (paper: 696 / 472 / 151).");
  s.addNotes("The paper argues process rewards help on harder, longer problems. On final-answer accuracy we see the opposite: outcome is ahead at every difficulty level, by the most on hard questions, though that group is small.");
}

// ---------------- Slide 6: English examples ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, 5, "English: two right, two wrong",
    "Real answers of the process model (λ = 1) on GSM8K test questions · top: strengths · bottom: typical failures (failing line in red)");
  const W = 6.0, H = 2.45, X2 = 6.78, Y1 = 1.55, Y2 = 4.12;
  exampleCard(s, 0.55, Y1, W, H, { tag: "✓ Clean multi-step solution · #36", color: HEX.green,
    q: "Terry eats 2 yogurts a day. They are currently on sale at 4 yogurts for $5.00. How much does he spend on yogurt over 30 days?",
    lines: [{ t: "2 × 30 = 60 yogurts" }, { t: "60 / 4 = 15 packs" }, { t: "15 × 5 = 75   → \\boxed{75}" }],
    head: "All 3 reference steps found:", body: "accuracy 1, process reward 1.0." });
  exampleCard(s, X2, Y1, W, H, { tag: "✓ Right, by its own route · #66", color: HEX.green,
    q: "Four schools each send a girls' and a boys' basketball team of 5 players, and a coach for each team. In total, how many people have all of the schools sent?",
    lines: [{ t: "players: 4 × (5 + 5) = 40" }, { t: "coaches: 4 × 2 = 8" }, { t: "40 + 8 = 48   → \\boxed{48}" }],
    head: "Correct (48), but process reward only 0.2:", body: "a valid route that differs from the reference steps gets little credit." });
  exampleCard(s, 0.55, Y2, W, H, { tag: "✗ Misreads the question · #436", color: HEX.red,
    q: "Rory makes a cake that weighs 20 ounces. She cuts into 8 pieces. Rory and her mom each have a piece. How much does the remaining cake weigh?",
    lines: [{ t: "total number of pieces is 8 + 8 = 16", bad: true }, { t: "20 − (8 × 8) = 20 − 64 = −44 ounces", bad: true }],
    head: "Pieces and ounces mixed up;", body: "a negative weight is accepted. Correct: 15." });
  exampleCard(s, X2, Y2, W, H, { tag: "✗ Drops a fact, flips the relation · #1188", color: HEX.red,
    q: "Digimon had its 20th anniversary. When it came out John was twice as old as Jim. If John is 28 now how old is Jim?",
    lines: [{ t: "John is twice as old as Jim, so" }, { t: "Jim is 2 × 28 = 56 years old", bad: true }],
    head: "Ignores \"20 years ago\" and doubles the wrong person:", body: "Jim ends up older than John. Correct: 24." });
  note(s, "Greedy decoding, up to 1,024 tokens; questions and answers shortened to the relevant lines (#66 question paraphrased). Labels are ours, from reading the answers.");
  s.addNotes("Strengths first: the model writes clear multi-step solutions, and sometimes finds its own valid route. But look at #66: the answer is right, yet the process reward is only 0.2, because its intermediate numbers differ from the reference solution. Then two typical failures: fluent steps that misread the question, or drop a fact and flip a relation. Another one we saw: #679 sets up a ratio as 36/36 instead of 36/6.");
}

// ---------------- Turkish section (only with INCLUDE_TR=1) ----------------
const TR_LABELS = ["Base (no RL)", "Process", "Hybrid 0.9", "Hybrid 0.5", "Hybrid 0.1", "Outcome"];
const EN_ALL = [BASE_ACC, ...ACC.slice(0, 4), ACC[4]];
const TR_ALL = [2.58, 3.94, 4.62, 4.78, 4.32, 4.78];
// Our own Turkish run, filled after training: { acc_tr, acc_en, steps, curve: [[step, reward, acc], ...] }
const TR_TRAIN = process.env.TR_TRAIN ? JSON.parse(require("fs").readFileSync(process.env.TR_TRAIN, "utf8")) : null;
if (process.env.INCLUDE_TR === "1") {
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, 6, "Turkish: the same models collapse",
    "Same 1,319 questions in Turkish (NovusResearch/gsm8k-Translated-TR) · scored against the English answers");
  s.addChart(pres.charts.BAR, [
    { name: "English", labels: TR_LABELS, values: EN_ALL },
    { name: "Turkish", labels: TR_LABELS, values: TR_ALL },
  ], { x: 0.4, y: 1.55, w: 7.9, h: 4.95, barDir: "col", ...chartBase(), chartColors: [HEX.teal, HEX.red],
       valAxisMaxVal: 60, valAxisMajorUnit: 10, dataLabelFormatCode: "0.0", valAxisTitle: "test accuracy (%)",
       showValAxisTitle: true, valAxisTitleColor: HEX.gray, valAxisTitleFontSize: 10, catAxisLabelFontSize: 10,
       objectName: "turkish chart" });
  callout(s, 8.6, 1.65, 4.2, 1.45, HEX.red, "48–53% → 3–5%",
    "Every English-trained model fails on the same questions in Turkish");
  callout(s, 8.6, 3.25, 4.2, 1.45, HEX.teal, "Loops, not wrong arithmetic",
    "About half the answers repeat lines until the 1,024-token limit; others switch to English and misread");
  callout(s, 8.6, 4.85, 4.2, 1.45, HEX.panel, "The base model fails too (2.6%)",
    "RL did not break Turkish; the 0.5B model never handled it", false);
  note(s, 'Turkish prompt: question + "Adım adım düşün ve son cevabı #### işaretinden sonra yaz." Greedy, 1,024 tokens. Answers scored with the English ground truth.');
  s.addNotes("We asked the same models the same questions in Turkish. Accuracy drops from about 50% to about 4%. The untrained base model is just as bad, so this is not damage from RL: a 0.5B model trained on English math simply cannot do Turkish math.");

  // Turkish examples: what the 4% looks like
  const e = pres.addSlide({ masterName: "CONTENT" });
  header(e, 7, "Turkish: two right, two wrong",
    "Real answers of the same process model to the Turkish questions · top: the rare right answers · bottom: the usual failures");
  const W = 6.0, H = 2.45, X2 = 6.78, Y1 = 1.55, Y2 = 4.12;
  exampleCard(e, 0.55, Y1, W, H, { tag: "✓ Fluent Turkish, every step right · #251", color: HEX.green,
    q: "Travis'in tabletinde 61 uygulama vardı. Artık kullanmadığı 9 uygulamayı sildi ve 18 uygulama daha indirdi. Şu anda tabletinde kaç uygulama var?",
    lines: [{ t: "Yani, 61 - 9 = 52 uygulama var." }, { t: "Yani, 52 + 18 = 70 uygulama var." }],
    head: "Accuracy 1, process reward 1.0:", body: "on short, two-step questions the model can work in Turkish." });
  exampleCard(e, X2, Y1, W, H, { tag: "✓? Right answer, wrong reasoning · #337", color: HEX.orange,
    q: "Luke 2 sosisli yedi. Thomas, Luke'tan üç kat daha fazla yedi. John, Thomas'ın yediğinin yarısını yedi. John, Luke'tan kaç tane fazla yemiştir?",
    lines: [{ t: "Luke + Thomas + John = 20", bad: true }, { t: "20 - (3 + 6) = 11 ... 12 - 11 = 1", bad: true }],
    head: "Final answer 1 is correct by luck:", body: "an outcome-only reward would score it 1. Process reward 0.63." });
  exampleCard(e, 0.55, Y2, W, H, { tag: "✗ Loops until the token limit · #3", color: HEX.red,
    q: "James haftada 3 kez 3 sprint koşmaya karar verir. Her sprintte 60 metre koşuyor. Haftada toplam kaç metre koşuyor?",
    lines: [{ t: "- Bir sprint teki 60 metre koşuyor.", bad: true }, { t: "- Bir sprint teki 60 metre koşuyor.", bad: true },
            { t: "  ... repeated until 1,024 tokens, no answer", bad: true }],
    head: "Same model, same question in English: 540 ✓.", body: "759 of 1,319 Turkish answers hit the limit (13 in English)." });
  exampleCard(e, X2, Y2, W, H, { tag: "✗ Switches to English, misreads · #1", color: HEX.red,
    q: "Bir cübbe için 2 bolt mavi elyaf ve bunun yarısı kadar beyaz elyaf gerekir. Toplamda kaç cıvata alır?",
    lines: [{ t: "To determine the number of bolts needed" }, { t: "to make a cove ...  2 + 2 = 4", bad: true }],
    head: "Answers in English, reads \"cübbe\" as \"cove\", drops \"half as much\":", body: "2 + 2 instead of 2 + 1. Correct: 3." });
  note(e, "#337 question shortened. In #1 the dataset's translation itself turns \"bolt\" (of cloth) into \"cıvata\" (a screw): machine-translated data adds its own noise.");
  e.addNotes("The few right answers in Turkish are short, two-step questions, like #251. #337 is worth a look: the final answer is right, but the steps are nonsense. An outcome-only reward would give it full credit; the process reward gives partial credit. Most failures look like #3: the model repeats one sentence until it runs out of tokens, although it solves the same question in English. In #1 it falls back to English and misreads the question; note the translation itself is imperfect here.");

  if (TR_TRAIN) {
    const t = pres.addSlide({ masterName: "CONTENT" });
    header(t, 8, "Our Turkish GRPO run",
      `Qwen2.5-0.5B · paper config (GRPO, process reward, 64 × 5 rollouts, lr 1e-6, KL 0.001) · Turkish train questions · ${TR_TRAIN.steps} optimizer steps on one L4`);
    t.addChart(pres.charts.LINE, [
      { name: "Process reward (training)", labels: TR_TRAIN.curve.map((r) => String(r[0])), values: TR_TRAIN.curve.map((r) => +(100 * r[1]).toFixed(1)) },
      { name: "Accuracy (training answers)", labels: TR_TRAIN.curve.map((r) => String(r[0])), values: TR_TRAIN.curve.map((r) => +(100 * r[2]).toFixed(1)) },
    ], { x: 0.4, y: 1.55, w: 7.9, h: 4.95, ...chartBase(), showValue: false, chartColors: [HEX.teal, HEX.orange],
         lineSize: 2, lineDataSymbol: "none", valAxisTitle: "% (moving average)", showValAxisTitle: true,
         valAxisTitleColor: HEX.gray, valAxisTitleFontSize: 10, catAxisTitle: "optimizer step", showCatAxisTitle: true,
         catAxisTitleColor: HEX.gray, catAxisTitleFontSize: 10, catAxisLabelFrequency: Math.ceil(TR_TRAIN.curve.length / 8),
         objectName: "training curve" });
    callout(t, 8.6, 1.65, 4.2, 1.45, HEX.teal, `Turkish test: ${TR_ALL[0].toFixed(1)}% → ${TR_TRAIN.acc_tr.toFixed(1)}%`,
      "Base model before and after our run, same 1,319 questions");
    callout(t, 8.6, 3.25, 4.2, 1.45, HEX.panel, `English test: ${BASE_ACC.toFixed(1)}% → ${TR_TRAIN.acc_en.toFixed(1)}%`,
      "Does Turkish training keep or hurt English?", false);
    callout(t, 8.6, 4.85, 4.2, 1.45, HEX.orange, "Shorter than the paper",
      "1 epoch instead of 5 (time and budget); same method otherwise");
    t.addNotes("We then trained the base model ourselves with the paper's method on the Turkish training questions. The reward is computed from the English reference steps, so Turkish number formats do not matter.");
  }
}

// ---------------- Slide 6: takeaways ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Demo takeaways", "What our re-measurement says about the paper's main claim");
  const rows = [
    ["Real accuracy:", "all five reward settings reach 48–53% (base model 42.5% with the same prompt); outcome-only is the highest. The 10-point process advantage does not appear."],
    ["Table 2:", "for 4 of 5 models it matches the mean training reward (within 2.2 points), so it most likely reports reward, not accuracy."],
    ["Partial credit:", "an answer with a wrong final number can still score 0.67, which lifts process-weighted scores."],
    ["Limits of our check:", "our step matcher is a reconstruction (code not released); the checkpoints are assumed to be the authors'; one greedy run."],
  ];
  rows.forEach(([h, b], i) => {
    const y = 1.6 + i * 1.18;
    s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y, w: 12.2, h: 1.0, fill: { color: HEX.panel }, line: { color: HEX.panel } });
    s.addShape(pres.shapes.OVAL, { x: 0.78, y: y + 0.25, w: 0.5, h: 0.5, fill: { color: HEX.slate }, line: { color: HEX.slate } });
    s.addText(String(i + 1), { x: 0.78, y: y + 0.25, w: 0.5, h: 0.5, align: "center", valign: "middle", bold: true,
      fontSize: 14, color: HEX.white, margin: 0, isTextBox: true });
    s.addText([{ text: h + " ", options: { bold: true, color: i === 3 ? HEX.gray : HEX.red } },
               { text: b, options: { color: HEX.text } }],
      { x: 1.5, y: y + 0.1, w: 11.1, h: 0.8, fontSize: 15, valign: "middle", margin: 0, isTextBox: true });
  });
  note(s, "Numbers: Google Colab L4, vLLM 0.34, greedy decoding, GSM8K test (n = 1,319), 5 December 2026.");
  s.addNotes("Summary: on the measure most readers assume, final-answer accuracy, process rewards do not beat outcome rewards for this 0.5B model. The paper's headline numbers are most likely mean training rewards. We say 'most likely' because the step matcher is our reconstruction and one model does not fit.");
}

// ---------------- Backup 1: lenient scoring ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Backup: could a lenient scorer explain Table 2?",
    "Same answers, four ways to count a question as solved · all 1,319 test questions");
  const H = (t) => ({ text: t, options: { bold: true, color: HEX.white, fill: { color: HEX.navy }, align: "center" } });
  const c = (t, o = {}) => ({ text: t, options: { align: "center", ...o } });
  const LENIENT = { // strict, gt = last step, gt in any step, gt anywhere in the text
    Process: [48.3, 48.0, 51.5, 58.7], "Hybrid 0.9": [47.8, 31.3, 53.4, 59.4], "Hybrid 0.5": [50.7, 19.9, 58.0, 62.9],
    "Hybrid 0.1": [51.9, 48.2, 54.8, 60.9], Outcome: [53.4, 21.5, 56.8, 63.0] };
  const rows = [[H("Model"), H("Paper"), H("Final answer (ours)"), H("Answer = last step"), H("Answer in any step"),
                 H("Answer anywhere in text"), H("Training reward")]];
  MODELS.forEach((m, i) => rows.push([{ text: m, options: { bold: true } }, c(PAPER[i].toFixed(2)),
    ...LENIENT[m].map((v) => c(v.toFixed(1))), c(REWARD[i].toFixed(1), { bold: true, color: HEX.teal })]));
  s.addTable(rows, { x: 0.55, y: 1.65, w: 12.2, colW: [1.7, 1.3, 1.8, 1.8, 1.8, 2.0, 1.8], fontSize: 14,
    color: HEX.text, valign: "middle", rowH: 0.62, border: { type: "solid", color: HEX.white, pt: 1 },
    fill: { color: HEX.panel }, objectName: "lenient table" });
  callout(s, 0.55, 5.6, 6.0, 0.95, HEX.red, "Even \"anywhere in the text\" fails",
    "Process reaches 58.7, not 63.7, and outcome rises to 63.0: the ranking flips");
  callout(s, 6.75, 5.6, 6.0, 0.95, HEX.teal, "Only the training reward fits",
    "It reproduces the paper's numbers and order for 4 of 5 models");
  s.addNotes("If someone asks whether our answer extraction is too strict: no way of counting final answers, even the most lenient one, gives the paper's numbers or its ranking. Only the training reward does.");
}

// ---------------- Backup 2: fair baseline ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Backup: a fair baseline",
    "The paper's base model answered directly (no chain of thought); the RL models think step by step");
  s.addChart(pres.charts.BAR, [
    { name: "Paper's comparison", labels: ["Base", "Process", "Outcome"], values: [33.13, 63.73, 53.75] },
    { name: "Same prompt for all (ours)", labels: ["Base", "Process", "Outcome"], values: [BASE_ACC, ACC[0], ACC[4]] },
  ], { x: 0.4, y: 1.55, w: 7.9, h: 4.95, barDir: "col", ...chartBase(), chartColors: [HEX.gray, HEX.teal],
       valAxisMaxVal: 70, valAxisMajorUnit: 10, dataLabelFormatCode: "0.0", valAxisTitle: "test accuracy (%)",
       showValAxisTitle: true, valAxisTitleColor: HEX.gray, valAxisTitleFontSize: 10, objectName: "baseline chart" });
  callout(s, 8.6, 1.65, 4.2, 1.45, HEX.red, "Paper: +30.6 points from RL",
    "Base without chain of thought (33.1%) vs process with it (63.7%)");
  callout(s, 8.6, 3.25, 4.2, 1.45, HEX.teal, "Same prompt: +5.8 to +10.9",
    "Base with chain of thought reaches 42.5%; process 48.3%, outcome 53.5%");
  callout(s, 8.6, 4.85, 4.2, 1.45, HEX.panel, "Chain of thought alone: +9.4",
    "Part of the paper's gain comes from the prompt, not from RL", false);
  s.addNotes("Chain of thought means the model writes its steps before answering. It helps small models a lot. The paper compared a base model without it to RL models with it, so part of the reported gain is the prompt. With the same prompt everywhere, RL adds about 6 to 11 points.");
}

(async () => {
  const out = process.argv[2] || "G08_demo_our_check.pptx";
  await pres.writeFile({ fileName: out });
  if (applyTheme) await applyTheme(out, THEME);
  else console.warn("PPTX_SKILL not set: theme colors not applied, the deck uses Office's default palette");
  console.log("wrote", out);
})();
