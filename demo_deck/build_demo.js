// Demo deck: our re-measurement of the paper's released checkpoints (English part).
// Style follows the group's existing demo slides: Cambria/Calibri, navy/teal/orange/red on white.
const pptxgen = require("pptxgenjs");
// Optional: a helper that writes THEME's colors into the .pptx theme (pptxgenjs cannot).
const { applyTheme } = process.env.PPTX_SKILL ? require(process.env.PPTX_SKILL + "/scripts/apply_theme.js") : {};

// ---- Measured numbers (Colab L4, vLLM greedy, GSM8K test n = 1,319; summary.csv 2026-12-05) ----
const MODELS = ["Process only", "Mix 90/10", "Mix 50/50", "Mix 10/90", "Outcome only"]; // process/outcome share
const LAMBDA = [1.0, 0.9, 0.5, 0.1, 0.0];
const PAPER = [63.73, 61.10, 57.40, 49.30, 53.75];
const ACC = [48.29, 47.76, 50.72, 51.93, 53.4496]; // outcome = 705/1,319
const REWARD = [61.54, 59.86, 57.20, 52.82, 53.4496];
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
const WITH_TR = process.env.INCLUDE_TR === "1"; // Turkish section is opt-in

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

// ---------------- Slide 1: what we did ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Our question: does GRPO help a 0.5B model, and which reward?",
    "Topic F5: Does GRPO improve math accuracy in a 0.5B model? Outcome reward or step reward? The paper reports a roughly 10-point lead for step (process) reward. We tested public checkpoints.");
  const steps = [
    ["Took 5 trained models published online*", "Named for the paper's 5 reward settings (link to the paper's runs unverified); the same small model, Qwen2.5-0.5B"],
    ["Gave them the paper's 1,319 test questions", "GSM8K grade-school math word problems, same instruction, one answer per question"],
    ["Scored every answer two ways", "and compared our numbers with the numbers reported in the paper"],
  ];
  steps.forEach(([h, b], i) => {
    const y = 1.7 + i * 1.3;
    s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y, w: 6.0, h: 1.12, fill: { color: HEX.panel }, line: { color: HEX.panel },
      objectName: "step " + (i + 1) });
    s.addShape(pres.shapes.OVAL, { x: 0.78, y: y + 0.29, w: 0.54, h: 0.54, fill: { color: HEX.teal }, line: { color: HEX.teal } });
    s.addText(String(i + 1), { x: 0.78, y: y + 0.29, w: 0.54, h: 0.54, align: "center", valign: "middle", bold: true,
      fontSize: 16, color: HEX.white, margin: 0, isTextBox: true });
    s.addText([{ text: h, options: { bold: true, fontSize: 15, color: HEX.text, breakLine: true } },
               { text: b, options: { fontSize: 12, color: HEX.gray } }],
      { x: 1.52, y: y + 0.08, w: 4.9, h: 0.96, valign: "middle", margin: 0, isTextBox: true, paraSpaceAfter: 2 });
  });
  // Right: the two scores and the five models
  const X = 6.9, W = 5.85;
  s.addText("Two ways to score one answer (also the two rewards)", { x: X, y: 1.7, w: W, h: 0.4, fontSize: 15, bold: true, color: HEX.text,
    margin: 0, isTextBox: true });
  const kinds = [
    [HEX.teal, "Outcome reward (its mean = final-answer accuracy)", "Each answer gets 1 if its final number is right, otherwise 0. Accuracy = % of answers that get 1."],
    [HEX.orange, "Step reward (our rebuild of the paper's process reward)", "Share of the reference solution's calculation results that the answer also reaches (we read the number after the last \"=\" on each line), 0 to 1; ×0.95 if it has far more results than the reference. The paper trains with its own version."],
  ];
  kinds.forEach(([col, h, b], i) => {
    const y = 2.2 + i * 1.15;
    s.addShape(pres.shapes.RECTANGLE, { x: X, y, w: 0.12, h: 0.98, fill: { color: col }, line: { color: col } });
    s.addText([{ text: h, options: { bold: true, fontSize: 13, color: HEX.text, breakLine: true } },
               { text: b, options: { fontSize: 12, color: HEX.text } }],
      { x: X + 0.25, y, w: W - 0.25, h: 0.98, valign: "middle", margin: 0, isTextBox: true, paraSpaceAfter: 2 });
  });
  s.addShape(pres.shapes.RECTANGLE, { x: X, y: 4.6, w: W, h: 1.72, fill: { color: HEX.panel }, line: { color: HEX.panel },
    objectName: "five models" });
  s.addText([
    { text: "The 5 models are named for the paper's reward settings", options: { bold: true, fontSize: 13, color: HEX.text, breakLine: true } },
    { text: MODELS.join("  ·  "), options: { fontSize: 13, color: HEX.teal, bold: true, breakLine: true } },
    { text: "Mix 90/10 = the paper's 0.9 process / 0.1 outcome reward weighting, and so on.", options: { fontSize: 12, color: HEX.text } },
  ], { x: X + 0.2, y: 4.68, w: W - 0.4, h: 1.56, valign: "middle", margin: 0, isTextBox: true, paraSpaceAfter: 6 });
  note(s, "* Published by Hugging Face user palandyeanagha; link to the paper's runs unverified. Setup details: backup slide.");
  s.addNotes("Our course question has two parts: does GRPO improve math accuracy in a 0.5B model, and is outcome reward or step reward better? The paper claims that giving a small model credit for matching the reference calculation results, the process or step reward, works better than rewarding only the final answer. We did not retrain anything. We took five trained models published on Hugging Face and named for the paper's reward settings; their link to the paper's runs is unverified. We gave them the same 1,319 test questions, and scored every answer two ways: is the final answer right, and how much partial credit the process reward gives it. Then we compared with the paper's numbers.");
}

// ---------------- Slide 2: does GRPO help? ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, 1, "Does GRPO help? All 5 checkpoints beat the base model",
    "Final-answer accuracy on the 1,319 test questions: the Qwen2.5-0.5B base model vs the 5 public GRPO checkpoints, same step-by-step instruction");
  s.addChart(pres.charts.BAR, [
    { name: "Base model (no GRPO)", labels: MODELS, values: MODELS.map(() => BASE_ACC) },
    { name: "Public GRPO checkpoint", labels: MODELS, values: ACC },
  ], { x: 0.4, y: 1.55, w: 7.9, h: 4.6, barDir: "col", ...chartBase(), chartColors: [HEX.gray, HEX.green],
       valAxisMaxVal: 60, valAxisMajorUnit: 10, valAxisTitle: "final-answer accuracy (%)", showValAxisTitle: true,
       valAxisTitleColor: HEX.gray, valAxisTitleFontSize: 10, dataLabelFormatCode: "0.0", objectName: "grpo chart" });
  callout(s, 8.6, 1.65, 4.2, 1.38, HEX.green, "All 5 above the base overall",
    "+5.2 to +10.9 points over the base model (42.5%, 561 of 1,319 right); on hard questions Process only is below it (backup)");
  callout(s, 8.6, 3.18, 4.2, 1.38, HEX.teal, "Outcome only scores highest",
    "+10.9 for Outcome only vs +5.8 for Process only (step reward): a 5.2-point gap (same unadjusted z-test, p = 0.008)");
  callout(s, 8.6, 4.71, 4.2, 1.38, HEX.panel, "Unpaired test results",
    "Every gain over the base: p < 0.01. Unadjusted two-proportion z-test; it treats the scores as independent although the questions are shared.", false);
  note(s, "One public checkpoint per reward setting: this compares these checkpoints and cannot separate the reward from run-to-run variation. The paper's own base (33.1%) answered without written steps, so its gains are not comparable to these.", 6.3);
  s.addNotes("This is part one of the course question. Gray is the base Qwen2.5-0.5B model, green the five public checkpoints trained with GRPO, all with the same instruction and the same 1,319 questions. Every checkpoint scores 5 to 11 points above the base overall; on the hardest questions Process only falls below it, see the backup. The p-values come from a simple two-proportion test that treats the scores as independent, so read them as a rough guide. Part two: Outcome only, the plain right-or-wrong reward, scores highest, about 11 points above the base; Process only, the step reward, about 6. The caveat: one checkpoint per setting, not trained by us, so this compares these checkpoints and cannot separate the reward from run-to-run variation.");
}

// ---------------- Slide 3: outcome or step reward vs the paper ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, 2, "Outcome or step? Outcome only leads here, unlike the paper",
    "Gray: scores reported in the paper's Table 2 · teal: our final-answer accuracy on the same 1,319 questions (is the final answer right?)");
  s.addChart(pres.charts.BAR, [
    { name: "Paper's Table 2", labels: MODELS, values: PAPER },
    { name: "We measured (final answer right?)", labels: MODELS, values: ACC },
  ], { x: 0.4, y: 1.55, w: 7.9, h: 4.6, barDir: "col", ...chartBase(), chartColors: [HEX.gray, HEX.teal],
       valAxisMaxVal: 70, valAxisMajorUnit: 10, valAxisTitle: "score (%)", showValAxisTitle: true,
       valAxisTitleColor: HEX.gray, valAxisTitleFontSize: 10, dataLabelFormatCode: "0.0", objectName: "accuracy chart" });
  callout(s, 8.6, 1.65, 4.2, 1.38, HEX.red, "Process only: 63.7 reported, 48.3 measured",
    "15 points apart: the paper's number vs our final-answer accuracy");
  callout(s, 8.6, 3.18, 4.2, 1.38, HEX.teal, "Outcome only is highest in our check",
    "53.4% here, fourth of five in the paper; all five models land within 47.8–53.4%");
  callout(s, 8.6, 4.71, 4.2, 1.38, HEX.panel, "Outcome only is closest to the paper",
    "53.4 vs 53.75. On our answers, its reward score equals its accuracy (right = 1, wrong = 0)", false);
  s.addText([
    { text: "Right = the final number (in \\boxed{}, after ####, or else the last number) matches the reference answer (differs by less than 0.00001) · ±2.7 points = approximate 95% interval per teal bar.", options: { breakLine: true } },
    { text: "Is our setup the cause? None of our checks closes the Process-only gap: ", options: { bold: true } },
    { text: "counting an answer right if the reference number appears anywhere in it (58.7); a second computer and software (Mac vs Colab, 4 models, within 1.5 points); answers cut off by the length limit (13 Process-only answers, at most +1 point); prompt format (Process only, Mac pilot, first 64 questions: plain prompt 32 right vs chat format 29). We cannot check whether these are the authors' exact models, or the paper's evaluation prompt and decoding." },
  ], { x: 0.55, y: 6.22, w: 12.2, h: 0.7, fontSize: 9, color: C.accent5, margin: 0, valign: "top", isTextBox: true,
       objectName: "footnote" });
  s.addNotes("Gray is what the paper reports, teal is what we measured. Outcome only is the closest. The three models with the most process reward score 6.7 to 15.4 points below the paper's numbers in our run; Mix 10/90 we even measure higher, and the ranking changes: outcome is first here, fourth in the paper. The obvious question is whether our setup is the problem. The footnote lists what we tested: a more lenient scorer, a second machine and library, truncation and the prompt format. None of them closes the gap. We cannot check everything: the paper does not state its evaluation prompt or decoding, and we cannot prove the checkpoints are the authors'.");
}

// ---------------- Slide 3: the paper's numbers vs training reward ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, 3, "Rescoring brings 3 checkpoints closer to Table 2",
    "We scored the same answers again with our version of the paper's training reward (partial credit for matching calculation results): for 3 of the 4 process-trained models we land within 2.2 points");
  const H = (t) => ({ text: t, options: { bold: true, color: HEX.white, fill: { color: HEX.navy }, align: "center" } });
  const c = (t, o = {}) => ({ text: t, options: { align: "center", ...o } });
  const rows = [[H("Model"), H("Paper reports"), H("Our reward score*"), H("Our accuracy")]];
  MODELS.forEach((m, i) => {
    const gap = Math.abs(REWARD[i] - PAPER[i]);
    rows.push([{ text: m, options: { bold: true } }, c(PAPER[i].toFixed(2)),
      c(REWARD[i].toFixed(1), { bold: true, color: gap <= 2.2 ? HEX.green : HEX.orange }), c(ACC[i].toFixed(1))]);
  });
  s.addTable(rows, { x: 0.55, y: 1.65, w: 7.7, colW: [1.85, 1.75, 2.35, 1.75], fontSize: 14, color: HEX.text,
    valign: "middle", rowH: 0.52, border: { type: "solid", color: HEX.white, pt: 1 }, fill: { color: HEX.panel },
    objectName: "reward table" });
  // One real answer, two scores: why partial credit lifts the process-weighted numbers.
  s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 4.95, w: 7.7, h: 1.4, fill: { color: HEX.panel },
    line: { color: HEX.panel }, objectName: "example 1128" });
  const ok = { color: HEX.green, bold: true }, bad = { color: HEX.red, bold: true };
  s.addText([
    { text: "Why the two scores differ: one real answer (Process only, test question #1128)", options: { bold: true, color: HEX.text, breakLine: true } },
    { text: "Liam is 16 now. Two years ago he was twice Vince's age. How old is Vince now?", options: { color: HEX.gray, breakLine: true } },
    { text: "16 − 2 = 14 ✓   14 / 2 = 7 ✓   7 + 2 = 9 missing ✗  → answers 7", options: { fontFace: "Courier New", fontSize: 11, color: HEX.text, breakLine: true } },
    { text: "Accuracy 0", options: bad }, { text: " (correct answer: 9)  ·  ", options: { color: HEX.text } },
    { text: "partial credit 0.67", options: ok }, { text: " (2 of 3 steps found)", options: { color: HEX.text } },
  ], { x: 0.7, y: 5.0, w: 7.4, h: 1.3, fontSize: 12, valign: "middle", margin: 0, isTextBox: true, paraSpaceAfter: 3 });
  callout(s, 8.6, 1.65, 4.2, 1.45, HEX.green, "Close for 3 of 4 models",
    "Of the 4 trained with some process reward, Process only, Mix 90/10 and Mix 50/50 are within 2.2 points");
  callout(s, 8.6, 3.25, 4.2, 1.45, HEX.orange, "Mix 10/90 does not fit",
    "52.8 vs 49.3; but as in the paper, it stays below Outcome only");
  callout(s, 8.6, 4.85, 4.2, 1.45, HEX.panel, "The paper's own clues",
    "§5.1 calls them final-answer accuracy; §4.2 names a logged reward field. With one right/wrong per question, no count out of 1,319 gives 63.73%. Which scorer made the table?", false);
  note(s, "* Our rebuild of the paper's reward (its Eq. 1) (the paper gives no code link): share of the reference solution's calculation results found in the answer, ×0.95 (our choice) if the answer has > 1.5× as many parsed calculation results as the reference; mixes add accuracy, e.g. 0.9·partial credit + 0.1·accuracy. Green = within 2.2 points.");
  s.addNotes("The box at the bottom shows why the two scores differ. The model did the first two steps and stopped at Vince's age two years ago: accuracy gives zero, the process reward gives 0.67. If we score all answers with our reconstruction of the training reward, our scores land within 2.2 points of the paper's numbers for three of the four process-trained models; for Outcome only, reward and accuracy are the same thing on our answers. The paper gives two clues: section 5.1 calls these numbers final-answer accuracy, while section 4.2 names a logged reward field, val-core/math/reward/mean@1. And with one right or wrong per question, 63.73% of 1,319 would be 840.6 right answers, which is not a whole number. Our reward scores land within 2.2 points of the paper for three of the four process-trained models; Mix 10/90 does not fit, and our reward code is a reconstruction. So we leave it as a question: which scorer produced the paper's table?");
}

// ---------------- Slide 4: English examples ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, 4, "What the model gets right and wrong",
    "Real answers of the Process-only model to test questions (selected) · top: right · bottom: wrong, with the failing line in red");
  const W = 6.0, H = 2.45, X2 = 6.78, Y1 = 1.55, Y2 = 4.12;
  exampleCard(s, 0.55, Y1, W, H, { tag: "✓ Clean multi-step solution · #36", color: HEX.green,
    q: "Terry eats 2 yogurts a day. They are currently on sale at 4 yogurts for $5.00. How much does he spend on yogurt over 30 days?",
    lines: [{ t: "2 × 30 = 60 yogurts" }, { t: "60 / 4 = 15 packs" }, { t: "15 × 5 = 75   → \\boxed{75}" }],
    head: "All 3 reference steps found:", body: "accuracy 1, partial credit 1.0." });
  exampleCard(s, X2, Y1, W, H, { tag: "✓ Right, by its own route · #66", color: HEX.green,
    q: "Four schools each send a girls' and a boys' basketball team of 5 players, and a coach for each team. In total, how many people have all of the schools sent?",
    lines: [{ t: "players: 4 × (5 + 5) = 40" }, { t: "coaches: 4 × 2 = 8" }, { t: "40 + 8 = 48   → \\boxed{48}" }],
    head: "Correct (48), but partial credit only 0.2:", body: "our scorer finds 1 of 5 reference results; a valid different route gets little credit." });
  exampleCard(s, 0.55, Y2, W, H, { tag: "✗ Misreads the question · #436", color: HEX.red,
    q: "Rory makes a cake that weighs 20 ounces. She cuts into 8 pieces. Rory and her mom each have a piece. How much does the remaining cake weigh?",
    lines: [{ t: "total number of pieces is 8 + 8 = 16", bad: true }, { t: "20 − (8 × 8) = 20 − 64 = −44 ounces", bad: true }],
    head: "Pieces and ounces mixed up;", body: "it returns an impossible −44 oz. Correct: 15." });
  exampleCard(s, X2, Y2, W, H, { tag: "✗ Mixes up time and people · #1188", color: HEX.red,
    q: "Digimon had its 20th anniversary. When it came out John was twice as old as Jim. If John is 28 now how old is Jim?",
    lines: [{ t: "John is twice as old as Jim, so" }, { t: "Jim is 2 × 28 = 56 years old", bad: true }],
    head: "Uses John's age now and doubles instead of halving:", body: "it calls 56 Jim's age at release. Correct: 24." });
  note(s, "Greedy decoding, up to 1,024 tokens; questions shortened and answer lines condensed, not verbatim (#66 question paraphrased). Labels are ours, from reading the answers.");
  s.addNotes("Strengths first: the model writes clear multi-step solutions, and sometimes finds its own valid route. But look at #66: the answer is right, yet the partial credit is only 0.2, because our scorer finds only 1 of the 5 calculation results of the reference solution. Then two failures we saw: fluent steps that misread the question, or mix up time and people. Another one we saw: #679 computes 36/36 where its own stated ratio needs 6/36.");
}

// ---------------- Turkish section (only with INCLUDE_TR=1) ----------------
const TR_LABELS = ["Base (no RL)", ...MODELS];
const EN_ALL = [BASE_ACC, ...ACC.slice(0, 4), ACC[4]];
const TR_ALL = [2.58, 3.94, 4.62, 4.78, 4.32, 4.78];
// Our own Turkish run, filled after training: { acc_tr, acc_en, steps, curve: [[step, reward, acc], ...] }
const TR_TRAIN = process.env.TR_TRAIN ? JSON.parse(require("fs").readFileSync(process.env.TR_TRAIN, "utf8")) : null;
if (WITH_TR) {
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, 4, "Turkish: the same models collapse",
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
  header(e, 5, "Turkish: two right, two wrong",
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
    header(t, 6, "Our Turkish GRPO run",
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

// ---------------- Slide 8: takeaways ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Our answer", "Does GRPO improve math accuracy in a 0.5B model? Outcome reward or step reward?");
  const rows = [
    ["Does GRPO help?", "in our check, yes: all five public checkpoints score 5.2–10.9 points above the base model overall (42.5% → 47.8–53.4%, same instruction)."],
    ["Outcome or step reward?", "Outcome only scores highest: 53.4% vs 48.3% for step reward only (unpaired z-test, p = 0.008). The paper's 10-point win for step reward does not appear in our checkpoint evaluation."],
    ["What did Table 2 measure?", "rescoring with our rebuilt reward brings 3 of the 4 process-trained models within 2.2 points of it, and 63.73% is not a possible right/wrong share of 1,319. §5.1 calls it accuracy; §4.2 names a reward field."],
    ["Partial credit is not accuracy:", "a wrong final answer can get 0.67 (#1128) and a right one only 0.2 (#66)."],
    ...(!WITH_TR ? [] : [["Turkish:", "the same models fall to 3–5% on the same questions in Turkish (base 2.6%): loops and switches to English." +
      (TR_TRAIN ? ` Our 1-epoch Turkish GRPO run: ${TR_ALL[0].toFixed(1)}% → ${TR_TRAIN.acc_tr.toFixed(1)}%.` : "")]]),
    ["Limits:", "one public checkpoint per setting (run-to-run variation unmeasured; GRPO's effect not isolated); reward code rebuilt; link to the paper's runs unverified; the paper's evaluation prompt and decoding not stated."],
  ];
  rows.forEach(([h, b], i) => {
    const y = 1.55 + i * 0.98;
    s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y, w: 12.2, h: 0.86, fill: { color: HEX.panel }, line: { color: HEX.panel } });
    s.addShape(pres.shapes.OVAL, { x: 0.78, y: y + 0.18, w: 0.5, h: 0.5, fill: { color: HEX.slate }, line: { color: HEX.slate } });
    s.addText(String(i + 1), { x: 0.78, y: y + 0.18, w: 0.5, h: 0.5, align: "center", valign: "middle", bold: true,
      fontSize: 14, color: HEX.white, margin: 0, isTextBox: true });
    s.addText([{ text: h + " ", options: { bold: true, color: i === rows.length - 1 ? HEX.gray : HEX.red } },
               { text: b, options: { color: HEX.text } }],
      { x: 1.5, y: y + 0.06, w: 11.1, h: 0.74, fontSize: 14, valign: "middle", margin: 0, isTextBox: true });
  });
  note(s, "Numbers: Google Colab L4, vLLM 0.34, greedy decoding, GSM8K test (n = 1,319), 5 December 2026.");
  s.addNotes("Summary: GRPO-trained checkpoints beat the base model in our check, and Outcome only scores highest. On the measure most readers assume, final-answer accuracy, process reward does not beat outcome reward for these five models in our run. For three of the four process-trained models, our rebuilt reward scores land close to the paper's numbers, so what the paper's table measures needs clarification." + (WITH_TR ? " In Turkish, the same small models barely work at all." : "") + " We do not claim more: our reward code is rebuilt, one model does not fit, and the paper calls its metric accuracy in §5.1 but names a logged reward field in §4.2.");
}

// ---------------- Backup 2: by difficulty ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Backup: by difficulty",
    "Accuracy by the number of solution steps (our approximation of the paper's difficulty tiers) · all 1,319 test questions");
  const series = [
    { name: "Process only", labels: TIERS, values: TIER_ACC.Process },
    { name: "Outcome only", labels: TIERS, values: TIER_ACC.Outcome },
  ];
  const colors = [HEX.teal, HEX.orange];
  if (TIER_ACC.Base[0] !== null) { series.unshift({ name: "Base (no RL)", labels: TIERS, values: TIER_ACC.Base }); colors.unshift(HEX.gray); }
  s.addChart(pres.charts.BAR, series, { x: 0.4, y: 1.55, w: 7.9, h: 4.95, barDir: "col", ...chartBase(),
    chartColors: colors, valAxisMaxVal: 80, valAxisMajorUnit: 10, dataLabelFormatCode: "0.0",
    valAxisTitle: "test accuracy (%)", showValAxisTitle: true, valAxisTitleColor: HEX.gray, valAxisTitleFontSize: 10,
    objectName: "difficulty chart" });
  callout(s, 8.6, 1.65, 4.2, 1.45, HEX.orange, "Outcome only scores higher in all three groups",
    "+4.4 easy, +5.5 medium, +7.3 hard");
  callout(s, 8.6, 3.25, 4.2, 1.45, HEX.red, "Hard: process below the base",
    "35 vs 41 of 150 right (23.3% vs 27.3%); outcome 46 of 150 (+3.3 over the base)");
  callout(s, 8.6, 4.85, 4.2, 1.45, HEX.panel, "Small hard group",
    "Only 150 hard questions: about ±7 points 95% CI per bar", false);
  note(s, "Difficulty estimated by counting lines in the reference solution (non-empty lines before \"####\"); our split gives 697 / 472 / 150 (paper: 696 / 472 / 151).");
  s.addNotes("The paper does not report accuracy by difficulty for the full test set; this is our own addition. Using our approximation of its tiers, outcome-only scores higher than process-only at every level in our run, by the most on hard questions, though that group is small.");
}

// ---------------- Backup 3: setup details ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Backup: setup details",
    "We re-measured five public checkpoints named for the paper's reward settings, on the same test set · the paper gives no code link");
  const H = (t) => ({ text: t, options: { bold: true, color: HEX.white, fill: { color: HEX.navy }, align: "center" } });
  const L = (t) => ({ text: t, options: { bold: true } });
  const rows = [
    [H(""), H("Paper"), H("Our check")],
    [L("Models"), "Qwen2.5-0.5B + GRPO, 5 reward settings", "The 5 trained checkpoints published on Hugging Face*"],
    [L("Test data"), "GSM8K test, 1,319 questions", "Same 1,319 questions"],
    [L("Prompt"), "not stated (VERL is used)", "VERL's stock GSM8K instruction, raw prompt (no chat template)"],
    [L("Evaluation decoding"), "not stated", "Greedy, up to 1,024 new tokens"],
    [L("Metrics"), "\"Final-answer accuracy\" (§5.1); §4.2 names the logged field val-core/math/reward/mean@1", "Final-answer accuracy and our reconstruction of the training reward"],
    [L("Hardware"), "Training: 1× A100 80 GB, VERL + vLLM", "Evaluation: Google Colab L4, vLLM (~2.5 min per English run)"],
  ];
  s.addTable(rows, { x: 0.55, y: 1.65, w: 12.2, colW: [2.0, 4.8, 5.4], fontSize: 12, color: HEX.text,
    fontFace: "Calibri", valign: "middle", rowH: 0.56, border: { type: "solid", color: HEX.white, pt: 1 },
    fill: { color: HEX.panel }, objectName: "setup table" });
  note(s, "* Published by Hugging Face user palandyeanagha; link to the paper's runs unverified. Mix 90/10 = 0.9·process + 0.1·outcome (the paper's λ = 0.9), and so on.");
  s.addNotes("We did not retrain. We took five public checkpoints named for the paper's reward settings (link to the paper's runs unverified), ran them on the same 1,319 GSM8K test questions with VERL's standard GSM8K instruction, and scored each answer two ways: final-answer accuracy, and our reconstruction of the paper's reward for each setting.");
}

(async () => {
  const out = process.argv[2] || "G08_demo_our_check.pptx";
  await pres.writeFile({ fileName: out });
  if (applyTheme) await applyTheme(out, THEME);
  else console.warn("PPTX_SKILL not set: theme colors not applied, the deck uses Office's default palette");
  console.log("wrote", out);
})();
