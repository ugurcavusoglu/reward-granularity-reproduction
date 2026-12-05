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
// o = { tag, color, q, lines: [{ t, bad }], head, body, qh, lh, qs, ls, vs (font sizes) }
function exampleCard(slide, x, y, w, h, o) {
  const qh = o.qh || 0.62, lh = o.lh || 0.72;
  slide.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: HEX.panel }, line: { color: HEX.panel },
    objectName: "example " + o.tag.slice(0, 24) });
  slide.addText(o.tag, { x: x + 0.15, y: y + 0.08, w: w - 0.3, h: 0.3, fontSize: 12, bold: true, color: o.color,
    margin: 0, valign: "middle", isTextBox: true });
  slide.addText([{ text: "Q  ", options: { bold: true } }, { text: o.q }], { x: x + 0.15, y: y + 0.42, w: w - 0.3,
    h: qh, fontSize: o.qs || 11, color: HEX.text, margin: 0, valign: "top", isTextBox: true });
  const ly = y + 0.42 + qh + 0.04;
  slide.addShape(pres.shapes.RECTANGLE, { x: x + 0.15, y: ly, w: w - 0.3, h: lh, fill: { color: HEX.white },
    line: { color: HEX.grid, width: 0.75 } });
  slide.addText(o.lines.map((l, i) => ({ text: l.t, options: { color: l.bad ? HEX.red : HEX.text, bold: !!l.bad,
    breakLine: i < o.lines.length - 1 } })), { x: x + 0.25, y: ly + 0.02, w: w - 0.5, h: lh - 0.04,
    fontFace: "Courier New", fontSize: o.ls || 10, valign: "middle", margin: 0, isTextBox: true });
  const vy = ly + lh + 0.06;
  slide.addText([{ text: o.head + "  ", options: { bold: true, color: o.color } }, { text: o.body }],
    { x: x + 0.15, y: vy, w: w - 0.3, h: y + h - vy - 0.06, fontSize: o.vs || 11, color: HEX.text, margin: 0,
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

// Big-number block: a large figure with a short label under it.
function stat(slide, x, y, w, h, fill, big, label, dark = true) {
  const fg = dark ? HEX.white : HEX.text;
  slide.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: fill }, line: { color: fill },
    objectName: "stat " + big.slice(0, 20) });
  slide.addText([
    { text: big, options: { bold: true, fontSize: 34, color: fg, breakLine: true } },
    { text: label, options: { fontSize: 14, color: fg } },
  ], { x: x + 0.2, y: y + 0.1, w: w - 0.4, h: h - 0.2, valign: "middle", margin: 0, isTextBox: true, paraSpaceAfter: 4 });
}

// ---------------- Slide 1: our question ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Our question", "Topic F5 · paper: Reward Granularity in RLVR (arXiv 2607.02869)");
  s.addText([
    { text: "Does GRPO improve math accuracy in a 0.5B model?", options: { color: C.text2, breakLine: true } },
    { text: "Outcome reward or step reward?", options: { color: HEX.teal } },
  ], { x: 0.55, y: 1.6, w: 12.2, h: 1.35, fontFace: "Cambria", fontSize: 30, bold: true, margin: 0, valign: "middle",
       isTextBox: true, objectName: "question" });
  const kinds = [
    [HEX.teal, "Outcome reward", "1 if the final answer is right, otherwise 0"],
    [HEX.orange, "Step reward", "partial credit (our rebuild): the share of the reference solution's calculation results the answer reaches"],
  ];
  kinds.forEach(([col, h, b], i) => {
    const x = 0.55 + i * 6.2;
    s.addShape(pres.shapes.RECTANGLE, { x, y: 3.25, w: 6.0, h: 1.45, fill: { color: HEX.panel }, line: { color: HEX.panel },
      objectName: "reward " + h });
    s.addShape(pres.shapes.RECTANGLE, { x, y: 3.25, w: 0.14, h: 1.45, fill: { color: col }, line: { color: col } });
    s.addText([{ text: h, options: { bold: true, fontSize: 18, color: col, breakLine: true } },
               { text: b, options: { fontSize: 15, color: HEX.text } }],
      { x: x + 0.35, y: 3.3, w: 5.5, h: 1.35, valign: "middle", margin: 0, isTextBox: true, paraSpaceAfter: 4 });
  });
  s.addText([
    { text: "The paper: ", options: { bold: true } }, { text: "Process only (step reward) scores about 10 points above Outcome only.", options: { breakLine: true } },
    { text: "We: ", options: { bold: true } }, { text: "ran 5 public checkpoints* and the base model on the 1,319 GSM8K test questions." },
  ], { x: 0.55, y: 5.0, w: 12.2, h: 1.0, fontSize: 17, color: HEX.text, margin: 0, valign: "middle", isTextBox: true,
       paraSpaceAfter: 6, objectName: "paper vs us" });
  note(s, "* Qwen2.5-0.5B checkpoints named for the paper's 5 reward settings (Hugging Face user palandyeanagha); their link to the paper's runs is unverified.");
  s.addNotes("Thanks. You've just seen the paper's result: it reports that Process only scores about ten points above Outcome only.\n\nWe wanted to see what we get if we measure how often the final answer is right. Our topic asks two things: does GRPO improve math accuracy in a 0.5B model, and which reward is better, outcome or step?\n\n(Point at the two boxes.) Outcome reward gives one point for a correct final answer and zero otherwise. Step reward gives partial credit when the model reaches calculation results from the reference solution.\n\nFirst, here is what we ran.");
}

// ---------------- Slide 2: how we evaluated ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "How we evaluated the checkpoints",
    "We re-measured five public checkpoints named for the paper's reward settings, on the same test set · the paper gives no code link");
  const H = (t) => ({ text: t, options: { bold: true, color: HEX.white, fill: { color: HEX.navy }, align: "center" } });
  const L = (t) => ({ text: t, options: { bold: true } });
  const rows = [
    [H(""), H("Paper"), H("Our check")],
    [L("Models"), "Qwen2.5-0.5B + GRPO, 5 reward settings", "The base model + 5 public checkpoints named for the paper's settings*"],
    [L("Test data"), "GSM8K test, 1,319 questions", "Same 1,319 questions"],
    [L("Prompt"), "Base model: direct answer, no written steps (§4.1); trained models: not stated", "All six models: VERL's stock GSM8K step-by-step instruction, raw prompt"],
    [L("Evaluation decoding"), "not stated for the trained models", "Greedy, up to 1,024 new tokens"],
    [L("Metrics"), "\"Final-answer accuracy\" (§5.1); §4.2 names the logged field val-core/math/reward/mean@1", "Final-answer accuracy and our reconstruction of the training reward"],
    [L("Hardware"), "Training: 1× A100 80 GB, VERL + vLLM", "Evaluation: Google Colab L4, vLLM (~2.5 min per English run)"],
  ];
  s.addTable(rows, { x: 0.55, y: 1.65, w: 12.2, colW: [2.0, 4.8, 5.4], fontSize: 12, color: HEX.text,
    fontFace: "Calibri", valign: "middle", rowH: 0.56, border: { type: "solid", color: HEX.white, pt: 1 },
    fill: { color: HEX.panel }, objectName: "setup table" });
  note(s, "* Published by Hugging Face user palandyeanagha; link to the paper's runs unverified. Mix 90/10 = 0.9·process + 0.1·outcome (the paper's λ = 0.9), and so on.");
  s.addNotes("We used the small Qwen base model and five public checkpoints. A checkpoint is a saved version of a model. The public checkpoints are named for the paper's five reward settings. We did no training for this check, and we could not verify that these files came from the paper's runs.\n\nAll six models got the same 1,319 English math questions and the same step-by-step instruction, one answer per question. We used greedy decoding: the model always picks its most likely next token.\n\nIn the mix labels, the first number is the weight on step reward: Mix 90/10 means 90 percent step reward and 10 percent outcome reward.\n\nNow let's see how the two scores can differ on a single answer.");
}

// ---------------- Slide 3: the two rewards can disagree ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "The two rewards can disagree", "Two real answers of the Process-only model, each scored both ways");
  const W = 6.0, H = 3.95, Y = 1.75;
  exampleCard(s, 0.55, Y, W, H, { tag: "✓ Right answer, low step reward · #66", color: HEX.green, qh: 1.0, lh: 1.35,
    qs: 14, ls: 13, vs: 15,
    q: "Four schools each send a girls' and a boys' basketball team of 5 players, and a coach for each team. How many people in total?",
    lines: [{ t: "players: 4 × (5 + 5) = 40" }, { t: "coaches: 4 × 2 = 8" }, { t: "40 + 8 = 48   → 48 ✓" }],
    head: "Outcome 1 · step reward 0.2", body: "A valid route of its own; only 1 of the 5 reference results matches under our scorer." });
  exampleCard(s, 6.78, Y, W, H, { tag: "✗ Wrong answer, high step reward · #1128", color: HEX.red, qh: 1.0, lh: 1.35,
    qs: 14, ls: 13, vs: 15,
    q: "Liam is 16 now. Two years ago he was twice Vince's age. How old is Vince now?",
    lines: [{ t: "16 − 2 = 14   ✓" }, { t: "14 / 2 = 7    ✓" }, { t: "→ answers 7 (omits + 2)", bad: true }],
    head: "Outcome 0 · step reward 0.67", body: "2 of the 3 reference steps appear; the right answer is 9." });
  note(s, "Greedy decoding; questions paraphrased, answer lines condensed. Step reward = our rebuild of the paper's process reward.");
  s.addNotes("These are two answers from the Process-only checkpoint.\n\n(Left.) The model counts 40 players and 8 coaches and gets 48, which is correct. So its outcome score is one. It takes a valid route of its own, and only one of the five reference results matches under our scorer, so its step score is 0.2.\n\n(Right.) The model works out that Vince was 7 two years ago and stops there. Vince is 9 now, so the outcome score is zero. But it reached two of the three reference results, so its step score is 0.67.\n\nSo the score depends on what we count. Let's start with final-answer accuracy and compare the checkpoints with the base model.");
}

// ---------------- Slide 4: does GRPO help? ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Does GRPO help? All 5 checkpoints beat the base overall",
    "Final-answer accuracy on the 1,319 test questions, same step-by-step instruction");
  s.addChart(pres.charts.BAR, [
    { name: "Base model (no GRPO)", labels: MODELS, values: MODELS.map(() => BASE_ACC) },
    { name: "Public checkpoint", labels: MODELS, values: ACC },
  ], { x: 0.4, y: 1.55, w: 8.3, h: 4.8, barDir: "col", ...chartBase(), chartColors: [HEX.gray, HEX.green],
       valAxisMaxVal: 60, valAxisMajorUnit: 10, valAxisTitle: "final-answer accuracy (%)", showValAxisTitle: true,
       valAxisTitleColor: HEX.gray, valAxisTitleFontSize: 10, dataLabelFormatCode: "0.0", objectName: "grpo chart" });
  stat(s, 9.0, 1.75, 3.8, 2.1, HEX.green, "+5 to +11", "points over the base model (42.5%)");
  stat(s, 9.0, 4.05, 3.8, 2.1, HEX.panel, "p < 0.01", "for every gain*", false);
  note(s, "* Unadjusted two-proportion z-test (treats scores as independent although the questions are shared). One checkpoint per setting: run-to-run variation unmeasured.", 6.5);
  s.addNotes("The gray bars show the same base model each time: it gets 42.5 percent right. Each green bar is one public checkpoint. All five score higher overall, by about 5 to 11 points.\n\nThe p-values are below 0.01 for all five. These are simple tests: not adjusted for several comparisons, and they treat the scores as independent although the models answered the same questions. So take them as a rough guide.\n\nWe also have just one checkpoint per setting, so this tells us how these particular checkpoints scored.\n\nNow, which of the five comes out on top?");
}

// ---------------- Slide 5: outcome or step vs the paper ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Outcome or step? Outcome only leads here, unlike the paper",
    "Gray: the paper's Table 2 · teal: our final-answer accuracy on the same 1,319 questions");
  s.addChart(pres.charts.BAR, [
    { name: "Paper's Table 2", labels: MODELS, values: PAPER },
    { name: "Our final-answer accuracy", labels: MODELS, values: ACC },
  ], { x: 0.4, y: 1.55, w: 8.3, h: 4.8, barDir: "col", ...chartBase(), chartColors: [HEX.gray, HEX.teal],
       valAxisMaxVal: 70, valAxisMajorUnit: 10, valAxisTitle: "score (%)", showValAxisTitle: true,
       valAxisTitleColor: HEX.gray, valAxisTitleFontSize: 10, dataLabelFormatCode: "0.0", objectName: "accuracy chart" });
  stat(s, 9.0, 1.75, 3.8, 2.1, HEX.red, "63.7 vs 48.3", "Process only: the paper vs our accuracy");
  stat(s, 9.0, 4.05, 3.8, 2.1, HEX.teal, "53.4 vs 48.3", "Outcome only vs Process only in our check (p = 0.008*)");
  note(s, "* Unadjusted, unpaired two-proportion z-test. ±2.7 points ≈ 95% interval per teal bar.", 6.5);
  s.addNotes("The gray bars are the scores in the paper's Table 2. The teal bars are our final-answer accuracy.\n\n(Point at both ends.) In the paper, Process only leads Outcome only by about ten points. In our check it is the other way round: Outcome only gets 53.4 percent, Process only 48.3. That is about five points, with the same kind of simple test.\n\nOutcome only is close to the paper. For Process only, the paper reports 63.7 and we measured 48.3: 15 points lower.\n\nBefore we look at that gap, let's see our results on easier and harder questions.");
}

// ---------------- Slide 6: accuracy by difficulty ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Accuracy by difficulty",
    "Accuracy by the number of solution steps (our approximation of the paper's difficulty tiers) · all 1,319 test questions");
  const series = [
    { name: "Process only", labels: TIERS, values: TIER_ACC.Process },
    { name: "Outcome only", labels: TIERS, values: TIER_ACC.Outcome },
  ];
  const colors = [HEX.teal, HEX.orange];
  if (TIER_ACC.Base[0] !== null) { series.unshift({ name: "Base model", labels: TIERS, values: TIER_ACC.Base }); colors.unshift(HEX.gray); }
  s.addChart(pres.charts.BAR, series, { x: 0.4, y: 1.55, w: 7.9, h: 4.95, barDir: "col", ...chartBase(),
    chartColors: colors, valAxisMaxVal: 80, valAxisMajorUnit: 10, dataLabelFormatCode: "0.0",
    valAxisTitle: "final-answer accuracy (%)", showValAxisTitle: true, valAxisTitleColor: HEX.gray, valAxisTitleFontSize: 10,
    objectName: "difficulty chart" });
  callout(s, 8.6, 1.65, 4.2, 1.45, HEX.orange, "Outcome only scores higher in all three groups",
    "vs Process only: +4.4 easy, +5.5 medium, +7.3 hard");
  callout(s, 8.6, 3.25, 4.2, 1.45, HEX.red, "Hard: process below the base",
    "35 vs 41 of 150 right (23.3% vs 27.3%); outcome 46 of 150 (+3.3 over the base)");
  callout(s, 8.6, 4.85, 4.2, 1.45, HEX.panel, "Small hard group",
    "Only 150 hard questions: about ±7 points 95% CI per bar", false);
  note(s, "Difficulty estimated by counting lines in the reference solution (non-empty lines before \"####\"); our split gives 697 / 472 / 150 (paper: 696 / 472 / 151).");
  s.addNotes("We grouped the questions by how many lines the reference solution has: easy, medium and hard. This is our own addition: the paper reports how many questions fall in each tier, but not accuracy by tier on the full test set.\n\nOutcome only scores above Process only in all three groups. (Point at the hard group.) Process only gets 35 of 150 hard questions right, the base model 41, Outcome only 46.\n\nSo Process only is ahead of the base overall, but behind it in this group. There are only 150 hard questions, so these numbers are less certain.\n\nNow back to the gap between our Process-only score and the paper's. Could our setup explain it?");
}

// ---------------- Slide 7: could our setup explain the gap? ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Could our setup explain the gap?",
    "What we checked about the Process-only gap (paper 63.7, our accuracy 48.3)");
  const H = (t) => ({ text: t, options: { bold: true, color: HEX.white, fill: { color: HEX.navy }, align: "center" } });
  const L = (t) => ({ text: t, options: { bold: true } });
  const rows = [
    [H("Check"), H("Result")],
    [L("Lenient scoring: right if the reference number appears anywhere in the answer"), "Process only 58.7%: still below 63.7"],
    [L("Second machine and software: Mac (MLX) vs Colab (vLLM), 4 models"), "Largest gap about 1.5 points across the 4 models"],
    [L("Answers cut off by the 1,024-token limit"), "13 Process-only answers hit the cap; fixing all 13 adds at most 1 point"],
    [L("Prompt format: Process only, Mac pilot, first 64 questions"), "Plain prompt 32 right vs chat format 29"],
    [L("Not checkable"), "Whether these are the authors' exact models; the evaluation prompt and decoding for the paper's trained models"],
  ];
  s.addTable(rows, { x: 0.55, y: 1.65, w: 12.2, colW: [6.6, 5.6], fontSize: 13, color: HEX.text,
    valign: "middle", rowH: 0.62, border: { type: "solid", color: HEX.white, pt: 1 }, fill: { color: HEX.panel },
    objectName: "setup checks" });
  note(s, "Right = the final number (in \\boxed{}, after ####, or else the last number) differs from the reference answer by less than 0.00001.");
  s.addNotes("(First row.) We counted an answer right if the right number appears anywhere in it. Process only rises to 58.7 percent, still below the paper's 63.7.\n\n(Next rows.) On a second computer and library, the largest difference across four models was about 1.5 points. Thirteen Process-only answers hit the length limit; even if all of them became right, that adds at most one point. In a small prompt pilot, the plain prompt got 32 right and the chat format 29.\n\nNone of these checks closes the gap. What we cannot check is the last row: the authors' exact models, and the evaluation prompt and decoding for their trained models.\n\nThat brings us back to the two examples. What happens if we give the same answers partial credit?");
}

// ---------------- Slide 8: rescoring vs Table 2 ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Rescoring brings 3 checkpoints closer to Table 2",
    "The same answers scored with the paper's reward formula for each setting (our rebuild)*");
  const H = (t) => ({ text: t, options: { bold: true, color: HEX.white, fill: { color: HEX.navy }, align: "center" } });
  const c = (t, o = {}) => ({ text: t, options: { align: "center", ...o } });
  const rows = [[H("Model"), H("Paper reports"), H("Our reward by setting*"), H("Our accuracy")]];
  MODELS.forEach((m, i) => {
    const gap = Math.abs(REWARD[i] - PAPER[i]);
    rows.push([{ text: m, options: { bold: true } }, c(PAPER[i].toFixed(2)),
      c(REWARD[i].toFixed(1), i === 4 ? {} : { bold: true, color: gap <= 2.2 ? HEX.green : HEX.orange }), c(ACC[i].toFixed(1))]);
  });
  s.addTable(rows, { x: 0.55, y: 1.7, w: 8.1, colW: [2.1, 1.9, 2.2, 1.9], fontSize: 17, color: HEX.text,
    valign: "middle", rowH: 0.72, border: { type: "solid", color: HEX.white, pt: 1 }, fill: { color: HEX.panel },
    objectName: "reward table" });
  stat(s, 9.0, 1.75, 3.8, 2.1, HEX.navy, "840.6", "= 63.73% of 1,319, if each answer is right or wrong: not a whole number");
  s.addShape(pres.shapes.RECTANGLE, { x: 9.0, y: 4.05, w: 3.8, h: 2.1, fill: { color: HEX.panel }, line: { color: HEX.panel },
    objectName: "open question" });
  s.addText("Which scorer made the paper's table?", { x: 9.2, y: 4.15, w: 3.4, h: 1.9, fontFace: "Cambria", fontSize: 22,
    bold: true, color: C.text2, margin: 0, valign: "middle", isTextBox: true });
  note(s, "* Our rebuild of the paper's Eq. 1 (no code link): share of reference calculation results found, ×0.95 (our choice) if parsed results exceed 1.5× the reference count; mixes use their weights (e.g. 0.9·step + 0.1·outcome); Outcome only = accuracy. Green: within 2.2 points.", 6.5);
  s.addNotes("We kept the answers and changed only how we score them: with our rebuild of the paper's reward formula for each setting, each mix with its own weights.\n\n(Process only row.) On final answers we get 48.3. With the step reward we get 61.5. The paper reports 63.73.\n\nThe three green rows land within about 2.2 points of the paper once we rescore them. Mix 10/90 moves farther away, in orange. For Outcome only, both scores are the same by definition.\n\n(Point at 840.6.) One more clue: if 63.73 percent came from one right-or-wrong result per question, it would mean 840.6 right answers out of 1,319. A count has to be a whole number.\n\nThe paper calls the table final-answer accuracy, while its methods section names a logged reward field. So we leave it as a question: which scorer made the paper's table?\n\nHere is what we take away.");
}

// ---------------- Turkish section (only with INCLUDE_TR=1) ----------------
const TR_LABELS = ["Base (no RL)", ...MODELS];
const EN_ALL = [BASE_ACC, ...ACC.slice(0, 4), ACC[4]];
const TR_ALL = [2.58, 3.94, 4.62, 4.78, 4.32, 4.78];
// Our own Turkish run, filled after training: { acc_tr, acc_en, steps, curve: [[step, reward, acc], ...] }
const TR_TRAIN = process.env.TR_TRAIN ? JSON.parse(require("fs").readFileSync(process.env.TR_TRAIN, "utf8")) : null;
if (WITH_TR) {
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Turkish: the same models collapse",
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
  header(e, null, "Turkish: two right, two wrong",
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
    header(t, null, "Our Turkish GRPO run",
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

// ---------------- Slide 9: our answer ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Our answer", "Does GRPO improve math accuracy in a 0.5B model? Outcome reward or step reward?");
  const rows = [
    ["Does GRPO help?", "All 5 public checkpoints named for the paper's reward settings score 5 to 11 points above the base model."],
    ["Outcome or step?", "Outcome only scores highest here (53.4% vs 48.3%); the paper's step-reward win does not appear."],
    ["The paper's numbers?", "Partial-credit scores land near 3 of them: what its table measured needs clarification."],
    ...(!WITH_TR ? [] : [["Turkish:", "the same models fall to 3–5% on the same questions in Turkish (base 2.6%)." +
      (TR_TRAIN ? ` Our Turkish GRPO run: ${TR_ALL[0].toFixed(1)}% → ${TR_TRAIN.acc_tr.toFixed(1)}%.` : "")]]),
  ];
  const step = WITH_TR ? 1.05 : 1.35;
  rows.forEach(([h, b], i) => {
    const y = 1.65 + i * step;
    s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y, w: 12.2, h: step - 0.15, fill: { color: HEX.panel }, line: { color: HEX.panel } });
    s.addShape(pres.shapes.OVAL, { x: 0.8, y: y + (step - 0.15) / 2 - 0.28, w: 0.56, h: 0.56, fill: { color: HEX.teal }, line: { color: HEX.teal } });
    s.addText(String(i + 1), { x: 0.8, y: y + (step - 0.15) / 2 - 0.28, w: 0.56, h: 0.56, align: "center", valign: "middle",
      bold: true, fontSize: 16, color: HEX.white, margin: 0, isTextBox: true });
    s.addText([{ text: h, options: { bold: true, color: C.text2, breakLine: true } },
               { text: b, options: { color: HEX.text, fontSize: 17 } }],
      { x: 1.6, y: y + 0.08, w: 11.0, h: step - 0.31, fontSize: 19, valign: "middle", margin: 0, isTextBox: true, paraSpaceAfter: 3 });
  });
  note(s, "Limits: one public checkpoint per setting, not trained by us (run-to-run variation unmeasured); our step-reward code is rebuilt from the paper; the paper does not state the evaluation prompt and decoding for its trained models.", 6.3);
  s.addNotes("First: all five public checkpoints named for the paper's reward settings score above the base model overall, by about 5 to 11 points.\n\nSecond: Outcome only has the highest final-answer accuracy in our check, 53.4 against 48.3 percent for Process only. The paper's ten-point lead for Process only does not appear.\n\nThird: our partial-credit scores come close to the paper's numbers for three settings, so what its table measures needs clarification.\n\nOur limits are at the bottom: one checkpoint per setting, not trained by us, and the paper does not state the evaluation prompt and decoding for its trained models. Thank you, we are happy to take questions.");
}

(async () => {
  const out = process.argv[2] || "G08_demo_our_check.pptx";
  await pres.writeFile({ fileName: out });
  if (applyTheme) await applyTheme(out, THEME);
  else console.warn("PPTX_SKILL not set: theme colors not applied, the deck uses Office's default palette");
  console.log("wrote", out);
})();
