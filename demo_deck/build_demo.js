// Demo deck: our re-measurement of the paper's released checkpoints (English part).
// Style follows the group's existing demo slides: Cambria/Calibri, navy/teal/orange/red on white.
const pptxgen = require("pptxgenjs");
// Optional: a helper that writes THEME's colors into the .pptx theme (pptxgenjs cannot).
const { applyTheme } = process.env.PPTX_SKILL ? require(process.env.PPTX_SKILL + "/scripts/apply_theme.js") : {};

// ---- Measured numbers (Colab L4, vLLM greedy, GSM8K test n = 1,319; summary.csv 2026-12-05) ----
const MODELS = ["Process only", "Mix 90/10", "Mix 50/50", "Mix 10/90", "Outcome only"]; // process/outcome share
const LAMBDA = [1.0, 0.9, 0.5, 0.1, 0.0];
const PAPER = [63.73, 61.10, 57.40, 49.30, 53.75];
// Checkpoint -> setting, inferred from behaviour (slide 3; likely, not confirmed by the authors):
//   meta-rewards = Process only, combined_01_local_09_meta = Mix 90/10, combined_05_local_05_meta = Mix 50/50,
//   combined_09_local_01_meta = Mix 10/90, local-rewards = Outcome only.
// summary.csv rows still carry the old name-based labels (process = local-rewards, outcome = meta-rewards).
const ACC = [53.4496, 51.93, 50.72, 47.76, 48.29]; // Process only = 705/1,319
// Mean reward with each setting's formula: mixes recomputed from summary.csv (reward and accuracy at the old lambda);
// Process only from the Mac run (Colab answers not kept); Outcome only = accuracy.
const REWARD = [60.68, 59.94, 57.20, 49.10, 48.29];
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
  note(s, "* Qwen2.5-0.5B checkpoints by Hugging Face user palandyeanagha; their link to the paper's runs is unverified, and which name is which reward we infer on slide 3.");
  s.addNotes([
    "Thanks. You've just seen the paper's result: in its Table 2, Process only, the pure step reward, scores about ten points above Outcome only.",
    "Our topic asks two things: does GRPO improve math accuracy in a 0.5B model, and which reward is better, outcome or step?",
    "(Point at the two boxes.) Outcome reward gives one point for a correct final answer and zero otherwise. Step reward gives partial credit when the model reaches calculation results from the reference solution. We rebuilt it from the paper's description, because the paper gives no code.",
    "To check this, we ran five public checkpoints and the base model on the same 1,319 test questions. First, here is how.",
  ].join("\n\n"));
}

// ---------------- Slide 2: how we evaluated ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "How we evaluated the checkpoints",
    "We re-measured five public checkpoints on the paper's test set · the paper gives no code link");
  const H = (t) => ({ text: t, options: { bold: true, color: HEX.white, fill: { color: HEX.navy }, align: "center" } });
  const L = (t) => ({ text: t, options: { bold: true } });
  const rows = [
    [H(""), H("Paper"), H("Our check")],
    [L("Models"), "Qwen2.5-0.5B + GRPO, 5 reward settings", "The base model + 5 public checkpoints*: names say \"local\", \"meta\" and mixes"],
    [L("Test data"), "GSM8K test, 1,319 questions", "Same 1,319 questions"],
    [L("Prompt"), "Base model: direct answer, no written steps (§4.1); trained models: not stated", "All six models: VERL's stock GSM8K step-by-step instruction, raw prompt"],
    [L("Evaluation decoding"), "not stated for the trained models", "Greedy, up to 1,024 new tokens"],
    [L("Metrics"), "\"Final-answer accuracy\" (§5.1); §4.2 names the logged field val-core/math/reward/mean@1", "Final-answer accuracy and our rebuild of the paper's reward formula"],
    [L("Hardware"), "Training: 1× A100 80 GB, VERL + vLLM", "Evaluation: Google Colab L4, vLLM (~2.5 min per English run)"],
  ];
  s.addTable(rows, { x: 0.55, y: 1.65, w: 12.2, colW: [2.0, 4.8, 5.4], fontSize: 12, color: HEX.text,
    fontFace: "Calibri", valign: "middle", rowH: 0.56, border: { type: "solid", color: HEX.white, pt: 1 },
    fill: { color: HEX.panel }, objectName: "setup table" });
  note(s, "* By Hugging Face user palandyeanagha, no model cards; link to the paper's runs unverified. Mix 90/10 = 0.9·step + 0.1·outcome (the paper's λ = 0.9), and so on.");
  s.addNotes([
    "We used the small Qwen base model and five public checkpoints. A checkpoint is a saved version of a model. We did no training for this check, and we could not verify that these files came from the paper's runs.",
    "All six models got the same 1,319 English math questions and the same step-by-step instruction, one answer per question. We used greedy decoding: the model always picks its most likely next token.",
    "One problem: the checkpoint names do not say process or outcome. They say local and meta, and mixes like 09_local_01_meta. The paper never uses these words. So before comparing the reward settings, we had to work out which checkpoint is which.",
  ].join("\n\n"));
}

// ---------------- Slide 3: which checkpoint is which? ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Which checkpoint is which? The names do not say",
    "We compared the two pure checkpoints with how the paper describes Process only vs Outcome only (its Table 3)");
  const H = (t) => ({ text: t, options: { bold: true, color: HEX.white, fill: { color: HEX.navy }, align: "center" } });
  const L = (t) => ({ text: t, options: { bold: true } });
  const c = (t, o = {}) => ({ text: t, options: { align: "center", ...o } });
  const hi = { bold: true, color: HEX.orange };
  const rows = [
    [H("Signal"), H("Paper: Process only vs Outcome only"), H("\"local\""), H("\"meta\"")],
    [L("Answer length"), c("Process more verbose (§5–6 text)"), c("296 tokens"), c("378 tokens", hi)],
    [L("Written steps beyond the reference"), c("Process more (deviation 6.49 vs 3.64)"), c("+0.85"), c("+3.38", hi)],
    [L("Share of written steps matching the reference"), c("Process lower (step ratio 0.64 vs 0.77)"), c("49.9%"), c("32.8%", hi)],
  ];
  s.addTable(rows, { x: 0.55, y: 1.65, w: 12.2, colW: [3.3, 4.4, 2.25, 2.25], fontSize: 14, color: HEX.text,
    valign: "middle", rowH: 0.62, border: { type: "solid", color: HEX.white, pt: 1 }, fill: { color: HEX.panel },
    objectName: "mapping table" });
  stat(s, 0.55, 4.45, 6.0, 1.75, HEX.orange, "meta = Process only", "local = Outcome only; mixes follow the same naming (01_local_09_meta = Mix 90/10)");
  s.addShape(pres.shapes.RECTANGLE, { x: 6.75, y: 4.45, w: 6.0, h: 1.75, fill: { color: HEX.panel }, line: { color: HEX.panel },
    objectName: "confidence" });
  s.addText([
    { text: "Likely, not confirmed", options: { bold: true, fontSize: 18, color: C.text2, breakLine: true } },
    { text: "The name \"local\" sounds step-level, which suggests the opposite. Only the authors or their logs can settle it.", options: { fontSize: 14, color: HEX.text } },
  ], { x: 6.95, y: 4.5, w: 5.6, h: 1.65, valign: "middle", margin: 0, isTextBox: true, paraSpaceAfter: 4 });
  note(s, "Our measures: all 1,319 answers per checkpoint (Mac run); steps = the number after the last \"=\" on each line. The paper's Table 3 uses its own definitions on a 45-question slice.", 6.45);
  s.addNotes([
    "The names say local and meta, so we compared their answers. The paper describes how its two pure models behave: Process only writes longer, more verbose chains with more extra steps, and in its Table 3 a lower share of its steps matches the reference. Outcome only is more concise. Our step measure is simpler: the share of written results that match a number in the reference solution.",
    "(Go row by row.) The meta checkpoint writes longer answers, 378 tokens against 296. It writes about 3.4 more calculation steps than the reference, against 0.85. And a smaller share of its steps match the reference, 33 against 50 percent. The behaviour favors one reading: meta behaves like Process only.",
    "So we read meta as Process only and local as Outcome only, and the mixes follow the same naming. This is likely, not confirmed, and it assumes these checkpoints are comparable to the paper's runs: the word local sounds step-level, which points the other way, and only the authors could settle it. Our measures are close to, not the same as, the paper's definitions.",
    "First, how do the five checkpoints compare with the base model?",
  ].join("\n\n"));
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
  note(s, "* Unadjusted two-proportion z-test (treats scores as independent although the questions are shared). One checkpoint per setting, training history unverified. Holds under either name mapping.", 6.5);
  s.addNotes([
    "Part one. The gray bars show the same base model each time: it gets 42.5 percent right. Each green bar is one public checkpoint. All five score higher overall, by about 5 to 11 points.",
    "This part does not depend on the name question: whichever checkpoint is which, all five are above the base. But we did not train them and cannot verify their training history, so this compares these checkpoints under the same prompt.",
    "For comparison: the paper's own base scored 33.1 percent, but it answered directly, without written steps. Ours gets the same step-by-step instruction as the checkpoints, so the two base scores come from different evaluation prompts.",
    "The p-values are below 0.01 for all five. These are simple tests: not adjusted for several comparisons, and they treat the scores as independent although the models answered the same questions. So take them as a rough guide. We also have just one checkpoint per setting.",
    "Now part two: which reward comes out on top?",
  ].join("\n\n"));
}

// ---------------- Slide 5: outcome or step vs the paper ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Outcome or step? Step leads, as in the paper, but lower",
    "Gray: the paper's Table 2 · teal: our final-answer accuracy on the same 1,319 questions · settings mapped as on slide 3");
  s.addChart(pres.charts.BAR, [
    { name: "Paper's Table 2", labels: MODELS, values: PAPER },
    { name: "Our final-answer accuracy", labels: MODELS, values: ACC },
  ], { x: 0.4, y: 1.55, w: 8.3, h: 4.8, barDir: "col", ...chartBase(), chartColors: [HEX.gray, HEX.teal],
       valAxisMaxVal: 70, valAxisMajorUnit: 10, valAxisTitle: "score (%)", showValAxisTitle: true,
       valAxisTitleColor: HEX.gray, valAxisTitleFontSize: 10, dataLabelFormatCode: "0.0", objectName: "accuracy chart" });
  stat(s, 9.0, 1.75, 3.8, 2.1, HEX.teal, "53.4 vs 48.3", "Process only vs Outcome only in our check (p = 0.008*); same order of all five as the paper");
  stat(s, 9.0, 4.05, 3.8, 2.1, HEX.red, "1.5 to 10.3", "points below the paper, for every setting");
  note(s, "* Unadjusted, unpaired two-proportion z-test. ±2.7 points ≈ 95% interval per teal bar. With the opposite name mapping, Outcome only comes out highest and the order changes.", 6.5);
  s.addNotes([
    "Part two. Gray is the paper's Table 2, teal is our final-answer accuracy, with the mapping from slide 3.",
    "In our check, Process only, the step reward, is highest: 53.4 percent against 48.3 for Outcome only. That is about five points, p = 0.008 in a simple unpaired test. And the order of all five settings is the same as in the paper.",
    "But every one of our numbers is lower than the paper's: from 1.5 points for Mix 10/90 up to 10.3 points for Process only.",
    "Be careful with one thing: this order depends on the mapping. With the opposite reading of the names, Outcome only comes out highest and the order changes. That is why slide 3 matters.",
    "So why are our numbers lower? First, could our own setup explain it?",
  ].join("\n\n"));
}

// ---------------- Slide 6: could our setup explain the gap? ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Could our setup explain the lower numbers?",
    "What we checked about the gap to the paper (largest: Process only, 63.7 vs 53.4)");
  const H = (t) => ({ text: t, options: { bold: true, color: HEX.white, fill: { color: HEX.navy }, align: "center" } });
  const L = (t) => ({ text: t, options: { bold: true } });
  const rows = [
    [H("Check"), H("Result")],
    [L("Lenient scoring: right if the reference number appears anywhere in the answer"), "All five rise to 58.7–63.0%: close for Process only and Mix 90/10, but not the paper's pattern (Mix 10/90: 59.4 vs 49.3)"],
    [L("Second machine and software: Mac (MLX) vs Colab (vLLM), 4 models"), "Largest gap about 1.5 points across the 4 models"],
    [L("Answers cut off by the 1,024-token limit"), "35 Process-only answers hit the cap; fixing all 35 adds at most 2.7 points"],
    [L("Prompt format: Outcome-only checkpoint, Mac pilot, first 64 questions"), "Plain prompt 32 right vs chat format 29"],
    [L("Not checkable"), "The authors' exact models and names; the evaluation prompt and decoding for the paper's trained models"],
  ];
  s.addTable(rows, { x: 0.55, y: 1.65, w: 12.2, colW: [6.2, 6.0], fontSize: 13, color: HEX.text,
    valign: "middle", rowH: 0.62, border: { type: "solid", color: HEX.white, pt: 1 }, fill: { color: HEX.panel },
    objectName: "setup checks" });
  note(s, "Right = the final number (in \\boxed{}, after ####, or else the last number) differs from the reference answer by less than 0.00001.");
  s.addNotes([
    "(First row.) If we count an answer right whenever the right number appears anywhere in it, all five go up to 59 to 63 percent. That comes close for Process only and Mix 90/10, but the pattern does not match the paper: Mix 10/90 would be 59.4, where the paper has 49.3.",
    "(Next rows.) A second computer and library differ by about 1.5 points at most. Thirty-five Process-only answers hit the length limit; even if all of them became right, that adds at most 2.7 points. And in a small pilot, the chat format did not help.",
    "These checks did not reproduce the paper's pattern. What we cannot check is the last row: the authors' exact models, and how they evaluated their trained models.",
    "So let's look at the scoring itself, with two real answers.",
  ].join("\n\n"));
}

// ---------------- Slide 7: two scores, two real answers ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "The two rewards can disagree", "Two real answers of one checkpoint (\"local\"), each scored both ways");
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
  s.addNotes([
    "Here are two answers from the same checkpoint, scored both ways.",
    "(Left.) The model counts 40 players and 8 coaches and gets 48, which is correct. So its outcome score is one. It takes a valid route of its own, and only one of the five reference results matches under our scorer, so its step score is 0.2.",
    "(Right.) The model works out that Vince was 7 two years ago and stops there. Vince is 9 now, so the outcome score is zero. But it reached two of the three reference results, so its step score is 0.67.",
    "So a wrong answer can still earn a lot of partial credit. What happens if we score all answers this way?",
  ].join("\n\n"));
}

// ---------------- Slide 8: rescoring vs Table 2 ----------------
{
  const s = pres.addSlide({ masterName: "CONTENT" });
  header(s, null, "Partial credit lands near the paper for the 3 mixes",
    "Our answers rescored with the paper's reward formula for each setting (our rebuild)*");
  const H = (t) => ({ text: t, options: { bold: true, color: HEX.white, fill: { color: HEX.navy }, align: "center" } });
  const c = (t, o = {}) => ({ text: t, options: { align: "center", ...o } });
  const rows = [[H("Setting"), H("Paper reports"), H("Our accuracy"), H("Our reward by setting*")]];
  MODELS.forEach((m, i) => {
    const gap = Math.abs(REWARD[i] - PAPER[i]);
    rows.push([{ text: m, options: { bold: true } }, c(PAPER[i].toFixed(2)), c(ACC[i].toFixed(1)),
      c(REWARD[i].toFixed(1) + (i === 0 ? "†" : ""), i === 4 ? {} : { bold: true, color: gap <= 1.2 ? HEX.green : HEX.orange })]);
  });
  s.addTable(rows, { x: 0.55, y: 1.7, w: 8.1, colW: [2.1, 1.9, 1.9, 2.2], fontSize: 17, color: HEX.text,
    valign: "middle", rowH: 0.72, border: { type: "solid", color: HEX.white, pt: 1 }, fill: { color: HEX.panel },
    objectName: "reward table" });
  stat(s, 9.0, 1.75, 3.8, 2.1, HEX.navy, "840.6", "= 63.73% of 1,319, if each answer is right or wrong: not a whole number");
  s.addShape(pres.shapes.RECTANGLE, { x: 9.0, y: 4.05, w: 3.8, h: 2.1, fill: { color: HEX.panel }, line: { color: HEX.panel },
    objectName: "open question" });
  s.addText("Which scorer made the paper's table?", { x: 9.2, y: 4.15, w: 3.4, h: 1.9, fontFace: "Cambria", fontSize: 22,
    bold: true, color: C.text2, margin: 0, valign: "middle", isTextBox: true });
  note(s, "* Our rebuild of Eq. 1: share of reference results found, ×0.95 (our choice) if parsed results exceed 1.5× the reference count; mixes: our Colab accuracy and step-credit averages recombined with each mix's weights; Outcome only = accuracy. Green: within 1.2 points. † Rescored Mac-run answers (accuracy there 52.6%).", 6.5);
  s.addNotes([
    "Remember the two examples: partial credit can be high even when the answer is wrong. So we scored with our rebuild of the paper's reward formula for each setting. For the mixes, we recombined our Colab accuracy and step-credit averages with each mix's weights; Outcome only stays plain accuracy.",
    "(Point at the last column.) The gaps shrink a lot. Mix 90/10, 50/50 and 10/90 land within 1.2 points of the paper, in green. For Process only we rescored the answers from our Mac run, because the Colab answers were not kept: there it goes from 52.6 to 60.7, about 3 points from the paper's 63.7. Outcome only cannot move, because its reward is its accuracy, and it stays 5.5 points below.",
    "(Point at 840.6.) One more clue: if 63.73 percent came from one right-or-wrong result per question, it would mean 840.6 right answers out of 1,319. A count has to be a whole number.",
    "The paper calls the table final-answer accuracy, while its methods section names a logged reward field. So we leave it as a question: which scorer made the paper's table?",
  ].join("\n\n"));
}

// ---------------- Turkish section (only with INCLUDE_TR=1) ----------------
const TR_LABELS = ["Base (no RL)", ...MODELS];
const EN_ALL = [BASE_ACC, ...ACC.slice(0, 4), ACC[4]];
const TR_ALL = [2.58, 4.78, 4.32, 4.78, 4.62, 3.94]; // base, then MODELS order (mapping above)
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
    ["Does GRPO help?", "All 5 public checkpoints score 5 to 11 points above the base model (their training history is unverified)."],
    ["Outcome or step?", "Step leads (53.4% vs 48.3%), the same order as the paper, if our reading of the model names is right."],
    ["But lower than the paper:", "1.5–10.3 points; partial credit comes close for the mixes, so what its table measures needs clarification."],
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
  note(s, "Limits: which checkpoint is which reward is inferred from behaviour, not confirmed; one public checkpoint per setting, not trained by us; our reward code is rebuilt from the paper; the paper does not state the evaluation prompt and decoding for its trained models.", 6.3);
  s.addNotes([
    "To answer our question. One: does GRPO help? All five public checkpoints score 5 to 11 points above the base model, whichever name is which. We did not train them and could not verify their training history, so this compares these checkpoints.",
    "Two: outcome or step? In our check the step reward leads, 53.4 against 48.3 percent, in the same order as the paper. This depends on our reading of the model names, which is likely but not confirmed.",
    "Three: under that same reading, our numbers are 1.5 to 10.3 points lower than the paper's. Scoring with partial credit brings the three mixes within 1.2 points, and 63.73 percent is not a possible right-or-wrong share of 1,319. So what the paper's table measures needs clarification." + (WITH_TR ? " In Turkish, the same small models barely work at all." : ""),
    "A lesson for us: public checkpoints without model cards are hard to reproduce from. Our limits are at the bottom. Thank you, we are happy to take questions.",
  ].join("\n\n"));
}

(async () => {
  const out = process.argv[2] || "G08_demo_our_check.pptx";
  await pres.writeFile({ fileName: out });
  if (applyTheme) await applyTheme(out, THEME);
  else console.warn("PPTX_SKILL not set: theme colors not applied, the deck uses Office's default palette");
  console.log("wrote", out);
})();
