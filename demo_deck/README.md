# Demo slides

`G08_demo_our_check.pptx` / `.pdf`: our re-measurement for the demo part of our course presentation
(8 December 2026), written for listeners who have not read the paper. It follows our topic's question (F5):
"Does GRPO improve math accuracy in a 0.5B model? Outcome reward or step reward?" Eight slides, in the
order they are presented. The slides carry little text; the speaker notes are the spoken script.

1. Our question: the course question, the two rewards, the paper's claim and what we ran
2. How we evaluated the checkpoints: the paper's setup next to ours
3. Which checkpoint is which? The names say "local"/"meta"; behaviour vs the paper's Table 3 says
   "meta" = process (likely, not confirmed)
4. Does GRPO help? The base model vs the five public checkpoints, same instruction
5. Outcome or step? Step leads, in the paper's order, but 1.5-10.3 points lower; the notes cover the
   checks of our own setup (lenient scoring, the token limit)
6. The two rewards can disagree: two real answers (#66, #1128), each scored both ways
7. Partial credit lands within 1.2 points of the paper for the three mixes, and 63.73% is not a possible
   share of 1,319
8. Our answer, by how sure we are: shown (all five checkpoints beat the base), likely (step leads, if the
   mapping holds), open (what the paper's Table 2 measures)

Reviews by a second model (GPT Codex) checked the numbers, quotes and claims against the data and the
paper before the final wording.

With `INCLUDE_TR=1` the deck adds the Turkish section before the last slide: the accuracy collapse,
Turkish examples and, with `TR_TRAIN`, our Turkish GRPO run.

## Rebuild

```bash
npm install
node build_demo.js G08_demo_our_check.pptx
```

The numbers are constants at the top of `build_demo.js`, copied from `../results/colab_l4/`.
`INCLUDE_TR=1` adds the Turkish slides; `TR_TRAIN=<file.json>` adds the Turkish training slide from a JSON
file with `{acc_tr, acc_en, steps, curve: [[step, reward, accuracy], ...]}`.

The deck uses theme colours, which pptxgenjs cannot write itself. We set them with a helper from a
PowerPoint tool we used (`PPTX_SKILL=<dir>` points at it); without it the script still builds the deck but
warns that Office's default palette is used. The committed `.pptx` and `.pdf` have the intended colours.
