# Demo slides

`G08_demo_our_check.pptx` / `.pdf`: our re-measurement for the demo part of our course presentation
(8 December 2026), written for listeners who have not read the paper. It follows our topic's question (F5):
"Does GRPO improve math accuracy in a 0.5B model? Outcome reward or step reward?" Nine slides, in the
order they are presented. The slides carry little text; the speaker notes are the spoken script.

1. Our question: the course question, the two rewards, the paper's claim and what we ran
2. How we evaluated the checkpoints: the paper's setup next to ours
3. The two rewards can disagree: two real answers (#66, #1128), each scored both ways
4. Does GRPO help? The base model vs the five public checkpoints, same instruction, two-proportion z-tests
5. Outcome or step? Our final-answer accuracy next to the paper's Table 2
6. Accuracy by difficulty
7. Could our setup explain the gap? Our checks
8. Rescoring brings 3 checkpoints closer to Table 2, and 63.73% is not a possible share of 1,319
9. Our answer

Reviews by a second
model (GPT Codex) checked the numbers, quotes and claims against the data and the paper before the final
wording.

With `INCLUDE_TR=1` the deck adds the Turkish section after slide 4: the accuracy collapse, Turkish
examples and, with `TR_TRAIN`, our Turkish GRPO run.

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
