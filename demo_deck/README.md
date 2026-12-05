# Demo slides

`G08_demo_our_check.pptx` / `.pdf`: our re-measurement for the demo part of our course presentation
(8 December 2026), written for listeners who have not read the paper. It follows our topic's question (F5):
"Does GRPO improve math accuracy in a 0.5B model? Outcome reward or step reward?" Six slides, then two
backup slides.

1. Our question: the course question, our three steps, the two ways to score an answer (also the two
   rewards) and the five models
2. Does GRPO help? The base model vs each GRPO-trained model, same instruction, with two-proportion z-tests
3. Outcome or step reward? Our final-answer accuracy next to the paper's numbers (with a footnote on what
   we checked about our setup)
4. Rescoring brings 3 checkpoints closer to Table 2: our reward scores, the paper's own clues (section 5.1 vs 4.2, and 63.73% is not a possible
   share of 1,319) and one answer scored both ways (#1128)
5. What the model gets right and wrong: four real answers, failing lines marked
6. Our answer

Backup: accuracy by difficulty, and setup details. Every slide has speaker notes. Reviews by a second model
(GPT Codex) checked the numbers, quotes and claims against the data and the paper before the final wording.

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
