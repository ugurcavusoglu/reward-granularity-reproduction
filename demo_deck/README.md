# Demo slides

`G08_demo_our_check.pptx` / `.pdf`: our re-measurement for the demo part of our course presentation
(8 December 2026), written for listeners who have not read the paper. Five slides, then three backup slides.

1. What we did: the paper's claim, our three steps, the two ways to score an answer and the five models
2. On real accuracy, process reward does not win (with a footnote on what we checked about our setup)
3. The paper's numbers look like partial-credit scores: our reward scores, the paper's own clues
   (section 5.1 vs 4.2, and 63.73% is not a possible share of 1,319) and one answer scored both ways (#1128)
4. What the model gets right and wrong: four real answers, failing lines marked
5. What our check shows

Backup: the paper's base-model comparison, accuracy by difficulty, and setup details. Every slide has
speaker notes. Two independent reviews by a second model (GPT Codex) checked the numbers, quotes and claims
against the data and the paper before the final wording.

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
