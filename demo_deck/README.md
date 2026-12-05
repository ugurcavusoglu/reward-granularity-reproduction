# Demo slides

`G08_demo_our_check.pptx` / `.pdf`: eight slides and two backup slides on our re-measurement, made for the
demo part of our course presentation (8 December 2026).

1. Setup: paper vs our check
2. Accuracy vs the paper's Table 2
3. One answer, two scores (test question #1128)
4. Table 2 tracks the training reward
5. Why our numbers are lower: seven possible explanations, what we checked for each, and the verdict
6. Accuracy by difficulty
7. English examples: two right answers (one by its own route, which the process reward scores 0.2) and
   two typical failures, with the failing line marked
8. Takeaways

With `INCLUDE_TR=1` the deck adds the Turkish section after slide 7: the accuracy collapse, Turkish
examples (a fluent right answer, a right answer with wrong reasoning, a loop, a switch to English) and, with
`TR_TRAIN`, our Turkish GRPO run.

Backup: the lenient-scoring table and the chain-of-thought baseline. Every slide has speaker notes.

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
