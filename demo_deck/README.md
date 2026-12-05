# Demo slides

`G08_demo_our_check.pptx` / `.pdf`: our re-measurement for the demo part of our course presentation
(8 December 2026). Eight slides, then two backup slides, ten pages at most.

1. Setup: paper vs our check
2. Accuracy vs the paper's Table 2, with a footnote on why our numbers are lower (what we ruled out)
3. Table 2 tracks the training reward, with one real answer scored both ways (test question #1128)
4. English examples: two right answers (one by its own route, which the process reward scores 0.2) and
   two typical failures, with the failing line marked
5. Turkish: the same models collapse
6. Turkish examples: a fluent right answer, a right answer with wrong reasoning, a loop, a switch to English
7. Our Turkish GRPO run (only with `TR_TRAIN`)
8. Takeaways

Backup: a fair baseline (chain of thought for every model) and accuracy by difficulty. Every slide has
speaker notes.

## Rebuild

```bash
npm install
node build_demo.js G08_demo_our_check.pptx
```

The numbers are constants at the top of `build_demo.js`, copied from `../results/colab_l4/`.
`INCLUDE_TR=0` leaves out the Turkish slides; `TR_TRAIN=<file.json>` adds the Turkish training slide from a JSON
file with `{acc_tr, acc_en, steps, curve: [[step, reward, accuracy], ...]}`.

The deck uses theme colours, which pptxgenjs cannot write itself. We set them with a helper from a
PowerPoint tool we used (`PPTX_SKILL=<dir>` points at it); without it the script still builds the deck but
warns that Office's default palette is used. The committed `.pptx` and `.pdf` have the intended colours.
