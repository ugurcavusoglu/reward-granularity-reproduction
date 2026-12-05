# Demo slides

`G08_demo_our_check.pptx` / `.pdf`: our re-measurement for the demo part of our course presentation
(8 December 2026). Five slides, then two backup slides.

1. Setup: paper vs our check
2. Our accuracy vs the paper's reported accuracy (its Table 2), with a footnote on why our numbers are lower (what we checked)
3. The paper's numbers track the training reward: our reconstructed reward, the paper's own clues (section 4.2 and
   the 1,319-question count check), and one real answer scored both ways (test question #1128)
4. English examples: two right answers (one by its own route, which the process reward scores 0.2) and
   two failures, with the failing line marked
5. Takeaways

With `INCLUDE_TR=1` the deck adds the Turkish section after slide 4: the accuracy collapse, Turkish
examples and, with `TR_TRAIN`, our Turkish GRPO run.

Backup: a fair baseline (chain of thought for every model) and accuracy by difficulty. Every slide has
speaker notes.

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
