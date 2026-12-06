# Re-checking *Reward Granularity in RLVR* on GSM8K

The paper [*Reward Granularity in RLVR: Comparing Process and Outcome Reward Structures for Mathematical
Reasoning in SLMs*](https://arxiv.org/abs/2607.02869) trains Qwen2.5-0.5B with GRPO on GSM8K under five
rewards, from pure process (step) reward to pure outcome (final answer) reward, and reports that the
process reward wins: 63.73% test accuracy against 53.75% for the outcome reward (Table 2).

We are a student group presenting this paper in a machine learning course (CENG463, IYTE, Fall 2026).
Before presenting it, we re-measured the five trained checkpoints that are public on Hugging Face, and then
applied the paper's training method to Turkish math questions. This repository holds the code, the raw
outputs and the numbers, so anyone can check or extend them.

![The eight demo slides](docs/img/demo_deck_overview.png)

## Findings

The checkpoint names do not say which reward each one used; the rows below use the mapping inferred from
the checkpoints' behaviour (see [How we measured](#how-we-measured)): likely, not confirmed by the authors.

| Setting (λ = process weight) | Checkpoint | Paper, Table 2 | Our final-answer accuracy | Our reward at that λ | Turkish accuracy |
|---|---|---|---|---|---|
| Process only (λ = 1.0) | `meta-rewards-gsm8k` | 63.73 | 53.45 | 60.68* | 4.78 |
| Mix 90/10 (λ = 0.9) | `combined_01_local_09_meta` | 61.10 | 51.93 | 59.94 | 4.32 |
| Mix 50/50 (λ = 0.5) | `combined_05_local_05_meta` | 57.40 | 50.72 | 57.20 | 4.78 |
| Mix 10/90 (λ = 0.1) | `combined_09_local_01_meta` | 49.30 | 47.76 | 49.10 | 4.62 |
| Outcome only (λ = 0.0) | `local-rewards-gsm8k` | 53.75 | 48.29 | 48.29 | 3.94 |
| Base Qwen2.5-0.5B, no RL | – | 33.13 (direct answer) | 42.53 (step by step) | – | 2.58 |

All numbers are percentages on the 1,319 GSM8K test questions; the 95% confidence interval of each English
accuracy is about ±2.7 points. Source: [`results/colab_l4/summary.csv`](results/colab_l4/summary.csv), whose
rows still carry the first, name-based labels (its `process` row is `local-rewards`, its `outcome` row is
`meta-rewards`, `hybrid 0.9` is `09_local_01_meta`, `hybrid 0.1` is `01_local_09_meta`). The mixes' reward
is recombined from that file's accuracy and step-credit averages with each mix's λ. *Process only: our
answers from the Mac run rescored (accuracy there 52.62), because the Colab answers were not kept.

1. **All five checkpoints beat the base model by 5 to 11 points** under the same step-by-step prompt
   (two-proportion z-tests, all p < 0.01). This holds under either name mapping; we did not train the
   checkpoints and cannot verify their training history.
2. **Step reward leads, in the paper's order, but lower.** Process only scores 53.4% against 48.3% for
   Outcome only (z = 2.65, p = 0.008, unpaired), and the five settings rank as in the paper in all 10 pairs.
   Every accuracy is 1.5 to 10.3 points below Table 2. Under the opposite mapping, Outcome only would be
   highest and the order would change.
3. **Partial credit lands near the paper for the three mixes.** Scoring with our rebuild of the paper's
   reward (λ·process + (1−λ)·outcome) puts Mix 90/10, 50/50 and 10/90 within 1.2 points of Table 2;
   Process only stays 3.0 points below and Outcome only 5.5. Also, 63.73% of 1,319 is 840.6 questions,
   not a whole number, so that value cannot be a right-or-wrong share of the full test set. What Table 2
   measures needs clarification from the authors.
4. **The step reward gives partial credit to wrong answers.** In test question #1128 the `local-rewards`
   checkpoint gets two of three reference steps right and the final answer wrong: accuracy 0, step reward
   0.67.
5. **Looser accuracy definitions do not recover the paper's pattern.** Counting an answer correct when the
   ground truth appears anywhere in the text lifts all five to 58.7–63.0%, but puts Mix 10/90 at 59.4%
   against the paper's 49.3% ([`lenient_scoring.csv`](results/colab_l4/lenient_scoring.csv)).
6. **Part of the paper's gain over the base model may come from the prompt.** The paper evaluates the base
   model with direct answers (33.13%). With the same step-by-step prompt as the RL models it gets 42.53%.
6. **In Turkish, every model collapses to 2.6–4.8%.** Given GSM8K questions translated into Turkish, the
   models either repeat themselves until the 1,024-token limit (605 to 853 of 1,319 answers per model) or
   switch to English and misread the question. The base model fails the same way, so the problem is the
   0.5B model's Turkish, not the RL training.

### Turkish GRPO run (in progress)

We are training Qwen2.5-0.5B with the paper's method and settings (GRPO, process reward, 5 rollouts,
lr 1e-6, KL 0.001, up to 1,024 tokens) on the Turkish GSM8K training questions, for one epoch on a Colab L4.
Results go to [`results/train_tr/`](results/train_tr/) when the run ends.

## What is in this repository

```
colab/                 GPU code (Google Colab): evaluation with vLLM, GRPO training with TRL
  f5lib.py             prompts, answer extraction, outcome / process / hybrid rewards (shared)
  eval_one.py          greedy evaluation of one model in one language
  train_grpo.py        GRPO training with the paper's configuration
  build_notebooks.py   generates the two notebooks from the three files above
  01_eval_checkpoints.ipynb, 02_grpo_train.ipynb
scripts/               first pass on a Mac with MLX (Apple Silicon)
results/
  colab_l4/            the main numbers (vLLM on an NVIDIA L4)
  mlx_mac/             the Mac numbers and the raw model outputs behind them
  train_tr/            the Turkish training run (logs, curves, evaluation)
demo_deck/             the slides (pptx + pdf) and the script that builds them
docs/RAPOR_tr.html     the full report in Turkish
```

Each folder has its own README with the details.

## Reproduce

**On Colab (recommended).** Open
[`colab/01_eval_checkpoints.ipynb`](https://colab.research.google.com/github/ugurcavusoglu/reward-granularity-reproduction/blob/main/colab/01_eval_checkpoints.ipynb)
in Colab, pick a GPU runtime and run the cells top to bottom. A free T4 works; an L4 takes about 2.5 minutes
per model and language. The training notebook is
[`colab/02_grpo_train.ipynb`](https://colab.research.google.com/github/ugurcavusoglu/reward-granularity-reproduction/blob/main/colab/02_grpo_train.ipynb);
see [`colab/README.md`](colab/README.md) for run times and memory settings.

**On a Mac.** See [`scripts/README.md`](scripts/README.md). This needs no GPU account: 8 to 13 minutes per model
on an M2 Pro, plus a download of about 1 GB per checkpoint.

## How we measured

- **Models:** the five checkpoints published by the Hugging Face user
  [palandyeanagha](https://huggingface.co/palandyeanagha) (`local-rewards-gsm8k`, `meta-rewards-gsm8k`,
  `gsm8k-combined-rewards_{09_local_01_meta, 05_local_05_meta, 01_local_09_meta}`). The names do not
  say which is the process and which the outcome setting, and the paper never uses "local" or "meta".
  Our first runs assumed "local" = process; the checkpoints' behaviour (answer length, extra steps, share of
  steps that match the reference, compared with the paper's Table 3) points the other way, so the demo
  slides use **"meta" = process, "local" = outcome** (likely, not confirmed). `colab/` and `scripts/` and
  the result tables still carry the first, name-based labels. The model cards have no README or licence.
- **Data:** [`openai/gsm8k`](https://huggingface.co/datasets/openai/gsm8k) test split, 1,319 questions.
  Turkish: [`NovusResearch/gsm8k-Translated-TR`](https://huggingface.co/datasets/NovusResearch/gsm8k-Translated-TR),
  which keeps the order of `openai/gsm8k`; Turkish questions are scored against the English answer, so
  translated number formats cannot break scoring.
- **Prompt:** the question, a space, then `Let's think step by step and output the final answer after "####".`
  and a newline (VERL's GSM8K instruction), without a chat template. With the chat template the checkpoints
  echo the prompt first. Turkish uses the same instruction in Turkish.
- **Decoding:** greedy, at most 1,024 new tokens (the paper's response length).
- **Accuracy:** the final answer is the last `\boxed{}` (the checkpoints almost always use it), else the
  number after the last `####`, else the last number in the text; correct if within 1e-5 of the ground truth.
- **Process reward (our reading of the paper's Eq. 1):** the share of the reference solution's
  `<<expression=value>>` results that appear as the result of one of the model's written calculations (the
  number after the last `=` on a line), multiplied by 0.95 when the model writes more than 1.5× as many
  steps as the reference. The authors have not released their code, so this matcher is a reconstruction.
- **Difficulty tiers:** number of solution lines before `####` in the reference answer (easy 2–3,
  medium 4–5, hard 6+), as in the paper's Table 1.

## Caveats

- Which checkpoint used which reward is inferred from behaviour, not confirmed by the authors. Findings 2
  and 3 depend on it; finding 1 does not.
- Our process-reward matcher is a reconstruction. A different matcher would move the reward column by a
  few points; it does not change the accuracy column.
- We assume the Hugging Face checkpoints are the paper's models. If they are not, findings 1 to 5 describe
  these checkpoints, not the paper.
- One greedy run per model. The paper does not state its decoding settings.
- We have not run the paper's training ourselves in English, so we cannot say whether a fresh run would
  reproduce the reported accuracy.

## Licences and credits

- Code in this repository: MIT ([`LICENSE`](LICENSE)).
- GSM8K: MIT. NovusResearch/gsm8k-Translated-TR: MIT. Qwen2.5-0.5B: Apache 2.0.
- The paper's checkpoints are not redistributed here; the code downloads them from Hugging Face.
- The raw outputs in `results/` are model generations on GSM8K questions.

The code and the documents were written with help from Claude Code (Anthropic's coding assistant). Every
number in this repository comes from the scripts here and the output files they produced.
