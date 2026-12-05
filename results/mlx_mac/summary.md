# First pass on a Mac (MLX), 3–5 December 2026

Greedy decoding with `mlx-lm` on an Apple M2 Pro, raw prompt (question + instruction, no chat template),
up to 1,024 new tokens, full GSM8K test set (1,319 questions). The hybrid 0.1 checkpoint and the base
model were measured only on Colab (see `../colab_l4/`).

Produced by:

```bash
python -I scripts/summarize.py evals raw
python -I scripts/process_reward_check.py data/gsm8k_test.parquet evals raw
```

(`evals/*_raw.jsonl` are the uncompressed versions of the `.jsonl.gz` files in this folder.)

## Pilot: chat template or raw prompt (3 December)

`pilot/` holds the process checkpoint's answers to the first 64 test questions, once with the model's chat
template and once with the raw prompt. With the chat template all 64 answers start by repeating the system
and user turns (flex accuracy 45.3%); with the raw prompt none do (50.0%). All later runs use the raw prompt.

## Accuracy

| Model | Paper regime | Paper % | Ours flex % (95% CI) | Ours strict % | n | truncated | avg tokens |
|---|---|---|---|---|---|---|---|
| local-rewards-gsm8k | Process only | 63.73 | 48.14 (±2.7) | 0.00 | 1319 | 9 | 296 |
| meta-rewards-gsm8k | Outcome only | 53.75 | 52.62 (±2.7) | 0.83 | 1319 | 32 | 378 |
| gsm8k-combined-rewards_09_local_01_meta | Process 0.9 + Outcome 0.1 | 61.10 | 46.25 (±2.7) | 0.45 | 1319 | 320 | 522 |
| gsm8k-combined-rewards_05_local_05_meta | Process 0.5 + Outcome 0.5 | 57.40 | 51.40 (±2.7) | 0.15 | 1319 | 125 | 429 |

*Strict* is VERL's GSM8K check (`#### <number>` in the last 300 characters). The checkpoints almost always
answer in `\boxed{}`, so strict accuracy is near zero; *flex* reads `\boxed{}`, then `####`, then the last number.

## Mean training reward of the same answers

| model | paper % | accuracy % | reward (recall) % | reward (precision) % |
|---|---|---|---|---|
| process | 63.73 | 48.15 | 63.03 | 56.73 |
| hybrid 0.9 | 61.10 | 46.15 | 60.17 | 46.63 |
| hybrid 0.5 | 57.40 | 51.46 | 57.74 | 45.81 |
| outcome | 53.75 | 52.77 | 52.77 | 52.77 |

The *recall* reading of the process reward (share of reference step results found in the answer) lands within
about one point of the paper's Table 2. That observation is what started the GPU re-run in `../colab_l4/`.
Mac (MLX) and Colab (vLLM) accuracy differ by 0.2 to 1.5 points per model (largest for hybrid 0.9, which
hits the 1,024-token limit most often), inside the ±2.7-point confidence interval.
