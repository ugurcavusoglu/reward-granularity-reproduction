# Colab code: evaluation (vLLM) and GRPO training (TRL)

Three Python files hold all the logic; the notebooks are generated from them so the two never drift apart.

| File | What it does |
|---|---|
| `f5lib.py` | Prompt builder, answer extraction, outcome / process / hybrid rewards, difficulty tiers, and the reward functions TRL calls. Used by evaluation and training alike. |
| `eval_one.py` | `python eval_one.py <model> <en\|tr> <out.jsonl> [limit]`: greedy generation for the GSM8K test set with vLLM; writes one JSON line per question (`idx`, `lang`, `answer`, `text`, `n_tokens`, `truncated`). |
| `train_grpo.py` | `python train_grpo.py --reward process --lang tr --out DIR [--epochs 1] [--max_steps N] [--micro 10] [--ckpt DIR]`: GRPO with the paper's configuration. Resumes from the last checkpoint in `--ckpt`. |
| `build_notebooks.py` | `python build_notebooks.py` rewrites the two notebooks from the files above. Edit the `.py` files, then rebuild. |
| `01_eval_checkpoints.ipynb` | Evaluates the paper's five checkpoints and the base model in English and Turkish, then prints and saves `summary.csv`. |
| `02_grpo_train.ipynb` | Trains one reward variant; a 16-step pilot first to measure speed. |

Both notebooks save to Google Drive (`MyDrive/ceng463_f5/`) by default so a disconnect loses nothing; set
`USE_DRIVE = False` to keep everything in `/content`.

## Paper configuration in TRL terms

The paper (section 4.2, Table 4) uses VERL: 64 prompts × 5 rollouts per batch, PPO mini-batch of 8 prompts,
lr 1e-6, KL coefficient 0.001, temperature 0.6, response length 1,024. In TRL's `GRPOConfig`:

| Paper | `GRPOConfig` |
|---|---|
| 64 prompts × 5 rollouts | `num_generations=5`, `generation_batch_size=320` |
| mini-batch of 8 prompts | 40 completions per optimizer step: `per_device_train_batch_size=10`, `gradient_accumulation_steps=4` (8 optimizer steps per batch) |
| lr 1e-6, constant | `learning_rate=1e-6`, `lr_scheduler_type="constant"` |
| KL 0.001 | `beta=0.001` |
| PPO clip 0.2 | `epsilon=0.2` |
| token-level loss | `loss_type="dapo"` |
| group-normalised advantages | `scale_rewards="group"` |
| temperature 0.6, 1,024 tokens | `temperature=0.6`, `max_completion_length=1024` |

Other choices, not from the paper: full fine-tuning in fp32 master weights with bf16 compute (in pure bf16
an update of 1e-6 is mostly rounded away), gradient checkpointing, vLLM in colocate mode with 30% of GPU
memory, a checkpoint every 100 steps with only the latest kept (one is about 5.5 GB, so keep `--ckpt` on
local disk when Drive is small). A second, weight-0 reward function (`accuracy_monitor`) logs training
accuracy next to the reward that is optimized.

One epoch of GSM8K train (7,473 questions) is 116 full batches of 64 = 928 optimizer steps. The paper trained 5 epochs.

## Measured speed (Colab, 5 December 2026)

| Run | GPU | Speed |
|---|---|---|
| Evaluation, 1,319 questions, one model, one language | L4 24 GB | about 2.5 min (English) |
| GRPO pilot, Turkish, 16 steps | L4 24 GB | 16.3 s per step, including vLLM start-up |
| GRPO full run, Turkish, steady state | L4 24 GB | about 9 s per step, so about 2.5 h per epoch |

Versions: vLLM 0.34.0, TRL 1.19.0, transformers 5.22.2, torch 2.14.

## Gotchas we hit

- vLLM starts its engine in a new process, which re-imports the script; keep heavy imports and work inside
  `main()` behind `if __name__ == "__main__":`, or the run dies with "start a new process before the
  current process has finished its bootstrapping phase".
- A T4 has no bf16; `eval_one.py` falls back to fp16 there. Training needs an L4 or A100.
- `eval_one.py` writes to `<out>.part` and renames at the end, so a cut-off run never leaves a file that
  looks complete; the notebook skips files that already exist.
