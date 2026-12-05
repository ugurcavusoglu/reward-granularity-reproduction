# Mac scripts (MLX on Apple Silicon)

Our first pass, before we had a GPU: greedy evaluation of the checkpoints with
[`mlx-lm`](https://github.com/ml-explore/mlx-lm) on an M2 Pro. The Colab code in `../colab/` replaced it for
the final numbers; the two agree within 1.5 points (see `../results/mlx_mac/summary.md`).

| File | What it does |
|---|---|
| `gsm_eval.py` | `python -I gsm_eval.py <model_dir> <test.parquet> <out.jsonl> [limit] [batch] [chat\|raw]`: batched greedy generation, up to 1,024 tokens, resumable. Records both VERL's strict `####` check and the flexible `\boxed{}` → `####` → last-number check. |
| `run_all.sh` | Downloads each checkpoint, evaluates it, deletes it again (the disk was nearly full). |
| `summarize.py` | Accuracy table against the paper's Table 2. |
| `process_reward_check.py` | Re-scores the saved answers with the process reward (two readings: recall and precision) to compare with Table 2. |

## Setup

```bash
python3 -m venv venv
./venv/bin/pip install mlx-lm pyarrow huggingface_hub
mkdir -p data evals models
./venv/bin/python -I -c "
from huggingface_hub import hf_hub_download; import shutil
p = hf_hub_download('openai/gsm8k', 'main/test-00000-of-00001.parquet', repo_type='dataset')
shutil.copy(p, 'data/gsm8k_test.parquet')"
zsh scripts/run_all.sh raw           # about 10 minutes per model on an M2 Pro
./venv/bin/python -I scripts/summarize.py evals raw
./venv/bin/python -I scripts/process_reward_check.py data/gsm8k_test.parquet evals raw
```

`raw` mode sends the question and instruction without a chat template; `chat` mode applies the model's
chat template, which makes these checkpoints repeat the prompt before answering.
