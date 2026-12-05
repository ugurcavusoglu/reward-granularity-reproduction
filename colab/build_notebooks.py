"""Build the two Colab notebooks from f5lib.py, eval_one.py and train_grpo.py (one source of truth)."""
import json
import os

HERE = os.path.dirname(os.path.abspath(__file__))


def src(name):
    with open(os.path.join(HERE, name)) as f:
        return f.read()


def md(text):
    return {"cell_type": "markdown", "metadata": {}, "source": text.strip("\n").splitlines(True)}


def code(text):
    return {"cell_type": "code", "metadata": {}, "execution_count": None, "outputs": [],
            "source": text.strip("\n").splitlines(True)}


def notebook(cells, gpu):
    return {"cells": cells, "nbformat": 4, "nbformat_minor": 0,
            "metadata": {"accelerator": "GPU", "colab": {"gpuType": gpu, "provenance": []},
                         "kernelspec": {"display_name": "Python 3", "name": "python3"},
                         "language_info": {"name": "python"}}}


DRIVE = '''
# Results go to Google Drive so a disconnect loses nothing. Set USE_DRIVE = False to keep them in /content.
USE_DRIVE = True
import os
if USE_DRIVE:
    from google.colab import drive
    drive.mount("/content/drive")
    BASE = "/content/drive/MyDrive/ceng463_f5"
else:
    BASE = "/content/ceng463_f5"
os.makedirs(BASE, exist_ok=True)
print("saving under", BASE)
'''

EVAL = [
    md('''
# CENG463 F5: evaluate the paper's checkpoints on GSM8K (English and Turkish)

Paper: *Reward Granularity in RLVR* (arXiv 2607.02869), Qwen2.5-0.5B + GRPO on GSM8K.

This notebook runs each released checkpoint greedily on the 1,319 GSM8K test questions and reports:

- **accuracy**: the final answer (`\\boxed{}`, else `####`, else last number) within 1e-5 of the ground truth;
- **mean reward**: the paper's own training reward for that model (λ·process + (1−λ)·outcome).
  Our earlier check found that the paper's Table 2 numbers for the process-weighted models match this
  mean reward, not accuracy. This notebook repeats that check on a GPU.

Turkish: the questions of `NovusResearch/gsm8k-Translated-TR` (same order as openai/gsm8k), scored against the
English answer, so Turkish number formats in the translated answers cannot break scoring.

**Runtime:** a free T4 is enough (Runtime → Change runtime type → T4 GPU). Each model downloads about 1 GB
on Colab's connection, not yours. Run the cells top to bottom; a rerun skips finished files.
'''),
    code('''
!nvidia-smi --query-gpu=name,memory.total --format=csv
!pip install -q vllm datasets
'''),
    code(DRIVE),
    md("Shared scoring code (the same file is used by the training notebook)."),
    code("%%writefile f5lib.py\n" + src("f5lib.py")),
    code("%%writefile eval_one.py\n" + src("eval_one.py")),
    md('''
## Settings

`LIMIT = 50` gives a quick smoke test (a few minutes); `LIMIT = 0` runs all 1,319 questions.
Add your own trained models to `EXTRA_MODELS` (the training notebook saves them under `train/<run>/final`).
'''),
    code('''
# (label, model id or path, λ of the reward it was trained with, paper Table 2 %)
MODELS = [
    ("process",    "palandyeanagha/local-rewards-gsm8k",                      1.0, 63.73),
    ("hybrid 0.9", "palandyeanagha/gsm8k-combined-rewards_09_local_01_meta", 0.9, 61.10),
    ("hybrid 0.5", "palandyeanagha/gsm8k-combined-rewards_05_local_05_meta", 0.5, 57.40),
    ("hybrid 0.1", "palandyeanagha/gsm8k-combined-rewards_01_local_09_meta", 0.1, 49.30),
    ("outcome",    "palandyeanagha/meta-rewards-gsm8k",                      0.0, 53.75),
    ("base",       "Qwen/Qwen2.5-0.5B",                                      None, 33.13),  # paper: no CoT
]
EXTRA_MODELS = [
    # ("ours process en", BASE + "/train/process_en/final", 1.0, None),
]
LANGS = ["en", "tr"]
LIMIT = 0
EVAL_DIR = f"{BASE}/evals" + (f"_limit{LIMIT}" if LIMIT else "")
os.makedirs(EVAL_DIR, exist_ok=True)
'''),
    code('''
def out_path(label, lang):
    return f"{EVAL_DIR}/{label.replace(' ', '_')}_{lang}.jsonl"

for label, model, lam, paper in MODELS + EXTRA_MODELS:
    for lang in LANGS:
        p = out_path(label, lang)
        if os.path.exists(p):
            print("skip (done):", p)
            continue
        print(f"=== {label} [{lang}] {model}")
        get_ipython().system(f'python eval_one.py "{model}" {lang} "{p}" {LIMIT}')
        if not os.path.exists(p):
            print("FAILED:", label, lang, "(see the log above)")
'''),
    md("## Results"),
    code('''
import csv, importlib, json, math
import f5lib as L
importlib.reload(L)

TIERS = ["easy (2-3)", "medium (4-5)", "hard (6+)"]
table = []
for label, model, lam, paper in MODELS + EXTRA_MODELS:
    for lang in LANGS:
        p = out_path(label, lang)
        if not os.path.exists(p):
            continue
        recs = [json.loads(line) for line in open(p)]
        n = len(recs)
        ok = [L.is_correct(r["text"], r["answer"]) for r in recs]
        acc = sum(ok) / n
        row = {"model": label, "lang": lang, "n": n,
               "accuracy %": round(100 * acc, 2),
               "±95% CI": round(196 * math.sqrt(acc * (1 - acc) / n), 2),
               "mean reward %": (round(100 * sum(L.hybrid_reward(r["text"], r["answer"], lam) for r in recs) / n, 2)
                                 if lam is not None else ""),
               "paper Table 2 %": paper if paper is not None else "",
               "truncated": sum(r["truncated"] for r in recs)}
        for t in TIERS:
            idx = [i for i, r in enumerate(recs) if L.tier(r["answer"]) == t]
            row[t] = round(100 * sum(ok[i] for i in idx) / len(idx), 1) if idx else ""
        table.append(row)

if table:
    cols = list(table[0])
    print(" | ".join(cols))
    for r in table:
        print(" | ".join(str(r[c]) for c in cols))
    with open(f"{EVAL_DIR}/summary.csv", "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        w.writerows(table)
    print("saved", f"{EVAL_DIR}/summary.csv")
'''),
    md('''
**How to read it:** if *mean reward* tracks the paper's column while *accuracy* does not, Table 2 reports the
training reward for the process-weighted models. Outcome (λ = 0) has reward = accuracy by definition, so it is
the control row. The base model in the paper was evaluated without chain of thought (33.13%); here it gets the
same step-by-step prompt as the others, so expect a different number.
'''),
]

TRAIN = [
    md('''
# CENG463 F5: GRPO training of Qwen2.5-0.5B on GSM8K (paper config)

Trains one reward variant (outcome, process or a hybrid) with TRL's `GRPOTrainer`, vLLM generation in the
same process, and the paper's settings (section 4.2, Table 4): 64 prompts × 5 rollouts per batch, mini-batch 8,
lr 1e-6, KL 0.001, temperature 0.6, up to 1,024 new tokens. Full fine-tuning (no LoRA), as in the paper.

**Runtime:** an **L4** or **A100** (Runtime → Change runtime type). A T4 has no bf16 and is too slow for this.
On an L4 one epoch takes about 2.5 h.

**Do a pilot first.** `PILOT = True` runs 16 optimizer steps (2 batches) and prints a time estimate for the full
run. Then set `PILOT = False`. Checkpoints go to Drive every 100 steps; if Colab disconnects, run the cells again
and training resumes from the last checkpoint.

Step counts: 1 epoch = 116 full batches = 928 TRL optimizer steps. The paper trained 5 epochs (580 batches).
'''),
    code('''
!nvidia-smi --query-gpu=name,memory.total --format=csv
!pip install -q "trl[vllm]" datasets
'''),
    code(DRIVE),
    code("%%writefile f5lib.py\n" + src("f5lib.py")),
    code("%%writefile train_grpo.py\n" + src("train_grpo.py")),
    code('''
REWARD = "process"   # outcome | process | hybrid09 | hybrid05 | hybrid01
LANG = "en"          # en | tr (Turkish questions, English answers for the reward)
EPOCHS = 1           # paper: 5
PILOT = True         # 16 optimizer steps first, to measure speed
MICRO = 10           # completions per forward pass; lower to 8 or 5 on an out-of-memory error

RUN_DIR = f"{BASE}/train/{REWARD}_{LANG}" + ("_pilot" if PILOT else "")   # final model + logs (Drive)
CKPT_DIR = f"/content/ckpt/{REWARD}_{LANG}" + ("_pilot" if PILOT else "")  # checkpoints, ~5.5 GB each (local disk)
steps = "--max_steps 16" if PILOT else f"--epochs {EPOCHS}"
!python train_grpo.py --reward {REWARD} --lang {LANG} --out "{RUN_DIR}" --ckpt "{CKPT_DIR}" --micro {MICRO} {steps}
'''),
    code('''
import json, os
log = json.load(open(f"{RUN_DIR}/log_history.json"))
end = [e for e in log if "train_runtime" in e]
if PILOT and end:
    per_step = end[-1]["train_runtime"] / 16
    print(f"{per_step:.1f} s per optimizer step (includes vLLM start-up, so this overestimates)")
    for ep in (1, 5):
        print(f"{ep} epoch(s) = {928 * ep} steps = about {928 * ep * per_step / 3600:.1f} h")
'''),
    code('''
import matplotlib.pyplot as plt
logged = [e for e in log if "reward" in e]
keys = sorted({k for e in logged for k in e if k.startswith("rewards/") and k.endswith("/mean")})
keys += ["frac_reward_zero_std"]
fig, axes = plt.subplots(1, len(keys), figsize=(5 * len(keys), 3.5))
for ax, k in zip(axes, keys):
    xs = [e["step"] for e in logged if k in e]
    ax.plot(xs, [e[k] for e in logged if k in e])
    ax.set_title(k)
    ax.set_xlabel("optimizer step")
plt.tight_layout()
plt.savefig(f"{RUN_DIR}/curves.png", dpi=120)
plt.show()
'''),
    md('''
**Next:** evaluate the trained model with the evaluation notebook: add
`("ours <reward> <lang>", BASE + "/train/<reward>_<lang>/final", λ, None)` to `EXTRA_MODELS` there.
`rewards/accuracy_monitor/mean` is training accuracy (weight 0, logged only); `frac_reward_zero_std` is the share
of prompt groups whose 5 rollouts all got the same reward (no learning signal).
'''),
]

for name, cells, gpu in (("01_eval_checkpoints.ipynb", EVAL, "T4"), ("02_grpo_train.ipynb", TRAIN, "A100")):
    with open(os.path.join(HERE, name), "w") as f:
        json.dump(notebook(cells, gpu), f, indent=1, ensure_ascii=False)
    print("wrote", name, len(cells), "cells")
