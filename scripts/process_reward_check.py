"""Mean process reward of saved model outputs, to compare with the paper's Table 2.

Hypothesis: VERL reports val-core/<source>/reward/mean@1 with the training reward
function, so for process-weighted runs the paper's "accuracy" may be the mean reward.
The paper does not fully specify step matching, so two readings are computed:
  recall:    share of reference step values that appear among the model's step results
  precision: share of the model's step results that match a reference value
Both get the x0.95 penalty when the model writes > 1.5x the reference step count.

Usage: python -I process_reward_check.py <gsm8k_test.parquet> <evals_dir> [mode]
"""
import json
import os
import re
import sys

import pyarrow.parquet as pq

TOL = 1e-5
NUM = r"-?\d[\d,]*\.?\d*"


def to_float(s):
    try:
        return float(s.replace(",", "").rstrip("."))
    except ValueError:
        return None


def reference_steps(answer):
    vals = [to_float(v) for v in re.findall(r"<<[^=>]*=(" + NUM + r")>>", answer)]
    return [v for v in vals if v is not None]


def model_steps(text):
    """Result of each written calculation: the number right after the last '=' on a line."""
    out = []
    for line in text.split("\n"):
        if "=" not in line:
            continue
        tail = line.rsplit("=", 1)[1]
        tail = tail.replace("\\$", "").replace("$", "").replace("\\,", "")
        m = re.search(NUM, tail)
        if m:
            v = to_float(m.group(0))
            if v is not None:
                out.append(v)
    return out


def match(v, refs):
    return any(abs(v - r) < TOL for r in refs)


def process_reward(text, answer):
    refs = reference_steps(answer)
    gen = model_steps(text)
    if not refs:
        return None, None
    recall = sum(match(r, gen) for r in refs) / len(refs)
    precision = (sum(match(g, refs) for g in gen) / len(gen)) if gen else 0.0
    if len(gen) > 1.5 * len(refs):
        recall *= 0.95
        precision *= 0.95
    return recall, precision


def main():
    rows = pq.read_table(sys.argv[1]).to_pylist()
    d = sys.argv[2]
    mode = sys.argv[3] if len(sys.argv) > 3 else "raw"
    paper = {"local-rewards-gsm8k": ("process", 1.0, 63.73),
             "gsm8k-combined-rewards_09_local_01_meta": ("hybrid 0.9", 0.9, 61.10),
             "gsm8k-combined-rewards_05_local_05_meta": ("hybrid 0.5", 0.5, 57.40),
             "gsm8k-combined-rewards_01_local_09_meta": ("hybrid 0.1", 0.1, 49.30),
             "meta-rewards-gsm8k": ("outcome", 0.0, 53.75)}
    print("| model | paper % | accuracy % | reward(recall) % | reward(precision) % |")
    print("|---|---|---|---|---|")
    for name, (label, lam, pp) in paper.items():
        p = os.path.join(d, f"{name}_{mode}.jsonl")
        if not os.path.exists(p):
            continue
        recs = [json.loads(line) for line in open(p)]
        if len(recs) < len(rows):
            continue
        acc = rec_sum = prec_sum = 0.0
        n = 0
        for r in recs:
            rc, pr = process_reward(r["text"], rows[r["idx"]]["answer"])
            if rc is None:
                continue
            o = 1.0 if r["flex_ok"] else 0.0
            acc += o
            rec_sum += lam * rc + (1 - lam) * o
            prec_sum += lam * pr + (1 - lam) * o
            n += 1
        print(f"| {label} | {pp:.2f} | {100*acc/n:.2f} | {100*rec_sum/n:.2f} | {100*prec_sum/n:.2f} |")


if __name__ == "__main__":
    main()
