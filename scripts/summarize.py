"""Accuracy table for evals/*_<mode>.jsonl against the paper's Table 2.

Usage: python3 -I summarize.py <evals_dir> [mode]
"""
import json
import math
import os
import sys

PAPER = {  # Table 2, test accuracy (%) on 1,319 questions
    "local-rewards-gsm8k": ("Process only", 63.73),
    "meta-rewards-gsm8k": ("Outcome only", 53.75),
    "gsm8k-combined-rewards_09_local_01_meta": ("Process 0.9 + Outcome 0.1", 61.10),
    "gsm8k-combined-rewards_05_local_05_meta": ("Process 0.5 + Outcome 0.5", 57.40),
    "gsm8k-combined-rewards_01_local_09_meta": ("Process 0.1 + Outcome 0.9", 49.30),
    "Qwen2.5-0.5B": ("Base (paper: no CoT)", 33.13),
}


def main():
    d = sys.argv[1]
    mode = sys.argv[2] if len(sys.argv) > 2 else "raw"
    print(f"| Model | Paper regime | Paper % | Ours flex % (95% CI) | Ours strict % | n | truncated | avg tokens |")
    print("|---|---|---|---|---|---|---|---|")
    for name, (regime, paper) in PAPER.items():
        p = os.path.join(d, f"{name}_{mode}.jsonl")
        if not os.path.exists(p):
            continue
        r = [json.loads(line) for line in open(p)]
        n = len(r)
        if n == 0:
            continue
        acc = sum(x["flex_ok"] for x in r) / n
        half = 1.96 * math.sqrt(acc * (1 - acc) / n)
        strict = sum(x["strict_ok"] for x in r) / n
        trunc = sum(x["truncated"] for x in r)
        avg = sum(x["n_tokens"] for x in r) / n
        print(f"| {name} | {regime} | {paper:.2f} | {100*acc:.2f} (±{100*half:.1f}) "
              f"| {100*strict:.2f} | {n} | {trunc} | {avg:.0f} |")


if __name__ == "__main__":
    main()
