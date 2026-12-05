"""Greedy GSM8K test evaluation of a Hugging Face checkpoint with MLX.

Usage: python -I gsm_eval.py <model_dir> <test.parquet> <out.jsonl> [limit] [batch] [chat|raw]
Prompt follows VERL's GSM8K preprocessing: question + instruction, chat template.
Resumable: rows already in out.jsonl are skipped.
"""
import json
import os
import re
import sys
import time

import pyarrow.parquet as pq
from mlx_lm import batch_generate, load

INSTRUCTION = 'Let\'s think step by step and output the final answer after "####".'
CLIP = 300  # VERL's gsm8k reward only looks at the last 300 characters
MAX_TOKENS = 1024  # paper: max response length


def gt_answer(answer):
    return answer.split("####")[-1].strip().replace(",", "")


def strict_extract(text):
    """VERL gsm8k 'strict': last '#### <number>' in the last 300 characters."""
    found = re.findall(r"#### (\-?[0-9\.\,]+)", text[-CLIP:])
    if not found:
        return None
    return found[-1].replace(",", "").replace("$", "")


def to_float(s):
    try:
        return float(s.replace(",", "").replace("$", "").rstrip("."))
    except (ValueError, AttributeError):
        return None


def flexible_extract(text):
    """Paper-style: \\boxed{}, then '####', then the last number in the text."""
    boxed = re.findall(r"\\boxed\{([^}]*)\}", text)
    if boxed:
        nums = re.findall(r"\-?[0-9][0-9\.,]*", boxed[-1])
        if nums:
            return nums[-1]
    hashes = re.findall(r"####\s*\$?\s*(\-?[0-9][0-9\.,]*)", text)
    if hashes:
        return hashes[-1]
    nums = re.findall(r"\-?[0-9][0-9\.,]*", text)
    return nums[-1] if nums else None


def main():
    model_dir, data, out = sys.argv[1], sys.argv[2], sys.argv[3]
    limit = int(sys.argv[4]) if len(sys.argv) > 4 and sys.argv[4] != "0" else None
    batch = int(sys.argv[5]) if len(sys.argv) > 5 else 64
    mode = sys.argv[6] if len(sys.argv) > 6 else "chat"
    rows = pq.read_table(data).to_pylist()
    if limit:
        rows = rows[:limit]
    done = set()
    if os.path.exists(out):
        with open(out) as f:
            done = {json.loads(line)["idx"] for line in f}
    model, tok = load(model_dir)
    tok.add_eos_token("<|im_end|>")
    todo = [i for i in range(len(rows)) if i not in done]
    t0 = time.time()
    with open(out, "a") as f:
        for start in range(0, len(todo), batch):
            idxs = todo[start:start + batch]
            texts = [rows[i]["question"] + " " + INSTRUCTION for i in idxs]
            if mode == "chat":
                prompts = [tok.apply_chat_template([{"role": "user", "content": q}],
                                                   add_generation_prompt=True) for q in texts]
            else:
                prompts = [tok.encode(q + "\n") for q in texts]
            res = batch_generate(model, tok, prompts, max_tokens=MAX_TOKENS,
                                 completion_batch_size=batch, return_token_ids=True)
            for i, text, ids in zip(idxs, res.texts, res.token_ids):
                gt = gt_answer(rows[i]["answer"])
                s = strict_extract(text)
                fl = flexible_extract(text)
                fv, gv = (to_float(fl) if fl else None), to_float(gt)
                f.write(json.dumps({
                    "idx": i, "gt": gt, "strict": s, "flex": fl,
                    "strict_ok": s == gt,
                    "flex_ok": fv is not None and gv is not None and abs(fv - gv) < 1e-5,
                    "n_tokens": len(ids), "truncated": len(ids) >= MAX_TOKENS,
                    "text": text,
                }) + "\n")
            f.flush()
            print(f"{start + len(idxs)}/{len(todo)} done, {time.time() - t0:.0f}s", flush=True)


if __name__ == "__main__":
    main()
