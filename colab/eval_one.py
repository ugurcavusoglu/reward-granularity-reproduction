"""Greedy GSM8K test evaluation of one model in one language with vLLM.

Usage: python eval_one.py <model id or path> <en|tr> <out.jsonl> [limit, 0 = all 1,319]
en: openai/gsm8k test questions. tr: NovusResearch/gsm8k-Translated-TR test, Turkish
questions scored against the English answer (ground truth and reference steps).
"""
import json
import os
import sys

import f5lib as L


def main():
    # Heavy imports stay inside main(): vLLM spawns its engine process, which re-imports this file.
    import torch
    from datasets import load_dataset
    from vllm import LLM, SamplingParams

    model, lang, out = sys.argv[1], sys.argv[2], sys.argv[3]
    limit = int(sys.argv[4]) if len(sys.argv) > 4 else 0

    if lang == "en":
        ds = load_dataset("openai/gsm8k", "main", split="test")
        questions, answers = ds["question"], ds["answer"]
    elif lang == "tr":
        ds = load_dataset("NovusResearch/gsm8k-Translated-TR", split="test")
        questions, answers = ds["translated_question"], ds["answer"]
    else:
        sys.exit(f"unknown language: {lang}")
    n = len(questions) if limit <= 0 else min(limit, len(questions))
    prompts = [L.make_prompt(q, lang) for q in questions[:n]]

    # T4 (compute 7.5) has no native bf16; L4, A100 and newer do.
    dtype = "bfloat16" if torch.cuda.get_device_capability()[0] >= 8 else "float16"
    llm = LLM(model=model, dtype=dtype, max_model_len=3072, gpu_memory_utilization=0.85, seed=0)
    tok = llm.get_tokenizer()
    stop = [tok.convert_tokens_to_ids(t) for t in ("<|endoftext|>", "<|im_end|>")]
    params = SamplingParams(temperature=0.0, max_tokens=L.MAX_NEW_TOKENS, stop_token_ids=stop)
    results = llm.generate(prompts, params)

    tmp = out + ".part"
    with open(tmp, "w") as f:
        for i, r in enumerate(results):
            c = r.outputs[0]
            f.write(json.dumps({"idx": i, "lang": lang, "answer": answers[i], "text": c.text,
                                "n_tokens": len(c.token_ids), "truncated": c.finish_reason == "length"},
                               ensure_ascii=False) + "\n")
    os.replace(tmp, out)  # a cut-off run never leaves a file that looks complete
    print(f"wrote {n} rows to {out} ({dtype})")


if __name__ == "__main__":
    main()
