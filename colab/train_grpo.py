"""GRPO on the GSM8K train set with the paper's reward variants (TRL, vLLM colocate, one GPU).

Usage: python train_grpo.py --reward process --lang en --out DIR [--epochs 1] [--max_steps -1] [--micro 10]

Paper config (section 4.2, Table 4) mapped to TRL: 64 prompts x 5 rollouts per batch
(generation_batch_size 320), mini-batch of 8 prompts = 40 completions per optimizer step,
so 8 optimizer steps per batch; lr 1e-6, KL 0.001, temperature 0.6, 1,024 new tokens.
One paper "step" (one batch) = 8 TRL steps; 1 epoch = 116 batches = 928 TRL steps, 5 epochs = 580 batches.
"""
import argparse
import json
import os

for k, v in {"RANK": "0", "LOCAL_RANK": "0", "WORLD_SIZE": "1",
             "MASTER_ADDR": "localhost", "MASTER_PORT": "29512"}.items():
    os.environ.setdefault(k, v)  # single-process distributed setup for vLLM colocate

import f5lib as L

LAMBDA = {"outcome": 0.0, "process": 1.0, "hybrid09": 0.9, "hybrid05": 0.5, "hybrid01": 0.1}


def main():
    # Heavy imports stay inside main(): vLLM may spawn processes that re-import this file.
    import torch
    from datasets import load_dataset
    from transformers import AutoTokenizer, TrainerCallback
    from transformers.trainer_utils import get_last_checkpoint
    from trl import GRPOConfig, GRPOTrainer

    ap = argparse.ArgumentParser()
    ap.add_argument("--reward", choices=list(LAMBDA), required=True)
    ap.add_argument("--lang", choices=["en", "tr"], default="en")
    ap.add_argument("--out", required=True)
    ap.add_argument("--epochs", type=float, default=1.0)
    ap.add_argument("--max_steps", type=int, default=-1, help="optimizer steps; overrides --epochs when > 0")
    ap.add_argument("--micro", type=int, default=10, help="completions per forward pass; must divide 40")
    ap.add_argument("--model", default="Qwen/Qwen2.5-0.5B")
    ap.add_argument("--ckpt", default=None, help="checkpoint dir (default: --out); keep it off Drive, a checkpoint is ~5.5 GB")
    a = ap.parse_args()
    assert 40 % a.micro == 0, "--micro must divide 40"
    ckpt = a.ckpt or a.out
    os.makedirs(a.out, exist_ok=True)

    if a.lang == "en":
        ds = load_dataset("openai/gsm8k", "main", split="train")
        ds = ds.map(lambda r: {"prompt": L.make_prompt(r["question"], "en")})
    else:  # Turkish question, English answer for the reward
        ds = load_dataset("NovusResearch/gsm8k-Translated-TR", split="train")
        ds = ds.map(lambda r: {"prompt": L.make_prompt(r["translated_question"], "tr")})
    ds = ds.select_columns(["prompt", "answer"])

    cfg = GRPOConfig(
        output_dir=ckpt,
        model_init_kwargs={"dtype": "float32"},  # fp32 master weights: bf16 weights round away 1e-6 updates
        bf16=True,
        learning_rate=1e-6, lr_scheduler_type="constant", weight_decay=0.01, max_grad_norm=1.0,
        num_generations=5, generation_batch_size=320,
        per_device_train_batch_size=a.micro, gradient_accumulation_steps=40 // a.micro,
        max_completion_length=L.MAX_NEW_TOKENS, temperature=0.6,
        beta=0.001, epsilon=0.2, loss_type="dapo", scale_rewards="group",
        num_train_epochs=a.epochs, max_steps=a.max_steps,
        use_vllm=True, vllm_mode="colocate", vllm_gpu_memory_utilization=0.3, vllm_max_model_length=2048,
        gradient_checkpointing=True,
        reward_weights=[1.0, 0.0],  # the second function only logs training accuracy
        logging_steps=1, save_strategy="steps", save_steps=100, save_total_limit=1,
        report_to="none", seed=42,
    )
    class SaveEachEpoch(TrainerCallback):
        """Keep a bf16 copy of the weights after every epoch (~1 GB each), so a 5-epoch run also gives 1..4."""
        def on_epoch_end(self, args, state, control, model=None, **kwargs):
            d = os.path.join(ckpt, f"epoch{round(state.epoch)}")
            model.save_pretrained(d, state_dict={k: v.to(torch.bfloat16) for k, v in model.state_dict().items()})
            AutoTokenizer.from_pretrained(a.model).save_pretrained(d)
            print("saved", d, "at step", state.global_step, flush=True)

    trainer = GRPOTrainer(model=a.model, reward_funcs=[L.make_trl_reward(LAMBDA[a.reward]), L.accuracy_monitor],
                          args=cfg, train_dataset=ds, callbacks=[SaveEachEpoch()])
    last = get_last_checkpoint(ckpt) if os.path.isdir(ckpt) else None
    print("resuming from", last) if last else print("starting fresh")
    trainer.train(resume_from_checkpoint=last)
    trainer.save_model(os.path.join(a.out, "final"))
    with open(os.path.join(a.out, "log_history.json"), "w") as f:
        json.dump(trainer.state.log_history, f)
    print("saved", os.path.join(a.out, "final"))


if __name__ == "__main__":
    main()
