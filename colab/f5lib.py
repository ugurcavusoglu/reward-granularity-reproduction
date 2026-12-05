"""Shared prompts, scoring and rewards for the CENG463 F5 experiments (GSM8K, Qwen2.5-0.5B).

Used by both Colab notebooks (evaluation and GRPO training), so evaluation and training
score answers in exactly the same way.

Outcome reward (paper Eq. 2): 1 if the final answer is within 1e-5 of the ground truth.
Process reward (paper Eq. 1, our reading): share of the reference calculation results
(<<expr=value>> in the GSM8K solution) that appear as results of the model's written
calculations, x0.95 when the model writes more than 1.5x the reference step count.
The paper does not publish its matcher; this reading reproduces the authors' Table 2
numbers within about one point on their released checkpoints.
"""
import re

INSTRUCTION = {
    "en": 'Let\'s think step by step and output the final answer after "####".',
    "tr": 'Adım adım düşün ve son cevabı "####" işaretinden sonra yaz.',
}
TOL = 1e-5
MAX_NEW_TOKENS = 1024  # paper Table 4: max response length
NUM = r"-?\d[\d,]*\.?\d*"


def make_prompt(question, lang="en"):
    """Raw (no chat template) prompt: question, instruction, newline."""
    return question.strip() + " " + INSTRUCTION[lang] + "\n"


def to_float(s):
    try:
        return float(str(s).replace(",", "").replace("$", "").rstrip("."))
    except ValueError:
        return None


def gt_answer(answer):
    return answer.split("####")[-1].strip().replace(",", "")


def extract_answer(text):
    """Final answer: last \\boxed{...}, else last '#### x', else the last number in the text."""
    boxed = re.findall(r"\\boxed\{([^}]*)\}", text)
    if boxed:
        nums = re.findall(r"-?[0-9][0-9.,]*", boxed[-1])
        if nums:
            return nums[-1]
    hashes = re.findall(r"####\s*\$?\s*(-?[0-9][0-9.,]*)", text)
    if hashes:
        return hashes[-1]
    nums = re.findall(r"-?[0-9][0-9.,]*", text)
    return nums[-1] if nums else None


def is_correct(text, answer):
    pred = extract_answer(text)
    p, g = (to_float(pred) if pred else None), to_float(gt_answer(answer))
    return p is not None and g is not None and abs(p - g) < TOL


def reference_steps(answer):
    vals = [to_float(v) for v in re.findall(r"<<[^=>]*=(" + NUM + r")>>", answer)]
    return [v for v in vals if v is not None]


def model_steps(text):
    """Result of each written calculation: the number right after the last '=' on a line."""
    out = []
    for line in text.split("\n"):
        if "=" not in line:
            continue
        tail = line.rsplit("=", 1)[1].replace("\\$", "").replace("$", "").replace("\\,", "")
        m = re.search(NUM, tail)
        if m:
            v = to_float(m.group(0))
            if v is not None:
                out.append(v)
    return out


def outcome_reward(text, answer):
    return 1.0 if is_correct(text, answer) else 0.0


def process_reward(text, answer):
    refs = reference_steps(answer)
    if not refs:  # no annotated steps: fall back to the outcome
        return outcome_reward(text, answer)
    gen = model_steps(text)
    r = sum(any(abs(g - ref) < TOL for g in gen) for ref in refs) / len(refs)
    if len(gen) > 1.5 * len(refs):
        r *= 0.95
    return r


def hybrid_reward(text, answer, lam):
    """Paper Eq. 3: lam * process + (1 - lam) * outcome."""
    return lam * process_reward(text, answer) + (1 - lam) * outcome_reward(text, answer)


def solution_steps(answer):
    """Paper Table 1 difficulty: number of solution lines before the '####' line."""
    return len([line for line in answer.split("####")[0].split("\n") if line.strip()])


def tier(answer):
    n = solution_steps(answer)
    return "easy (2-3)" if n <= 3 else ("medium (4-5)" if n <= 5 else "hard (6+)")


# --- TRL reward functions: (completions, answer, **kwargs) -> list[float] ---------------

def make_trl_reward(lam):
    """lam = 0 outcome, 1 process, else hybrid. The name shows up in TRL's logs."""
    def reward(completions, answer, **kwargs):
        return [hybrid_reward(c, a, lam) for c, a in zip(completions, answer)]
    reward.__name__ = {0.0: "outcome", 1.0: "process"}.get(lam, f"hybrid_{lam}")
    return reward


def accuracy_monitor(completions, answer, **kwargs):
    """Weight-0 reward: logs training accuracy next to the reward actually optimized."""
    return [outcome_reward(c, a) for c, a in zip(completions, answer)]
