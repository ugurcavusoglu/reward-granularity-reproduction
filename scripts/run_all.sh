#!/bin/zsh
# Evaluate each checkpoint on the full GSM8K test set, one at a time,
# deleting each model after its eval (the disk is nearly full).
set -u
D=${0:A:h:h}  # repository root (this script lives in scripts/)
MODE=${1:-raw}
export HF_HOME=$D/hfhome HF_HUB_DISABLE_TELEMETRY=1
PY=$D/venv/bin/python
REPOS=(
  palandyeanagha/local-rewards-gsm8k
  palandyeanagha/meta-rewards-gsm8k
  palandyeanagha/gsm8k-combined-rewards_09_local_01_meta
  palandyeanagha/gsm8k-combined-rewards_05_local_05_meta
  palandyeanagha/gsm8k-combined-rewards_01_local_09_meta
  Qwen/Qwen2.5-0.5B
)
cd $D/scripts || exit 1
for repo in $REPOS; do
  name=${repo:t}
  out=$D/evals/${name}_${MODE}.jsonl
  if [[ -f $out && $(wc -l < $out) -ge 1319 ]]; then echo "skip $name (done)"; continue; fi
  echo "=== $name $(date +%H:%M:%S)"
  $PY -I -c "
import sys; from huggingface_hub import snapshot_download
snapshot_download(sys.argv[1], local_dir=sys.argv[2], allow_patterns=['*.json','*.safetensors','*.txt','*.jinja'])
" $repo $D/models/$name || { echo "download failed: $name"; continue; }
  $PY -I gsm_eval.py $D/models/$name $D/data/gsm8k_test.parquet $D/evals/${name}_${MODE}.jsonl 0 64 $MODE 2>&1 | grep -vi warn | tail -1
  rm -rf "${D:?}/models/${name:?}"
done
echo "ALL DONE $(date +%H:%M:%S)"
