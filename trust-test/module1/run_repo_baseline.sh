#!/usr/bin/env bash
# 模块1：以“不改动仓库原脚本”的方式运行现有对账脚本（基线测试）
# 用法：PYTHON=/tmp/fa-venv/bin/python bash run_repo_baseline.sh
set -euo pipefail
cd "$(dirname "$0")"

PYTHON_BIN="${PYTHON:-python3}"
REPO_SCRIPT="../../bank-flow-reconciliation/银行流水与企业日记账自动对账（差异标记）.py"

rm -rf repo_script_run
mkdir -p repo_script_run/data
cp "$REPO_SCRIPT" repo_script_run/
cp data/银行流水_模拟.xlsx repo_script_run/data/银行流水.xlsx
cp data/企业日记账_模拟.xlsx repo_script_run/data/企业日记账.xlsx

cd repo_script_run
"$PYTHON_BIN" "银行流水与企业日记账自动对账（差异标记）.py"
