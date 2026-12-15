#!/usr/bin/env bash
# 模块1：用仓库修复后的原对账脚本，在模拟数据上跑回归
# 用法：PYTHON=/tmp/fa-venv/bin/python bash run_repo_fixed.sh
set -euo pipefail
cd "$(dirname "$0")"

PYTHON_BIN="${PYTHON:-python3}"
REPO_SCRIPT="../../bank-flow-reconciliation/银行流水与企业日记账自动对账（差异标记）.py"

rm -rf repo_fixed_run
mkdir -p repo_fixed_run/data
cp "$REPO_SCRIPT" repo_fixed_run/
cp data/银行流水_模拟.xlsx repo_fixed_run/data/银行流水.xlsx
cp data/企业日记账_模拟.xlsx repo_fixed_run/data/企业日记账.xlsx

cd repo_fixed_run
"$PYTHON_BIN" "银行流水与企业日记账自动对账（差异标记）.py"
