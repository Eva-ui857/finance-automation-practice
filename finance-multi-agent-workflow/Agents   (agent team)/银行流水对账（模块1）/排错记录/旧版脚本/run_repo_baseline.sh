#!/usr/bin/env bash
# 模块1：复跑“修复前”基线（使用归档的原始脚本，避免仓库脚本修复后无法重现缺陷）
# 用法：PYTHON=/tmp/fa-venv/bin/python bash run_repo_baseline.sh
set -euo pipefail
cd "$(dirname "$0")"

PYTHON_BIN="${PYTHON:-python3}"
REPO_SCRIPT="baseline_original/银行流水与企业日记账自动对账（差异标记）_修复前.py"

rm -rf repo_script_run
mkdir -p repo_script_run/data
cp "$REPO_SCRIPT" repo_script_run/银行流水与企业日记账自动对账（差异标记）.py
cp data/银行流水_模拟.xlsx repo_script_run/data/银行流水.xlsx
cp data/企业日记账_模拟.xlsx repo_script_run/data/企业日记账.xlsx

cd repo_script_run
"$PYTHON_BIN" "银行流水与企业日记账自动对账（差异标记）.py"
