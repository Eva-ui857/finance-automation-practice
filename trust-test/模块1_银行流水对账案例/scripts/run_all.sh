#!/usr/bin/env bash
# 模块1「银行流水与日记账对账」一键复现
# 用法：bash scripts/run_all.sh
#      PYTHON=/path/to/python bash scripts/run_all.sh
set -euo pipefail
cd "$(dirname "$0")/.."

PY="${PYTHON:-python3}"

echo "== 1/6 生成模拟数据（种子 20260115） =="
"$PY" scripts/generate_module1_data.py

echo "== 2/6 增强版对账 =="
"$PY" scripts/reconcile_enhanced.py

echo "== 3/6 原脚本修复前 / 修复后回归（含仓库演示数据兼容性） =="
"$PY" scripts/run_original_reconcile.py

echo "== 4/6 修复前后对比 =="
"$PY" scripts/compare_fixed_vs_baseline.py

echo "== 5/6 独立校验（71 项） =="
"$PY" scripts/verify_module1.py

echo "== 6/6 案例包自检 + 截图 =="
"$PY" scripts/check_case_package.py
"$PY" scripts/make_screenshots.py

echo "完成：data/ → outputs/ → screenshots/ 全链路可复现"
