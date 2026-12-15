#!/usr/bin/env bash
# 模块2「Python / Excel 财务自动化」一键复现
# 用法：bash scripts/run_all.sh
#      PYTHON=/path/to/python bash scripts/run_all.sh
set -euo pipefail
cd "$(dirname "$0")/.."

PY="${PYTHON:-python3}"

echo "== 1/5 生成脏数据与基准指标（种子 20260115） =="
"$PY" scripts/generate_dirty_data.py

echo "== 2/5 清洗 + 指标计算 =="
"$PY" scripts/clean_and_metrics.py

echo "== 3/5 独立校验（64 项） =="
"$PY" scripts/verify_module2.py

echo "== 4/5 案例包自检 =="
"$PY" scripts/check_case_package.py

echo "== 5/5 截图 =="
"$PY" scripts/make_screenshots.py

echo "完成：data/ → outputs/ → screenshots/ 全链路可复现"
