#!/usr/bin/env bash
# 模块 3 模拟案例 —— 一键复现
# 说明：脚本位于项目根目录 scripts/，本文件只是从案例目录调用它们。
# 运行：bash examples/模块3模拟案例/run_all.sh
set -euo pipefail

CASE_DIR="$(cd "$(dirname "$0")" && pwd)"
PROJ="$(cd "$CASE_DIR/../.." && pwd)"
PY="${PYTHON:-/workspace/.venv/bin/python}"

cd "$PROJ"
echo "[1/5] 生成模拟数据（随机种子 20250601）"
"$PY" scripts/generate_mock_data.py

echo "[2/5] 执行模块 3 分析"
"$PY" scripts/analyze_fs.py

echo "[3/5] 分析结果校验（33 项）"
"$PY" scripts/verify_analysis.py

echo "[4/5] 构建数据包与数字溯源表"
"$PY" scripts/build_case_package.py

echo "[5/5] 数据包一致性检查（20 项）"
"$PY" scripts/check_case_package.py

echo "完成：$CASE_DIR"
