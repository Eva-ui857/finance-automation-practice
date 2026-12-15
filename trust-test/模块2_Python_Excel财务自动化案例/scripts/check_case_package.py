# -*- coding: utf-8 -*-
"""模块2：案例包完整性自检。

检查目录结构、必需文件、脏数据规模、清洗日志、指标输出、截图与校验结论，
任一不通过则退出码为 1。

用法：python scripts/check_case_package.py
"""
from __future__ import annotations

import json
from pathlib import Path

import openpyxl
import pandas as pd

CASE_DIR = Path(__file__).resolve().parents[1]
checks: list[tuple[str, bool, str]] = []


def check(item: str, ok: bool, detail: str = "") -> None:
    checks.append((item, bool(ok), detail))
    print(f"[{'PASS' if ok else 'FAIL'}] {item}" + (f" | {detail}" if detail else ""))


def main() -> int:
    for name in ["README.md", "assumptions.md", "data", "calculations", "outputs",
                 "screenshots", "scripts", "排错记录"]:
        check(f"目录/文件存在：{name}", (CASE_DIR / name).exists())

    for name in ["脏数据_销售与费用.xlsx", "基准指标.json"]:
        check(f"数据文件：data/{name}", (CASE_DIR / "data" / name).exists())

    for name in ["清洗结果_指标汇总.xlsx", "指标结果.json", "校验结果.json"]:
        check(f"输出文件：outputs/{name}", (CASE_DIR / "outputs" / name).exists())

    for name in ["generate_dirty_data.py", "clean_and_metrics.py", "verify_module2.py",
                 "make_screenshots.py", "check_case_package.py", "run_all.sh",
                 "requirements.txt"]:
        check(f"脚本/依赖：scripts/{name}", (CASE_DIR / "scripts" / name).exists())

    for name in ["失败复盘.md", "待删除清单.md"]:
        check(f"排错记录：{name}", (CASE_DIR / "排错记录" / name).exists())

    for name in ["指标计算说明.md", "指标计算说明.csv"]:
        check(f"口径说明：calculations/{name}", (CASE_DIR / "calculations" / name).exists())

    shots = sorted((CASE_DIR / "screenshots").glob("*.png"))
    check("截图数量 ≥4", len(shots) >= 4, f"{len(shots)} 张")
    check("截图体积正常（>5KB）", all(p.stat().st_size > 5000 for p in shots))

    raw = pd.read_excel(CASE_DIR / "data" / "脏数据_销售与费用.xlsx", sheet_name=None)
    check("脏数据 3 个工作表", set(raw) == {"销售明细", "费用明细", "字段说明"}, "/".join(raw))
    check("原始销售 39 行 / 费用 19 行",
          len(raw["销售明细"]) == 39 and len(raw["费用明细"]) == 19,
          f"{len(raw['销售明细'])} / {len(raw['费用明细'])}")

    wb = openpyxl.load_workbook(CASE_DIR / "outputs" / "清洗结果_指标汇总.xlsx")
    expected_sheets = ["指标汇总", "清洗后_销售明细", "清洗后_费用明细", "区域收入汇总",
                       "月度收入汇总", "清洗日志", "异常数据"]
    check("输出 7 个工作表", wb.sheetnames == expected_sheets, "/".join(wb.sheetnames))

    sales = pd.read_excel(CASE_DIR / "outputs" / "清洗结果_指标汇总.xlsx", sheet_name="清洗后_销售明细")
    expense = pd.read_excel(CASE_DIR / "outputs" / "清洗结果_指标汇总.xlsx", sheet_name="清洗后_费用明细")
    check("清洗后销售 30 行 / 费用 15 行", len(sales) == 30 and len(expense) == 15,
          f"{len(sales)} / {len(expense)}")

    metrics = json.loads((CASE_DIR / "outputs" / "指标结果.json").read_text(encoding="utf-8"))
    check("销售收入 291,422.80", abs(metrics["销售收入合计"] - 291422.80) < 0.01,
          f"{metrics['销售收入合计']:,.2f}")
    check("净贡献 52,242.74", abs(metrics["净贡献"] - 52242.74) < 0.01,
          f"{metrics['净贡献']:,.2f}")

    verify = json.loads((CASE_DIR / "outputs" / "校验结果.json").read_text(encoding="utf-8"))
    check("独立校验 64/64 通过", verify["校验项总数"] == 64 and verify["不通过"] == 0,
          f"{verify['通过']}/{verify['校验项总数']}")

    failed = [c for c in checks if not c[1]]
    print(f"\n合计 {len(checks)} 项：通过 {len(checks) - len(failed)}，不通过 {len(failed)}")
    return 0 if not failed else 1


if __name__ == "__main__":
    raise SystemExit(main())
