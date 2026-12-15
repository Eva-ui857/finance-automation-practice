# -*- coding: utf-8 -*-
"""模块1：案例包完整性自检。

检查目录结构、必需文件、数据行数、输出工作表、截图数量与校验结论，
任一不通过则退出码为 1，可直接用于交付前自检。

用法：python scripts/check_case_package.py
"""
from __future__ import annotations

import json
import sys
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

    for name in ["银行流水_模拟.xlsx", "企业日记账_模拟.xlsx", "场景清单.xlsx"]:
        check(f"数据文件：data/{name}", (CASE_DIR / "data" / name).exists())
    check("兼容性演示数据：data/原仓库演示数据/",
          len(list((CASE_DIR / "data" / "原仓库演示数据").glob("*.xlsx"))) == 2)

    for name in ["对账结果_增强版_带差异标记.xlsx", "修复前后对比.xlsx",
                 "修复前后对比.json", "校验结果.json"]:
        check(f"输出文件：outputs/{name}", (CASE_DIR / "outputs" / name).exists())
    for run in ["修复前", "修复后", "演示数据_修复前", "演示数据_修复后"]:
        check(f"原脚本运行目录：outputs/原脚本运行/{run}",
              (CASE_DIR / "outputs" / "原脚本运行" / run).is_dir())

    for name in ["generate_module1_data.py", "reconcile_enhanced.py",
                 "reconcile_original_fixed.py", "reconcile_original_before_fix.py",
                 "run_original_reconcile.py", "compare_fixed_vs_baseline.py",
                 "verify_module1.py", "make_screenshots.py", "check_case_package.py",
                 "run_all.sh", "requirements.txt"]:
        check(f"脚本/依赖：scripts/{name}", (CASE_DIR / "scripts" / name).exists())

    for name in ["失败复盘.md", "待删除清单.md"]:
        check(f"排错记录：{name}", (CASE_DIR / "排错记录" / name).exists())

    shots = sorted((CASE_DIR / "screenshots").glob("*.png"))
    check("截图数量 ≥4", len(shots) >= 4, f"{len(shots)} 张")
    check("截图体积正常（>5KB）", all(p.stat().st_size > 5000 for p in shots))

    bank = pd.read_excel(CASE_DIR / "data" / "银行流水_模拟.xlsx")
    book = pd.read_excel(CASE_DIR / "data" / "企业日记账_模拟.xlsx")
    manifest = pd.read_excel(CASE_DIR / "data" / "场景清单.xlsx")
    check("银行流水 22 笔", len(bank) == 22, f"{len(bank)} 行")
    check("企业日记账 22 笔", len(book) == 22, f"{len(book)} 行")
    check("场景清单 22 组 / 8 类", len(manifest) == 22 and manifest["场景类型"].nunique() == 8,
          f"{len(manifest)} 组 / {manifest['场景类型'].nunique()} 类")

    wb = openpyxl.load_workbook(CASE_DIR / "outputs" / "对账结果_增强版_带差异标记.xlsx")
    check("增强版输出 4 个工作表", wb.sheetnames == ["对账明细", "汇总", "人工判断清单", "重复记录检查"],
          "/".join(wb.sheetnames))

    detail = pd.read_excel(CASE_DIR / "outputs" / "对账结果_增强版_带差异标记.xlsx", sheet_name="对账明细")
    check("对账明细 34 行 / 匹配 12 笔",
          len(detail) == 34 and int((detail["对账标记"] == "√匹配成功").sum()) == 12,
          f"{len(detail)} 行 / {int((detail['对账标记'] == '√匹配成功').sum())} 笔")

    compare = json.loads((CASE_DIR / "outputs" / "修复前后对比.json").read_text(encoding="utf-8"))
    after = compare["同套模拟数据"]["修复后"]
    check("修复后假匹配 = 0", after["假匹配数"] == 0, str(after["假匹配数"]))
    check("修复前后对比结论全部符合预期", compare.get("修复后是否全部符合预期") is True)

    verify = json.loads((CASE_DIR / "outputs" / "校验结果.json").read_text(encoding="utf-8"))
    critical = [c for c in verify["校验明细"]
                if c["结果"] != "通过" and not c["编号"].startswith("3.")]
    check("独立校验无当前失败项", not critical, f"{len(critical)} 项")
    check("历史缺陷项仅限修复前基线", verify.get("其中修复前缺陷项", 0) == 7,
          f"{verify.get('其中修复前缺陷项')} 项")

    failed = [c for c in checks if not c[1]]
    print(f"\n合计 {len(checks)} 项：通过 {len(checks) - len(failed)}，不通过 {len(failed)}")
    return 0 if not failed else 1


if __name__ == "__main__":
    raise SystemExit(main())
