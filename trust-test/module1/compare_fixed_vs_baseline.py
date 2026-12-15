# -*- coding: utf-8 -*-
"""模块1：输出原对账脚本“修复前 / 修复后”回归对比。

对比口径：同一套 22+22 笔模拟数据（trust-test/module1/data）。
另附仓库原始 61+61 笔演示数据的兼容性对比。
"""
from __future__ import annotations

import json
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

BASE_DIR = Path(__file__).resolve().parent
OUT_DIR = BASE_DIR / "输出结果"
OUT_DIR.mkdir(exist_ok=True)
MANIFEST = pd.read_excel(BASE_DIR / "data" / "场景清单.xlsx")


def red_rows(marked_file: Path) -> int:
    wb = load_workbook(marked_file)
    ws = wb.active
    headers = [cell.value for cell in ws[1]]
    status_col = headers.index("对账标记") + 1
    count = 0
    for row in range(2, ws.max_row + 1):
        status = str(ws.cell(row=row, column=status_col).value)
        fills = [str(ws.cell(row=row, column=col).fill.fgColor.rgb).upper()
                 for col in range(1, ws.max_column + 1)]
        if "×" in status and all(color.endswith("FFCCCC") for color in fills):
            count += 1
    return count


def stats(run_dir: Path, with_check: bool) -> dict:
    detail = pd.read_excel(run_dir / "对账结果_原始表.xlsx")
    matched = detail[detail["对账标记"] == "√匹配成功"]
    left = detail[detail["对账标记"] == "×银行流水存在，账面无记录"]
    right = detail[detail["对账标记"] == "×账面存在，银行流水无记录"]
    result = {
        "明细行数": len(detail),
        "匹配笔数": len(matched),
        "银行单边笔数": len(left),
        "账套单边笔数": len(right),
        "差异笔数": len(left) + len(right),
        "假匹配数": int(matched["发生额"].isna().sum()),
        "标红行数": red_rows(run_dir / "对账结果_带差异标记.xlsx"),
        "重复记录组数": 0,
        "拆分合并候选组数": 0,
        "流水号凭证号追溯": "有" if ("银行流水号" in detail.columns and "凭证号" in detail.columns) else "无",
        "输出列数": len(detail.columns),
    }
    if with_check:
        check = run_dir / "对账检查_重复与拆分合并.xlsx"
        dup = pd.read_excel(check, sheet_name="重复记录")
        manual = pd.read_excel(check, sheet_name="拆分合并")
        summary = pd.read_excel(check, sheet_name="汇总")
        summary_map = dict(zip(summary["项目"], summary["数值"]))
        result["重复记录组数"] = len(dup)
        result["拆分合并候选组数"] = len(manual)
        result["汇总页假匹配数"] = int(summary_map.get("假匹配数（发生额为空）", -1))
    return result


def style(path: Path) -> None:
    wb = load_workbook(path)
    fill = PatternFill("solid", fgColor="1F4E78")
    green = PatternFill("solid", fgColor="E2EFDA")
    red = PatternFill("solid", fgColor="FFCCCC")
    for ws in wb.worksheets:
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
    ws = wb["同套模拟数据"]
    for col, width in {"A": 24, "B": 14, "C": 14, "D": 14, "E": 12, "F": 46}.items():
        ws.column_dimensions[col].width = width
    for row in range(2, ws.max_row + 1):
        result = ws.cell(row=row, column=5).value
        ws.cell(row=row, column=5).fill = green if result == "通过" else red
    ws = wb["原仓库演示数据"]
    for col, width in {"A": 24, "B": 14, "C": 14, "D": 14, "E": 12, "F": 46}.items():
        ws.column_dimensions[col].width = width
    for row in range(2, ws.max_row + 1):
        result = ws.cell(row=row, column=5).value
        ws.cell(row=row, column=5).fill = green if result == "通过" else red
    wb.save(path)


def main() -> None:
    baseline = stats(BASE_DIR / "repo_script_run" / "输出结果", with_check=False)
    fixed = stats(BASE_DIR / "repo_fixed_run" / "输出结果", with_check=True)
    baseline_demo = stats(BASE_DIR / "repo_baseline_demo_run" / "输出结果", with_check=False)
    fixed_demo = stats(BASE_DIR / "repo_fixed_demo_run" / "输出结果", with_check=True)

    expected = {
        "明细行数": int(MANIFEST["预期匹配行数"].sum() + MANIFEST["预期银行单边行数"].sum()
                       + MANIFEST["预期账套单边行数"].sum()),
        "匹配笔数": int(MANIFEST["预期匹配行数"].sum()),
        "银行单边笔数": int(MANIFEST["预期银行单边行数"].sum()),
        "账套单边笔数": int(MANIFEST["预期账套单边行数"].sum()),
        "差异笔数": int(MANIFEST["预期银行单边行数"].sum() + MANIFEST["预期账套单边行数"].sum()),
        "假匹配数": 0,
        "标红行数": int(MANIFEST["预期银行单边行数"].sum() + MANIFEST["预期账套单边行数"].sum()),
        "重复记录组数": 2,
        "拆分合并候选组数": 2,
        "流水号凭证号追溯": "有",
    }
    descriptions = {
        "明细行数": "重复记录展开后行数；修复前因 NaN 笛卡尔积虚增",
        "匹配笔数": "√匹配成功",
        "银行单边笔数": "银行有、账面无",
        "账套单边笔数": "账面有、银行无",
        "差异笔数": "银行单边 + 账套单边",
        "假匹配数": "匹配行中发生额为空的笔数，修复目标为 0",
        "标红行数": "差异行整行标红数量",
        "重复记录组数": "同日期、同方向、同金额多笔",
        "拆分合并候选组数": "拆分 1 组 + 合并 1 组",
        "流水号凭证号追溯": "是否保留银行流水号与凭证号",
    }
    rows = []
    for key in expected:
        after = fixed[key]
        if isinstance(expected[key], str):
            ok = after == expected[key]
        else:
            ok = abs(float(after) - float(expected[key])) < 1e-9
        rows.append([key, baseline[key], after, expected[key], "通过" if ok else "不通过",
                     descriptions[key]])
    compare_df = pd.DataFrame(rows, columns=["指标", "修复前", "修复后", "预期", "结论", "说明"])

    demo_rows = []
    for key in ["明细行数", "匹配笔数", "银行单边笔数", "账套单边笔数", "差异笔数",
                "假匹配数", "标红行数"]:
        demo_rows.append([key, baseline_demo[key], fixed_demo[key],
                          "修复后假匹配=0", "通过" if fixed_demo["假匹配数"] == 0 else "不通过",
                          "原仓库 61+61 笔演示数据兼容性检查"])
    demo_df = pd.DataFrame(demo_rows, columns=["指标", "修复前", "修复后", "预期", "结论", "说明"])

    out = OUT_DIR / "修复前后对比.xlsx"
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        compare_df.to_excel(writer, sheet_name="同套模拟数据", index=False)
        demo_df.to_excel(writer, sheet_name="原仓库演示数据", index=False)
    style(out)

    payload = {
        "同套模拟数据": {"修复前": baseline, "修复后": fixed, "预期": expected},
        "原仓库演示数据": {"修复前": baseline_demo, "修复后": fixed_demo},
        "修复后是否全部符合预期": all(row[4] == "通过" for row in rows),
    }
    (OUT_DIR / "修复前后对比.json").write_text(
        json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    print("修复前 / 修复后对比（同一套 22+22 笔模拟数据）")
    print(compare_df.to_string(index=False))
    print("\n原仓库 61+61 笔演示数据兼容性")
    print(demo_df.to_string(index=False))
    print(f"\n对比文件：{out}")
    print(f"对比 JSON：{OUT_DIR / '修复前后对比.json'}")


if __name__ == "__main__":
    main()
