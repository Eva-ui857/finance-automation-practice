# -*- coding: utf-8 -*-
"""模块1：对账结果独立校验。

校验对象：
1. 增强版对账输出（应与场景清单的预期完全一致）；
2. 原对账脚本修复前的输出（量化空值交叉匹配缺陷）；
3. 原对账脚本修复后的输出（回归验证缺陷已闭环）；
4. 模拟数据可复现性（调用生成函数重算并与 data/ 中的 xlsx 比对）。

输出：outputs/校验结果.json、控制台 PASS/FAIL 清单
"""
from __future__ import annotations

import hashlib
import json
import platform
import sys
from datetime import datetime
from pathlib import Path

import openpyxl
import pandas as pd

SCRIPTS_DIR = Path(__file__).resolve().parent
CASE_DIR = SCRIPTS_DIR.parent
DATA_DIR = CASE_DIR / "data"
OUT_DIR = CASE_DIR / "outputs"
BASELINE_DIR = OUT_DIR / "原脚本运行" / "修复前"
FIXED_DIR = OUT_DIR / "原脚本运行" / "修复后"

ENHANCED_FILE = OUT_DIR / "对账结果_增强版_带差异标记.xlsx"
BASELINE_FILE = BASELINE_DIR / "对账结果_带差异标记.xlsx"
FIXED_FILE = FIXED_DIR / "对账结果_原始表.xlsx"
FIXED_MARKED = FIXED_DIR / "对账结果_带差异标记.xlsx"
FIXED_CHECK = FIXED_DIR / "对账检查_重复与拆分合并.xlsx"

checks: list[dict] = []


def add(code: str, item: str, expected, actual, ok: bool, note: str = "") -> None:
    checks.append({
        "编号": code,
        "核对项": item,
        "预期": expected,
        "实际": actual,
        "结果": "通过" if ok else "不通过",
        "说明": note,
    })
    mark = "PASS" if ok else "FAIL"
    print(f"[{mark}] {code} {item} | 预期={expected} | 实际={actual}" + (f" | {note}" if note else ""))


def num(value) -> float:
    return float(value)


def eq_money(a, b, tol: float = 0.01) -> bool:
    return abs(num(a) - num(b)) <= tol


def red_rows(path: Path, status_col: int) -> tuple[int, list[int], list[int], int]:
    """返回（整行标红数, 标红但非差异的行, 差异但未标红的行, 总行数）。"""
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    red_ok = 0
    false_red: list[int] = []
    missed_red: list[int] = []
    for row in range(2, ws.max_row + 1):
        status = str(ws.cell(row=row, column=status_col).value)
        fills = [str(ws.cell(row=row, column=col).fill.fgColor.rgb).upper()
                 for col in range(1, ws.max_column + 1)]
        all_red = all(color.endswith("FFCCCC") for color in fills)
        is_diff = "×" in status
        if all_red and is_diff:
            red_ok += 1
        if all_red and not is_diff:
            false_red.append(row)
        if is_diff and not all_red:
            missed_red.append(row)
    return red_ok, false_red, missed_red, ws.max_row - 1


def main() -> int:
    bank = pd.read_excel(DATA_DIR / "银行流水_模拟.xlsx")
    book = pd.read_excel(DATA_DIR / "企业日记账_模拟.xlsx")
    manifest = pd.read_excel(DATA_DIR / "场景清单.xlsx")

    exp_rows = int(manifest["预期匹配行数"].sum() + manifest["预期银行单边行数"].sum()
                   + manifest["预期账套单边行数"].sum())
    exp_match = int(manifest["预期匹配行数"].sum())
    exp_left = int(manifest["预期银行单边行数"].sum())
    exp_right = int(manifest["预期账套单边行数"].sum())
    exp_match_amt = round(float(manifest["预期匹配金额"].sum()), 2)
    exp_left_amt = round(float(manifest["预期银行单边金额"].sum()), 2)
    exp_right_amt = round(float(manifest["预期账套单边金额"].sum()), 2)

    # ---------- 输入数据 ----------
    add("1.1", "银行流水行数", 22, len(bank), len(bank) == 22)
    add("1.2", "企业日记账行数", 22, len(book), len(book) == 22)
    add("1.3", "银行收/付款笔数", "13/9",
        f"{int(bank['收款金额'].notna().sum())}/{int(bank['付款金额'].notna().sum())}",
        int(bank["收款金额"].notna().sum()) == 13 and int(bank["付款金额"].notna().sum()) == 9)
    add("1.4", "账面贷/借方笔数", "13/9",
        f"{int(book['贷方金额'].notna().sum())}/{int(book['借方金额'].notna().sum())}",
        int(book["贷方金额"].notna().sum()) == 13 and int(book["借方金额"].notna().sum()) == 9)
    expected_types = {"完全匹配", "日期差异", "金额差异", "银行单边", "账套单边", "重复记录", "拆分", "合并"}
    actual_types = set(manifest["场景类型"])
    add("1.5", "边界场景覆盖", "8类", f"{len(actual_types)}类", actual_types == expected_types)
    add("1.6", "场景组数", 22, len(manifest), len(manifest) == 22)

    # ---------- 增强版输出 ----------
    if not ENHANCED_FILE.exists():
        add("2.0", "增强版输出文件存在", str(ENHANCED_FILE), "缺失", False)
        return finish()

    wb = openpyxl.load_workbook(ENHANCED_FILE)
    add("2.1", "输出 sheet 清单", "对账明细/汇总/人工判断清单/重复记录检查",
        "/".join(wb.sheetnames),
        wb.sheetnames == ["对账明细", "汇总", "人工判断清单", "重复记录检查"])

    detail = pd.read_excel(ENHANCED_FILE, sheet_name="对账明细")
    summary = pd.read_excel(ENHANCED_FILE, sheet_name="汇总")
    manual = pd.read_excel(ENHANCED_FILE, sheet_name="人工判断清单")
    dup = pd.read_excel(ENHANCED_FILE, sheet_name="重复记录检查")

    add("2.2", "对账明细行数", exp_rows, len(detail), len(detail) == exp_rows,
        "含重复记录展开行")
    matched = detail[detail["对账标记"] == "√匹配成功"]
    left = detail[detail["对账标记"] == "×银行流水存在，账面无记录"]
    right = detail[detail["对账标记"] == "×账面存在，银行流水无记录"]
    add("2.3", "匹配成功笔数", exp_match, len(matched), len(matched) == exp_match)
    add("2.4", "银行单边笔数", exp_left, len(left), len(left) == exp_left)
    add("2.5", "账套单边笔数", exp_right, len(right), len(right) == exp_right)
    add("2.6", "差异笔数合计", exp_left + exp_right, len(left) + len(right),
        len(left) + len(right) == exp_left + exp_right)
    add("2.7", "匹配金额合计", f"{exp_match_amt:,.2f}",
        f"{matched['发生额'].sum():,.2f}", eq_money(exp_match_amt, matched["发生额"].sum()))
    add("2.8", "银行单边金额合计", f"{exp_left_amt:,.2f}",
        f"{left['发生额'].sum():,.2f}", eq_money(exp_left_amt, left["发生额"].sum()))
    add("2.9", "账套单边金额合计", f"{exp_right_amt:,.2f}",
        f"{right['发生额'].sum():,.2f}", eq_money(exp_right_amt, right["发生额"].sum()))

    bank_ids_input = set(bank["流水号"])
    book_ids_input = set(book["凭证号"])
    bank_ids_detail = set(detail["银行流水号"].dropna())
    book_ids_detail = set(detail["凭证号"].dropna())
    add("2.10", "银行流水号可追溯", 22, len(bank_ids_detail),
        bank_ids_detail == bank_ids_input, "22笔全部出现在明细中")
    add("2.11", "凭证号可追溯", 22, len(book_ids_detail),
        book_ids_detail == book_ids_input, "22笔全部出现在明细中")

    red_ok, false_red, missed_red, total_rows = red_rows(ENHANCED_FILE, 9)
    add("2.12", "整行标红数", exp_left + exp_right, red_ok,
        red_ok == exp_left + exp_right and not false_red and not missed_red,
        f"误标红{len(false_red)}行，漏标红{len(missed_red)}行")

    # 汇总页与明细一致性
    summary_map = dict(zip(summary["项目"], summary["数值"]))
    add("2.13", "汇总-对账明细行数", exp_rows, summary_map.get("对账明细行数"),
        int(summary_map.get("对账明细行数", -1)) == exp_rows)
    add("2.14", "汇总-差异笔数", exp_left + exp_right, summary_map.get("差异笔数"),
        int(summary_map.get("差异笔数", -1)) == exp_left + exp_right)
    add("2.15", "汇总-匹配金额（去重口径）", 138430.50,
        summary_map.get("匹配金额合计（去重口径）"),
        eq_money(138430.50, summary_map.get("匹配金额合计（去重口径）", 0)))
    add("2.16", "汇总-银行收款合计", 271880.50, summary_map.get("银行收款合计"),
        eq_money(271880.50, summary_map.get("银行收款合计", 0)))
    add("2.17", "汇总-银行付款合计", 78310.00, summary_map.get("银行付款合计"),
        eq_money(78310.00, summary_map.get("银行付款合计", 0)))
    add("2.18", "汇总-账面贷方合计", 266980.50, summary_map.get("账面贷方合计"),
        eq_money(266980.50, summary_map.get("账面贷方合计", 0)))
    add("2.19", "汇总-账面借方合计", 84400.00, summary_map.get("账面借方合计"),
        eq_money(84400.00, summary_map.get("账面借方合计", 0)))

    # 人工判断清单
    type_counts = manual["类型"].value_counts().to_dict()
    add("2.20", "人工判断候选组数", 8, len(manual), len(manual) == 8)
    add("2.21", "拆分候选组数", 1, type_counts.get("拆分（1笔银行 → 多笔账面）", 0),
        type_counts.get("拆分（1笔银行 → 多笔账面）", 0) == 1)
    add("2.22", "合并候选组数", 1, type_counts.get("合并（多笔银行 → 1笔账面）", 0),
        type_counts.get("合并（多笔银行 → 1笔账面）", 0) == 1)
    add("2.23", "日期差异候选组数", 3, type_counts.get("日期差异（跨期）", 0),
        type_counts.get("日期差异（跨期）", 0) == 3)
    add("2.24", "金额差异候选组数", 3, type_counts.get("金额差异", 0),
        type_counts.get("金额差异", 0) == 3)

    split = manual[manual["类型"] == "拆分（1笔银行 → 多笔账面）"].iloc[0]
    split_ok = (split["银行流水号"] == "B2026-020"
                and set(str(split["凭证号"]).split(";")) == {"记-2026-020", "记-2026-021"}
                and eq_money(split["银行金额"], 60000) and eq_money(split["账面金额"], 60000))
    add("2.25", "拆分场景识别准确性", "B2026-020 ↔ 记-2026-020;记-2026-021",
        f"{split['银行流水号']} ↔ {split['凭证号']}", split_ok)

    merge = manual[manual["类型"] == "合并（多笔银行 → 1笔账面）"].iloc[0]
    merge_ok = (set(str(merge["银行流水号"]).split(";")) == {"B2026-021", "B2026-022"}
                and merge["凭证号"] == "记-2026-022"
                and eq_money(merge["银行金额"], 20000) and eq_money(merge["账面金额"], 20000))
    add("2.26", "合并场景识别准确性", "B2026-021;B2026-022 ↔ 记-2026-022",
        f"{merge['银行流水号']} ↔ {merge['凭证号']}", merge_ok)

    date_pairs = set(zip(
        manual[manual["类型"] == "日期差异（跨期）"]["银行流水号"],
        manual[manual["类型"] == "日期差异（跨期）"]["凭证号"],
    ))
    exp_date_pairs = set(zip(
        manifest[manifest["场景类型"] == "日期差异"]["银行流水号"],
        manifest[manifest["场景类型"] == "日期差异"]["凭证号"],
    ))
    add("2.27", "日期差异配对准确性", sorted(exp_date_pairs), sorted(date_pairs),
        date_pairs == exp_date_pairs)

    amount_pairs = set(zip(
        manual[manual["类型"] == "金额差异"]["银行流水号"],
        manual[manual["类型"] == "金额差异"]["凭证号"],
    ))
    exp_amount_pairs = set(zip(
        manifest[manifest["场景类型"] == "金额差异"]["银行流水号"],
        manifest[manifest["场景类型"] == "金额差异"]["凭证号"],
    ))
    add("2.28", "金额差异配对准确性", sorted(exp_amount_pairs), sorted(amount_pairs),
        amount_pairs == exp_amount_pairs)

    dup_ids = set()
    for value in dup["记录编号"]:
        dup_ids.update(str(value).split(";"))
    add("2.29", "重复记录组数", 2, len(dup), len(dup) == 2)
    add("2.30", "重复记录识别", "B2026-017;B2026-018;记-2026-018;记-2026-019",
        ";".join(sorted(dup_ids)),
        dup_ids == {"B2026-017", "B2026-018", "记-2026-018", "记-2026-019"})

    # 格式
    ws = wb["对账明细"]
    header_fill_ok = all(str(cell.fill.fgColor.rgb).upper().endswith("1F4E78") for cell in ws[1])
    add("2.31", "表头样式与冻结窗格", "表头深蓝、冻结A2",
        f"表头{'有' if header_fill_ok else '无'}填充、冻结{ws.freeze_panes}",
        header_fill_ok and ws.freeze_panes == "A2")
    add("2.32", "金额列数字格式", "#,##0.00", ws.cell(row=2, column=4).number_format,
        ws.cell(row=2, column=4).number_format == "#,##0.00")

    # ---------- 仓库原脚本基线 ----------
    if not BASELINE_FILE.exists():
        add("3.0", "原脚本输出文件存在", str(BASELINE_FILE), "缺失", False)
        return finish()

    base_detail = pd.read_excel(BASELINE_FILE)
    b_match = int((base_detail["对账标记"] == "√匹配成功").sum())
    b_left = int((base_detail["对账标记"] == "×银行流水存在，账面无记录").sum())
    b_right = int((base_detail["对账标记"] == "×账面存在，银行流水无记录").sum())
    b_red, b_false, b_missed, _ = red_rows(BASELINE_FILE, 3)
    nan_matched = int(base_detail[base_detail["对账标记"] == "√匹配成功"]["发生额"].isna().sum())

    add("3.1", "修复前基线可运行并生成输出", "生成xlsx", f"{len(base_detail)}行",
        BASELINE_FILE.exists())
    add("3.2", "修复前基线明细行数（对照预期34）", exp_rows, len(base_detail),
        len(base_detail) == exp_rows, "多出29行，属空值交叉匹配")
    add("3.3", "修复前基线匹配笔数（对照预期12）", exp_match, b_match,
        b_match == exp_match, "虚增19笔，均为发生额为NaN的假匹配")
    add("3.4", "修复前基线银行单边（对照预期11）", exp_left, b_left,
        b_left == exp_left, "虚增5笔")
    add("3.5", "修复前基线账套单边（对照预期11）", exp_right, b_right,
        b_right == exp_right, "虚增5笔")
    add("3.6", "修复前基线标红行数（对照预期22）", exp_left + exp_right, b_red,
        b_red == exp_left + exp_right, "标红规则本身正确，但基数被空值行放大")
    add("3.7", "修复前基线空值假匹配笔数", 0, nan_matched, nan_matched == 0,
        "NaN=NaN 被 merge 命中，属缺陷")
    add("3.8", "修复前基线差异行标红完整性", "无漏标/误标",
        f"误标{len(b_false)}行、漏标{len(b_missed)}行",
        not b_false and not b_missed)
    add("3.9", "修复前基线可追溯性", "保留流水号/凭证号", f"输出列{list(base_detail.columns)}",
        "流水号" in base_detail.columns and "凭证号" in base_detail.columns,
        "修复前仅输出日期、发生额、状态")

    # ---------- 修复后回归 ----------
    if not FIXED_FILE.exists() or not FIXED_CHECK.exists():
        add("4.0", "修复后输出文件存在", "明细与检查工作簿", "缺失", False)
        return finish()

    fixed_script = SCRIPTS_DIR / "reconcile_original_fixed.py"
    run_script = FIXED_DIR / "对账脚本_运行副本.py"

    def file_hash(path: Path) -> str:
        return hashlib.sha256(path.read_bytes()).hexdigest()

    add("4.0", "回归运行的是归档修复版原脚本", "SHA256 与 scripts/ 归档一致",
        "一致" if file_hash(fixed_script) == file_hash(run_script) else "不一致",
        file_hash(fixed_script) == file_hash(run_script))

    fixed_detail = pd.read_excel(FIXED_FILE)
    f_match = int((fixed_detail["对账标记"] == "√匹配成功").sum())
    f_left = int((fixed_detail["对账标记"] == "×银行流水存在，账面无记录").sum())
    f_right = int((fixed_detail["对账标记"] == "×账面存在，银行流水无记录").sum())
    f_red, f_false, f_missed, _ = red_rows(FIXED_MARKED, 9)
    f_fake = int(fixed_detail[fixed_detail["对账标记"] == "√匹配成功"]["发生额"].isna().sum())

    add("4.1", "修复后明细行数", exp_rows, len(fixed_detail), len(fixed_detail) == exp_rows)
    add("4.2", "修复后匹配笔数", exp_match, f_match, f_match == exp_match)
    add("4.3", "修复后银行单边笔数", exp_left, f_left, f_left == exp_left)
    add("4.4", "修复后账套单边笔数", exp_right, f_right, f_right == exp_right)
    add("4.5", "修复后差异笔数", exp_left + exp_right, f_left + f_right,
        f_left + f_right == exp_left + exp_right)
    add("4.6", "修复后假匹配数", 0, f_fake, f_fake == 0, "发生额为空的行不得参与匹配")
    add("4.7", "修复后整行标红数", exp_left + exp_right, f_red,
        f_red == exp_left + exp_right and not f_false and not f_missed,
        f"误标{len(f_false)}行、漏标{len(f_missed)}行")
    add("4.8", "修复后流水号/凭证号可追溯", "22/22",
        f"{len(set(fixed_detail['银行流水号'].dropna()))}/{len(set(fixed_detail['凭证号'].dropna()))}",
        set(fixed_detail["银行流水号"].dropna()) == bank_ids_input
        and set(fixed_detail["凭证号"].dropna()) == book_ids_input)
    add("4.9", "修复后匹配金额合计", f"{exp_match_amt:,.2f}",
        f"{fixed_detail.loc[fixed_detail['对账标记'] == '√匹配成功', '发生额'].sum():,.2f}",
        eq_money(exp_match_amt, fixed_detail.loc[fixed_detail['对账标记'] == '√匹配成功', '发生额'].sum()))
    add("4.10", "修复后差异金额合计", f"{exp_left_amt + exp_right_amt:,.2f}",
        f"{fixed_detail.loc[fixed_detail['对账标记'] != '√匹配成功', '发生额'].sum():,.2f}",
        eq_money(exp_left_amt + exp_right_amt,
                 fixed_detail.loc[fixed_detail["对账标记"] != "√匹配成功", "发生额"].sum()))

    fixed_dup = pd.read_excel(FIXED_CHECK, sheet_name="重复记录")
    fixed_manual = pd.read_excel(FIXED_CHECK, sheet_name="拆分合并")
    fixed_summary = pd.read_excel(FIXED_CHECK, sheet_name="汇总")
    fixed_summary_map = dict(zip(fixed_summary["项目"], fixed_summary["数值"]))
    add("4.11", "修复后重复记录组数", 2, len(fixed_dup), len(fixed_dup) == 2)
    add("4.12", "修复后拆分/合并候选组数", 2, len(fixed_manual), len(fixed_manual) == 2)
    split_ok = any(
        row["银行流水号"] == "B2026-020"
        and set(str(row["凭证号"]).split(";")) == {"记-2026-020", "记-2026-021"}
        for _, row in fixed_manual.iterrows()
    )
    merge_ok = any(
        set(str(row["银行流水号"]).split(";")) == {"B2026-021", "B2026-022"}
        and row["凭证号"] == "记-2026-022"
        for _, row in fixed_manual.iterrows()
    )
    add("4.13", "修复后拆分/合并配对准确性", "拆分组与合并组各1组",
        f"拆分={split_ok}，合并={merge_ok}", split_ok and merge_ok)
    add("4.14", "修复后汇总页披露", "假匹配0、重复2组、拆分合并2组",
        f"假匹配{fixed_summary_map.get('假匹配数（发生额为空）')}、"
        f"重复{fixed_summary_map.get('重复记录组数')}、"
        f"拆分合并{fixed_summary_map.get('拆分/合并候选组数')}",
        int(fixed_summary_map.get("假匹配数（发生额为空）", -1)) == 0
        and int(fixed_summary_map.get("重复记录组数", -1)) == 2
        and int(fixed_summary_map.get("拆分/合并候选组数", -1)) == 2)
    add("4.15", "修复后检查工作簿结构", "汇总/重复记录/拆分合并",
        "/".join(pd.ExcelFile(FIXED_CHECK).sheet_names),
        pd.ExcelFile(FIXED_CHECK).sheet_names == ["汇总", "重复记录", "拆分合并"])

    # ---------- 模拟数据可复现性 ----------
    sys.path.insert(0, str(SCRIPTS_DIR))
    import generate_module1_data as gen

    def content_sig(df: pd.DataFrame) -> str:
        view = df.copy()
        for col in view.columns:
            if pd.api.types.is_datetime64_any_dtype(view[col]):
                view[col] = pd.to_datetime(view[col]).dt.strftime("%Y-%m-%d")
            elif pd.api.types.is_numeric_dtype(view[col]):
                view[col] = view[col].map(lambda v: "" if pd.isna(v) else f"{float(v):.2f}")
            else:
                view[col] = view[col].astype("string").fillna("")
        return hashlib.sha256(view.to_csv(index=False).encode("utf-8")).hexdigest()

    regen_bank, regen_book, regen_manifest = gen.build_records()
    pairs = [
        ("银行流水", regen_bank, bank),
        ("企业日记账", regen_book, book),
        ("场景清单", regen_manifest, manifest),
    ]
    for idx, (name, regen_df, file_df) in enumerate(pairs, start=1):
        sig_regen = content_sig(regen_df)
        sig_file = content_sig(file_df)
        add(f"5.{idx}", f"随机种子可复现-{name}", sig_regen[:12],
            sig_file[:12], sig_regen == sig_file,
            "调用 generate_module1_data.build_records() 重算，与 data/ 中 xlsx 内容比对")
    add("5.4", "生成脚本随机种子", 20260115, gen.SEED, gen.SEED == 20260115)

    # ---------- 修复前后对比结论 ----------
    compare_json = OUT_DIR / "修复前后对比.json"
    if compare_json.exists():
        payload = json.loads(compare_json.read_text(encoding="utf-8"))
        add("6.1", "修复前后对比结论", True, payload.get("修复后是否全部符合预期"),
            payload.get("修复后是否全部符合预期") is True)
        before = payload["同套模拟数据"]["修复前"]
        after = payload["同套模拟数据"]["修复后"]
        add("6.2", "假匹配 修复前→修复后", "19→0",
            f"{before['假匹配数']}→{after['假匹配数']}",
            before["假匹配数"] == 19 and after["假匹配数"] == 0)
        add("6.3", "明细行数 修复前→修复后", "63→34",
            f"{before['明细行数']}→{after['明细行数']}",
            before["明细行数"] == 63 and after["明细行数"] == 34)
        add("6.4", "真实匹配 修复前→修复后", "31(含19假)→12",
            f"{before['匹配笔数']}→{after['匹配笔数']}",
            before["匹配笔数"] == 31 and after["匹配笔数"] == 12)
    else:
        add("6.1", "修复前后对比 JSON 存在", str(compare_json), "缺失", False)

    return finish()


def finish() -> int:
    failed = [c for c in checks if c["结果"] == "不通过"]
    # 修复前缺陷项（3.x）为“已复现的历史缺陷”，不计入当前失败
    critical = [c for c in failed if not c["编号"].startswith("3.")]
    result = {
        "生成时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "Python": sys.version.split()[0],
        "平台": platform.platform(),
        "pandas": pd.__version__,
        "openpyxl": openpyxl.__version__,
        "工作目录": str(CASE_DIR),
        "校验项总数": len(checks),
        "通过": sum(1 for c in checks if c["结果"] == "通过"),
        "不通过": len(failed),
        "其中修复前缺陷项": len([c for c in failed if c["编号"].startswith("3.")]),
        "校验明细": checks,
    }
    out = OUT_DIR / "校验结果.json"
    out.write_text(json.dumps(result, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    print(f"\n合计 {len(checks)} 项：通过 {result['通过']}，不通过 {len(failed)}"
          f"（其中修复前历史缺陷 {result['其中修复前缺陷项']}）")
    print(f"结果已写入：{out}")
    return 0 if not critical else 1


if __name__ == "__main__":
    raise SystemExit(main())
