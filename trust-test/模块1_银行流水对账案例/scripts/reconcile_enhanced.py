# -*- coding: utf-8 -*-
"""模块1：增强版银行流水与企业日记账对账（保留原脚本逻辑，修复空值交叉匹配）。

相对仓库原脚本的改动：
1. 先剔除“非本方向”的空值记录，避免 NaN 参与 merge 造成笛卡尔积（原脚本的核心缺陷）；
2. 保留流水号 / 凭证号，差异可追溯到原始记录；
3. 增加重复记录检查、日期差异 / 金额差异 / 拆分 / 合并的人工判断候选；
4. 输出汇总与数据校验页，差异行仍按原脚本规则整行标红。

输入：data/银行流水_模拟.xlsx、data/企业日记账_模拟.xlsx
输出：outputs/对账结果_增强版_带差异标记.xlsx
"""
from __future__ import annotations

from datetime import date
from itertools import combinations
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

CASE_DIR = Path(__file__).resolve().parents[1]
DATA_DIR = CASE_DIR / "data"
OUT_DIR = CASE_DIR / "outputs"
OUT_DIR.mkdir(exist_ok=True)

BANK_FILE = DATA_DIR / "银行流水_模拟.xlsx"
BOOK_FILE = DATA_DIR / "企业日记账_模拟.xlsx"
OUT_FILE = OUT_DIR / "对账结果_增强版_带差异标记.xlsx"

STATUS_MAP = {
    "both": "√匹配成功",
    "left_only": "×银行流水存在，账面无记录",
    "right_only": "×账面存在，银行流水无记录",
}


def load_data() -> tuple[pd.DataFrame, pd.DataFrame]:
    bank = pd.read_excel(BANK_FILE)
    book = pd.read_excel(BOOK_FILE)
    needed_bank = {"流水号", "交易时间", "收款金额", "付款金额", "摘要"}
    needed_book = {"凭证号", "日期", "借方金额", "贷方金额", "摘要"}
    missing = (needed_bank - set(bank.columns)) | (needed_book - set(book.columns))
    if missing:
        raise ValueError(f"输入文件缺少字段：{sorted(missing)}")

    bank["交易日期"] = pd.to_datetime(bank["交易时间"]).dt.date
    book["交易日期"] = pd.to_datetime(book["日期"]).dt.date
    bank["收款金额"] = pd.to_numeric(bank["收款金额"], errors="coerce").round(2)
    bank["付款金额"] = pd.to_numeric(bank["付款金额"], errors="coerce").round(2)
    book["贷方金额"] = pd.to_numeric(book["贷方金额"], errors="coerce").round(2)
    book["借方金额"] = pd.to_numeric(book["借方金额"], errors="coerce").round(2)

    invalid_bank = bank[bank["收款金额"].isna() & bank["付款金额"].isna()]
    invalid_book = book[book["贷方金额"].isna() & book["借方金额"].isna()]
    if len(invalid_bank) or len(invalid_book):
        print(f"警告：银行流水空金额 {len(invalid_bank)} 行、日记账空金额 {len(invalid_book)} 行已剔除")
        bank = bank.drop(invalid_bank.index)
        book = book.drop(invalid_book.index)
    return bank, book


def build_side_frames(bank: pd.DataFrame, book: pd.DataFrame):
    bank_in = bank.loc[bank["收款金额"].notna(), ["流水号", "交易日期", "收款金额", "摘要"]].copy()
    bank_in = bank_in.rename(columns={"收款金额": "发生额", "摘要": "银行摘要"})
    bank_in["方向"] = "收款/贷方"

    bank_out = bank.loc[bank["付款金额"].notna(), ["流水号", "交易日期", "付款金额", "摘要"]].copy()
    bank_out = bank_out.rename(columns={"付款金额": "发生额", "摘要": "银行摘要"})
    bank_out["方向"] = "付款/借方"

    book_credit = book.loc[book["贷方金额"].notna(), ["凭证号", "交易日期", "贷方金额", "摘要"]].copy()
    book_credit = book_credit.rename(columns={"贷方金额": "发生额", "摘要": "账面摘要"})
    book_credit["方向"] = "收款/贷方"

    book_debit = book.loc[book["借方金额"].notna(), ["凭证号", "交易日期", "借方金额", "摘要"]].copy()
    book_debit = book_debit.rename(columns={"借方金额": "发生额", "摘要": "账面摘要"})
    book_debit["方向"] = "付款/借方"

    return bank_in, bank_out, book_credit, book_debit


def merge_side(bank_side: pd.DataFrame, book_side: pd.DataFrame) -> pd.DataFrame:
    merged = pd.merge(
        bank_side, book_side,
        on=["交易日期", "方向", "发生额"],
        how="outer",
        indicator="对账标记",
    )
    merged["对账标记"] = merged["对账标记"].map(STATUS_MAP)
    return merged


def mark_duplicates(bank_side: pd.DataFrame, book_side: pd.DataFrame) -> tuple[dict[str, int], dict[str, int], pd.DataFrame]:
    bank_counts = bank_side.groupby(["交易日期", "方向", "发生额"]).size()
    book_counts = book_side.groupby(["交易日期", "方向", "发生额"]).size()

    bank_dup: dict[str, int] = {}
    for (bdate, direction, amount), count in bank_counts.items():
        if count > 1:
            ids = bank_side.loc[
                (bank_side["交易日期"] == bdate) &
                (bank_side["方向"] == direction) &
                (bank_side["发生额"] == amount), "流水号"
            ].tolist()
            for bid in ids:
                bank_dup[bid] = int(count)

    book_dup: dict[str, int] = {}
    for (bdate, direction, amount), count in book_counts.items():
        if count > 1:
            ids = book_side.loc[
                (book_side["交易日期"] == bdate) &
                (book_side["方向"] == direction) &
                (book_side["发生额"] == amount), "凭证号"
            ].tolist()
            for kid in ids:
                book_dup[kid] = int(count)

    rows = []
    for (bdate, direction, amount), count in bank_counts.items():
        if count > 1:
            ids = bank_side.loc[
                (bank_side["交易日期"] == bdate) &
                (bank_side["方向"] == direction) &
                (bank_side["发生额"] == amount), "流水号"
            ].tolist()
            rows.append({"重复位置": "银行流水", "方向": direction, "交易日期": bdate,
                         "发生额": amount, "重复笔数": int(count), "记录编号": ";".join(ids),
                         "说明": "同一日期、同一方向、同一金额出现多笔"})
    for (bdate, direction, amount), count in book_counts.items():
        if count > 1:
            ids = book_side.loc[
                (book_side["交易日期"] == bdate) &
                (book_side["方向"] == direction) &
                (book_side["发生额"] == amount), "凭证号"
            ].tolist()
            rows.append({"重复位置": "企业日记账", "方向": direction, "交易日期": bdate,
                         "发生额": amount, "重复笔数": int(count), "记录编号": ";".join(ids),
                         "说明": "同一日期、同一方向、同一金额出现多笔"})
    return bank_dup, book_dup, pd.DataFrame(rows)


def find_manual_candidates(bank_side: pd.DataFrame, book_side: pd.DataFrame,
                           bank_dup: dict[str, int], book_dup: dict[str, int]):
    """在未匹配记录中识别人工判断候选：拆分、合并、日期差异、金额差异。"""
    candidates: list[dict] = []
    used_bank: set[str] = set()
    used_book: set[str] = set()
    hints: dict[tuple[str, str], list[str]] = {}

    def add_hint(table: str, rid: str, text: str) -> None:
        hints.setdefault((table, rid), []).append(text)

    for direction in ["收款/贷方", "付款/借方"]:
        # 未匹配记录 = 该“日期+方向+金额”在对手方不存在
        book_keys = set(zip(book_side["交易日期"], book_side["方向"], book_side["发生额"]))
        bank_un = bank_side.loc[
            (bank_side["方向"] == direction) &
            (~pd.Series(list(zip(bank_side["交易日期"], bank_side["方向"], bank_side["发生额"])),
                        index=bank_side.index).isin(book_keys))
        ].copy()
        bank_keys = set(zip(bank_side["交易日期"], bank_side["方向"], bank_side["发生额"]))
        book_un = book_side.loc[
            (book_side["方向"] == direction) &
            (~pd.Series(list(zip(book_side["交易日期"], book_side["方向"], book_side["发生额"])),
                        index=book_side.index).isin(bank_keys))
        ].copy()

        # 拆分：1 笔银行 == 2~3 笔账面（同日期、同方向）
        for _, bank_row in bank_un.iterrows():
            if bank_row["流水号"] in used_bank:
                continue
            same_day = book_un[(book_un["交易日期"] == bank_row["交易日期"]) &
                               (book_un["发生额"] < bank_row["发生额"])]
            if len(same_day) < 2:
                continue
            found = None
            for size in (2, 3):
                for idx in combinations(same_day.index, size):
                    if round(same_day.loc[list(idx), "发生额"].sum(), 2) == round(bank_row["发生额"], 2):
                        found = list(idx)
                        break
                if found:
                    break
            if found:
                book_ids = same_day.loc[found, "凭证号"].tolist()
                for kid in book_ids:
                    used_book.add(kid)
                used_bank.add(bank_row["流水号"])
                candidates.append({
                    "类型": "拆分（1笔银行 → 多笔账面）", "方向": direction,
                    "日期": bank_row["交易日期"], "银行流水号": bank_row["流水号"],
                    "凭证号": ";".join(book_ids), "银行金额": bank_row["发生额"],
                    "账面金额": round(same_day.loc[found, "发生额"].sum(), 2),
                    "判断依据": "银行单笔金额等于账面多笔金额之和",
                    "建议处理": "核对拆分凭证后按组勾稽，不按单笔匹配",
                })
                add_hint("bank", bank_row["流水号"], "拆分候选")
                for kid in book_ids:
                    add_hint("book", kid, "拆分候选")

        # 合并：1 笔账面 == 2~3 笔银行（同日期、同方向）
        for _, book_row in book_un.iterrows():
            if book_row["凭证号"] in used_book:
                continue
            same_day = bank_un[(bank_un["交易日期"] == book_row["交易日期"]) &
                               (bank_un["发生额"] < book_row["发生额"]) &
                               (~bank_un["流水号"].isin(used_bank))]
            if len(same_day) < 2:
                continue
            found = None
            for size in (2, 3):
                for idx in combinations(same_day.index, size):
                    if round(same_day.loc[list(idx), "发生额"].sum(), 2) == round(book_row["发生额"], 2):
                        found = list(idx)
                        break
                if found:
                    break
            if found:
                bank_ids = same_day.loc[found, "流水号"].tolist()
                for bid in bank_ids:
                    used_bank.add(bid)
                used_book.add(book_row["凭证号"])
                candidates.append({
                    "类型": "合并（多笔银行 → 1笔账面）", "方向": direction,
                    "日期": book_row["交易日期"], "银行流水号": ";".join(bank_ids),
                    "凭证号": book_row["凭证号"], "银行金额": round(same_day.loc[found, "发生额"].sum(), 2),
                    "账面金额": book_row["发生额"],
                    "判断依据": "银行多笔金额之和等于账面单笔金额",
                    "建议处理": "核对合并凭证后按组勾稽，不按单笔匹配",
                })
                for bid in bank_ids:
                    add_hint("bank", bid, "合并候选")
                add_hint("book", book_row["凭证号"], "合并候选")

    # 日期差异：同方向、同金额、日期不同（≤45天），优先配对未被拆分/合并占用的记录
    for direction in ["收款/贷方", "付款/借方"]:
        bank_pool = bank_side[bank_side["方向"] == direction].copy()
        book_pool = book_side[book_side["方向"] == direction].copy()
        bank_keys = set(zip(bank_side["交易日期"], bank_side["方向"], bank_side["发生额"]))
        book_keys = set(zip(book_side["交易日期"], book_side["方向"], book_side["发生额"]))
        bank_un = bank_pool.loc[[
            (r["交易日期"], r["方向"], r["发生额"]) not in book_keys
            for _, r in bank_pool.iterrows()
        ]].copy()
        book_un = book_pool.loc[[
            (r["交易日期"], r["方向"], r["发生额"]) not in bank_keys
            for _, r in book_pool.iterrows()
        ]].copy()
        for _, bank_row in bank_un.iterrows():
            if bank_row["流水号"] in used_bank:
                continue
            for idx, book_row in book_un.iterrows():
                if book_row["凭证号"] in used_book:
                    continue
                if abs((bank_row["交易日期"] - book_row["交易日期"]).days) > 45:
                    continue
                if abs(bank_row["交易日期"] - book_row["交易日期"]).days == 0:
                    continue
                if round(bank_row["发生额"], 2) != round(book_row["发生额"], 2):
                    continue
                used_bank.add(bank_row["流水号"])
                used_book.add(book_row["凭证号"])
                candidates.append({
                    "类型": "日期差异（跨期）", "方向": direction,
                    "日期": f"{bank_row['交易日期']} / {book_row['交易日期']}",
                    "银行流水号": bank_row["流水号"], "凭证号": book_row["凭证号"],
                    "银行金额": bank_row["发生额"], "账面金额": book_row["发生额"],
                    "判断依据": f"金额一致，日期相差{(book_row['交易日期'] - bank_row['交易日期']).days}天",
                    "建议处理": "确认跨期入账期间，按同一笔业务勾稽",
                })
                add_hint("bank", bank_row["流水号"], "日期差异候选")
                add_hint("book", book_row["凭证号"], "日期差异候选")
                break

    # 金额差异：同方向、同日期、金额不同但差异率≤20%
    for direction in ["收款/贷方", "付款/借方"]:
        bank_pool = bank_side[bank_side["方向"] == direction].copy()
        book_pool = book_side[book_side["方向"] == direction].copy()
        bank_keys = set(zip(bank_side["交易日期"], bank_side["方向"], bank_side["发生额"]))
        book_keys = set(zip(book_side["交易日期"], book_side["方向"], book_side["发生额"]))
        bank_un = bank_pool.loc[[
            (r["交易日期"], r["方向"], r["发生额"]) not in book_keys
            for _, r in bank_pool.iterrows()
        ]].copy()
        book_un = book_pool.loc[[
            (r["交易日期"], r["方向"], r["发生额"]) not in bank_keys
            for _, r in book_pool.iterrows()
        ]].copy()
        for _, bank_row in bank_un.iterrows():
            if bank_row["流水号"] in used_bank:
                continue
            for idx, book_row in book_un.iterrows():
                if book_row["凭证号"] in used_book:
                    continue
                if bank_row["交易日期"] != book_row["交易日期"]:
                    continue
                diff = abs(bank_row["发生额"] - book_row["发生额"])
                base = max(abs(bank_row["发生额"]), abs(book_row["发生额"]))
                if base == 0 or diff / base > 0.20:
                    continue
                used_bank.add(bank_row["流水号"])
                used_book.add(book_row["凭证号"])
                candidates.append({
                    "类型": "金额差异", "方向": direction, "日期": bank_row["交易日期"],
                    "银行流水号": bank_row["流水号"], "凭证号": book_row["凭证号"],
                    "银行金额": bank_row["发生额"], "账面金额": book_row["发生额"],
                    "判断依据": f"同日同方向，金额相差{diff:,.2f}元（{diff / base:.2%}）",
                    "建议处理": "核对手续费、代垫款或记账金额，确认后调整",
                })
                add_hint("bank", bank_row["流水号"], "金额差异候选")
                add_hint("book", book_row["凭证号"], "金额差异候选")
                break

    return pd.DataFrame(candidates), hints


def build_detail(bank_in, bank_out, book_credit, book_debit, bank_dup, book_dup, hints) -> pd.DataFrame:
    merged = pd.concat([
        merge_side(bank_in, book_credit),
        merge_side(bank_out, book_debit),
    ], ignore_index=True)

    def dup_text(row) -> str:
        notes = []
        if isinstance(row.get("流水号"), str) and row["流水号"] in bank_dup:
            notes.append(f"银行侧重复{bank_dup[row['流水号']]}条")
        if isinstance(row.get("凭证号"), str) and row["凭证号"] in book_dup:
            notes.append(f"账套侧重复{book_dup[row['凭证号']]}条")
        return "；".join(notes)

    def hint_text(row) -> str:
        notes = []
        if isinstance(row.get("流水号"), str):
            notes.extend(hints.get(("bank", row["流水号"]), []))
        if isinstance(row.get("凭证号"), str):
            notes.extend(hints.get(("book", row["凭证号"]), []))
        return "；".join(dict.fromkeys(notes))

    merged["重复提示"] = merged.apply(dup_text, axis=1)
    merged["人工判断提示"] = merged.apply(hint_text, axis=1)
    merged = merged.sort_values(["交易日期", "方向", "发生额", "对账标记"],
                                na_position="last").reset_index(drop=True)
    merged = merged.rename(columns={"流水号": "银行流水号"})
    merged.insert(0, "序号", range(1, len(merged) + 1))
    merged = merged[["序号", "交易日期", "方向", "发生额", "银行流水号", "银行摘要",
                     "凭证号", "账面摘要", "对账标记", "重复提示", "人工判断提示"]]
    return merged


def build_summary(detail: pd.DataFrame, bank: pd.DataFrame, book: pd.DataFrame,
                  manual: pd.DataFrame, dup: pd.DataFrame) -> pd.DataFrame:
    matched = detail[detail["对账标记"] == "√匹配成功"]
    left = detail[detail["对账标记"] == "×银行流水存在，账面无记录"]
    right = detail[detail["对账标记"] == "×账面存在，银行流水无记录"]

    # 去重口径：同一 日期+方向+金额 只计一次
    unique_matched = matched.drop_duplicates(subset=["交易日期", "方向", "发生额"])
    bank_receipt = bank["收款金额"].sum()
    bank_payment = bank["付款金额"].sum()
    book_credit = book["贷方金额"].sum()
    book_debit = book["借方金额"].sum()

    rows = [
        ("输入-银行流水笔数", len(bank), "data/银行流水_模拟.xlsx"),
        ("输入-企业日记账笔数", len(book), "data/企业日记账_模拟.xlsx"),
        ("对账明细行数", len(detail), "含重复记录产生的展开行"),
        ("匹配成功笔数（明细口径）", len(matched), "√匹配成功 行数"),
        ("差异笔数", len(left) + len(right), "×行数合计"),
        ("其中：银行单边笔数", len(left), "银行有、账面无"),
        ("其中：账套单边笔数", len(right), "账面有、银行无"),
        ("匹配金额合计（明细口径）", round(matched["发生额"].sum(), 2), "重复记录会重复计入"),
        ("匹配金额合计（去重口径）", round(unique_matched["发生额"].sum(), 2), "按日期+方向+金额去重"),
        ("银行单边金额合计", round(left["发生额"].sum(), 2), "差异金额"),
        ("账套单边金额合计", round(right["发生额"].sum(), 2), "差异金额"),
        ("银行收款合计", round(bank_receipt, 2), "贷方发生额"),
        ("银行付款合计", round(bank_payment, 2), "借方发生额"),
        ("账面贷方合计", round(book_credit, 2), "收款对应"),
        ("账面借方合计", round(book_debit, 2), "付款对应"),
        ("收方向差额（银行-账面）", round(bank_receipt - book_credit, 2), "负数表示账面无对应到账/少记"),
        ("付方向差额（银行-账面）", round(bank_payment - book_debit, 2), "正数表示银行多付/账面少记"),
        ("重复记录组数", len(dup), "同一侧同日同方向同金额出现多笔"),
        ("人工判断候选组数", len(manual), "拆分/合并/日期差异/金额差异"),
    ]
    return pd.DataFrame(rows, columns=["项目", "数值", "说明"])


def style_workbook(path: Path, detail_rows: int) -> None:
    wb = load_workbook(path)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    red_fill = PatternFill("solid", fgColor="FFCCCC")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for ws in wb.worksheets:
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions if ws.max_row > 1 else None

    ws = wb["对账明细"]
    widths = {"A": 7, "B": 12, "C": 11, "D": 14, "E": 14, "F": 20,
              "G": 14, "H": 20, "I": 30, "J": 18, "K": 18}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    status_col = 9
    for row in range(2, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            ws.cell(row=row, column=col).border = border
        ws.cell(row=row, column=2).number_format = "yyyy-mm-dd"
        ws.cell(row=row, column=4).number_format = "#,##0.00"
        status = str(ws.cell(row=row, column=status_col).value)
        if "×" in status:
            for col in range(1, ws.max_column + 1):
                ws.cell(row=row, column=col).fill = red_fill

    ws = wb["汇总"]
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 42
    for row in range(2, ws.max_row + 1):
        value = ws.cell(row=row, column=2).value
        fmt = "#,##0" if isinstance(value, int) or float(value).is_integer() else "#,##0.00"
        ws.cell(row=row, column=2).number_format = fmt

    ws = wb["人工判断清单"]
    for col, width in {"A": 26, "B": 11, "C": 22, "D": 16, "E": 18,
                       "F": 14, "G": 14, "H": 36, "I": 34}.items():
        ws.column_dimensions[col].width = width
    for row in range(2, ws.max_row + 1):
        ws.cell(row=row, column=3).number_format = "yyyy-mm-dd"
        ws.cell(row=row, column=6).number_format = "#,##0.00"
        ws.cell(row=row, column=7).number_format = "#,##0.00"

    ws = wb["重复记录检查"]
    for col, width in {"A": 14, "B": 12, "C": 12, "D": 14, "E": 10, "F": 30, "G": 38}.items():
        ws.column_dimensions[col].width = width
    for row in range(2, ws.max_row + 1):
        ws.cell(row=row, column=4).number_format = "#,##0.00"

    wb.save(path)


def main() -> None:
    bank, book = load_data()
    bank_in, bank_out, book_credit, book_debit = build_side_frames(bank, book)
    bank_dup, book_dup, dup_df = mark_duplicates(
        pd.concat([bank_in, bank_out], ignore_index=True),
        pd.concat([book_credit, book_debit], ignore_index=True),
    )
    manual_df, hints = find_manual_candidates(
        pd.concat([bank_in, bank_out], ignore_index=True),
        pd.concat([book_credit, book_debit], ignore_index=True),
        bank_dup, book_dup,
    )
    detail = build_detail(bank_in, bank_out, book_credit, book_debit, bank_dup, book_dup, hints)
    summary = build_summary(detail, bank, book, manual_df, dup_df)

    with pd.ExcelWriter(OUT_FILE, engine="openpyxl") as writer:
        detail.to_excel(writer, sheet_name="对账明细", index=False)
        summary.to_excel(writer, sheet_name="汇总", index=False)
        manual_df.to_excel(writer, sheet_name="人工判断清单", index=False)
        dup_df.to_excel(writer, sheet_name="重复记录检查", index=False)

    style_workbook(OUT_FILE, len(detail))

    print(f"√ 增强版对账完成：{OUT_FILE}")
    print(f"明细 {len(detail)} 行 | 匹配 {len(detail[detail['对账标记'] == '√匹配成功'])} 行 | "
          f"差异 {len(detail[detail['对账标记'] != '√匹配成功'])} 行")
    print(f"人工判断候选 {len(manual_df)} 组 | 重复记录 {len(dup_df)} 组")
    print(summary.to_string(index=False))


if __name__ == "__main__":
    main()
