# -*- coding: utf-8 -*-
"""银行流水与企业日记账自动对账（差异标记）——修复版

相对修复前版本的关键改动：
1. 修复 NaN 交叉匹配：收款/付款、贷方/借方分别过滤“本方向金额非空”的记录后再 merge，
   避免 pandas 将空值当作相同键，产生笛卡尔积和假匹配；
2. 保留流水号/凭证号（输入缺失时按行号生成 B001/J001 并提示），差异可追溯到原始记录；
3. 增加重复记录检查（同日期、同方向、同金额多笔）；
4. 增加拆分/合并检查：1 笔银行对多笔账面、多笔银行对 1 笔账面，输出人工判断清单；
5. 增加汇总页，披露对账行数、匹配/差异/单边笔数、假匹配数、重复与拆分合并组数。
"""
from __future__ import annotations

from itertools import combinations
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BANK_FILE = "data/银行流水.xlsx"
BOOK_FILE = "data/企业日记账.xlsx"
OUT_DIR = Path("输出结果")
RAW_FILE = OUT_DIR / "对账结果_原始表.xlsx"
MARKED_FILE = OUT_DIR / "对账结果_带差异标记.xlsx"
CHECK_FILE = OUT_DIR / "对账检查_重复与拆分合并.xlsx"

STATUS_MAP = {
    "both": "√匹配成功",
    "left_only": "×银行流水存在，账面无记录",
    "right_only": "×账面存在，银行流水无记录",
}
DETAIL_COLUMNS = ["序号", "交易日期", "方向", "发生额", "银行流水号", "银行摘要",
                  "凭证号", "账面摘要", "对账标记", "重复提示", "拆分合并提示"]
DUP_COLUMNS = ["重复位置", "方向", "交易日期", "发生额", "重复笔数", "记录编号", "说明"]
MANUAL_COLUMNS = ["类型", "方向", "交易日期", "银行流水号", "凭证号",
                  "银行金额", "账面金额", "判断依据"]


def to_amount(series: pd.Series) -> pd.Series:
    cleaned = (series.astype("string")
               .str.replace(",", "", regex=False)
               .str.replace("，", "", regex=False)
               .str.strip())
    return pd.to_numeric(cleaned, errors="coerce").round(2)


def ensure_id(df: pd.DataFrame, column: str, prefix: str) -> bool:
    """确保业务主键存在；缺失时按行号生成，返回是否使用了兜底编号。"""
    fallback = pd.Series([f"{prefix}{i:03d}" for i in range(1, len(df) + 1)], index=df.index)
    if column not in df.columns:
        df[column] = fallback
        return True
    ids = df[column].astype("string").str.strip()
    missing = ids.isna() | (ids == "")
    df[column] = ids.where(~missing, fallback)
    return bool(missing.any())


def read_inputs() -> tuple[pd.DataFrame, pd.DataFrame, int]:
    df_bank = pd.read_excel(BANK_FILE)
    df_book = pd.read_excel(BOOK_FILE)

    required_bank = {"交易时间", "收款金额", "付款金额"}
    required_book = {"日期", "借方金额", "贷方金额"}
    missing = (required_bank - set(df_bank.columns)) | (required_book - set(df_book.columns))
    if missing:
        raise ValueError(f"输入文件缺少必需字段：{sorted(missing)}")

    bank_id_generated = ensure_id(df_bank, "流水号", "B")
    book_id_generated = ensure_id(df_book, "凭证号", "J")
    if bank_id_generated or book_id_generated:
        print("提示：输入缺少流水号/凭证号，已按行号生成兜底编号，建议业务底稿补充原始主键")

    for df in (df_bank, df_book):
        if "摘要" not in df.columns:
            df["摘要"] = ""

    df_bank["交易日期"] = pd.to_datetime(df_bank["交易时间"], errors="coerce").dt.date
    df_book["交易日期"] = pd.to_datetime(df_book["日期"], errors="coerce").dt.date
    df_bank["收款金额"] = to_amount(df_bank["收款金额"])
    df_bank["付款金额"] = to_amount(df_bank["付款金额"])
    df_book["贷方金额"] = to_amount(df_book["贷方金额"])
    df_book["借方金额"] = to_amount(df_book["借方金额"])

    invalid_bank = int((df_bank["交易日期"].isna()
                        | (df_bank["收款金额"].isna() & df_bank["付款金额"].isna())).sum())
    invalid_book = int((df_book["交易日期"].isna()
                        | (df_book["贷方金额"].isna() & df_book["借方金额"].isna())).sum())
    return df_bank, df_book, invalid_bank + invalid_book


def build_side(df: pd.DataFrame, amount_col: str, direction: str,
               id_col: str, id_out: str, summary_out: str) -> pd.DataFrame:
    """只保留本方向金额非空且日期有效的记录，空值不参与匹配。"""
    valid = df[df[amount_col].notna() & df["交易日期"].notna()].copy()
    subset = valid[["交易日期", id_col, "摘要", amount_col]].rename(
        columns={id_col: id_out, "摘要": summary_out, amount_col: "发生额"})
    subset["方向"] = direction
    return subset


def merge_side(bank_side: pd.DataFrame, book_side: pd.DataFrame) -> pd.DataFrame:
    return pd.merge(
        bank_side, book_side,
        on=["交易日期", "方向", "发生额"],
        how="outer",
        indicator="对账标记",
    )


def build_duplicate_check(bank: pd.DataFrame, book: pd.DataFrame):
    rows: list[dict] = []
    bank_map: dict[str, int] = {}
    book_map: dict[str, int] = {}

    def collect(side: pd.DataFrame, id_col: str, position: str) -> dict[str, int]:
        result: dict[str, int] = {}
        grouped = side.groupby(["交易日期", "方向", "发生额"]).size()
        for (bdate, direction, amount), count in grouped.items():
            if count <= 1:
                continue
            ids = side.loc[
                (side["交易日期"] == bdate) &
                (side["方向"] == direction) &
                (side["发生额"] == amount), id_col
            ].astype(str).tolist()
            for rid in ids:
                result[rid] = int(count)
            rows.append({
                "重复位置": position, "方向": direction, "交易日期": bdate,
                "发生额": amount, "重复笔数": int(count),
                "记录编号": ";".join(ids),
                "说明": "同一日期、同一方向、同一金额出现多笔，需确认是否重复记账/重复推送",
            })
        return result

    bank_map = collect(bank, "银行流水号", "银行流水")
    book_map = collect(book, "凭证号", "企业日记账")
    detail = pd.DataFrame(rows, columns=DUP_COLUMNS)
    return bank_map, book_map, detail


def build_manual_check(bank: pd.DataFrame, book: pd.DataFrame):
    """拆分/合并检查：同日期、同方向，1 笔对多笔且金额合计相等。"""
    rows: list[dict] = []
    hints: dict[tuple[str, str], list[str]] = {}
    used_bank: set[str] = set()
    used_book: set[str] = set()
    bank_keys = set(zip(bank["交易日期"], bank["方向"], bank["发生额"]))
    book_keys = set(zip(book["交易日期"], book["方向"], book["发生额"]))

    def add_hint(table: str, rid: str, text: str) -> None:
        hints.setdefault((table, rid), []).append(text)

    for direction in ("收款/贷方", "付款/借方"):
        bank_un = bank[
            (bank["方向"] == direction) &
            (~pd.Series(list(zip(bank["交易日期"], bank["方向"], bank["发生额"])),
                        index=bank.index).isin(book_keys))
        ].copy()
        book_un = book[
            (book["方向"] == direction) &
            (~pd.Series(list(zip(book["交易日期"], book["方向"], book["发生额"])),
                        index=book.index).isin(bank_keys))
        ].copy()

        # 拆分：1 笔银行 == 2~3 笔账面
        for _, bank_row in bank_un.iterrows():
            bid = bank_row["银行流水号"]
            if bid in used_bank:
                continue
            candidates = book_un[
                (book_un["交易日期"] == bank_row["交易日期"]) &
                (book_un["发生额"] < bank_row["发生额"]) &
                (~book_un["凭证号"].isin(used_book))
            ]
            if len(candidates) < 2:
                continue
            found = None
            for size in (2, 3):
                for idx in combinations(candidates.index, size):
                    if round(float(candidates.loc[list(idx), "发生额"].sum()), 2) == round(float(bank_row["发生额"]), 2):
                        found = list(idx)
                        break
                if found:
                    break
            if not found:
                continue
            book_ids = candidates.loc[found, "凭证号"].astype(str).tolist()
            used_bank.add(bid)
            used_book.update(book_ids)
            rows.append({
                "类型": "拆分（1笔银行 → 多笔账面）",
                "方向": direction,
                "交易日期": bank_row["交易日期"],
                "银行流水号": bid,
                "凭证号": ";".join(book_ids),
                "银行金额": float(bank_row["发生额"]),
                "账面金额": round(float(candidates.loc[found, "发生额"].sum()), 2),
                "判断依据": "银行单笔金额等于账面多笔金额之和，需按组人工勾稽",
            })
            add_hint("bank", bid, "拆分候选")
            for kid in book_ids:
                add_hint("book", kid, "拆分候选")

        # 合并：1 笔账面 == 2~3 笔银行
        for _, book_row in book_un.iterrows():
            kid = book_row["凭证号"]
            if kid in used_book:
                continue
            candidates = bank_un[
                (bank_un["交易日期"] == book_row["交易日期"]) &
                (bank_un["发生额"] < book_row["发生额"]) &
                (~bank_un["银行流水号"].isin(used_bank))
            ]
            if len(candidates) < 2:
                continue
            found = None
            for size in (2, 3):
                for idx in combinations(candidates.index, size):
                    if round(float(candidates.loc[list(idx), "发生额"].sum()), 2) == round(float(book_row["发生额"]), 2):
                        found = list(idx)
                        break
                if found:
                    break
            if not found:
                continue
            bank_ids = candidates.loc[found, "银行流水号"].astype(str).tolist()
            used_book.add(kid)
            used_bank.update(bank_ids)
            rows.append({
                "类型": "合并（多笔银行 → 1笔账面）",
                "方向": direction,
                "交易日期": book_row["交易日期"],
                "银行流水号": ";".join(bank_ids),
                "凭证号": kid,
                "银行金额": round(float(candidates.loc[found, "发生额"].sum()), 2),
                "账面金额": float(book_row["发生额"]),
                "判断依据": "银行多笔金额之和等于账面单笔金额，需按组人工勾稽",
            })
            for bid in bank_ids:
                add_hint("bank", bid, "合并候选")
            add_hint("book", kid, "合并候选")

    return pd.DataFrame(rows, columns=MANUAL_COLUMNS), hints


def build_detail(bank_in, bank_out, book_credit, book_debit,
                 bank_dup: dict[str, int], book_dup: dict[str, int],
                 hints: dict[tuple[str, str], list[str]]) -> pd.DataFrame:
    detail = pd.concat([
        merge_side(bank_in, book_credit),
        merge_side(bank_out, book_debit),
    ], ignore_index=True)
    detail["对账标记"] = detail["对账标记"].map(STATUS_MAP)

    def duplicate_text(row) -> str:
        notes = []
        if isinstance(row.get("银行流水号"), str) and row["银行流水号"] in bank_dup:
            notes.append(f"银行侧重复{bank_dup[row['银行流水号']]}条")
        if isinstance(row.get("凭证号"), str) and row["凭证号"] in book_dup:
            notes.append(f"账套侧重复{book_dup[row['凭证号']]}条")
        return "；".join(notes)

    def manual_text(row) -> str:
        notes = []
        if isinstance(row.get("银行流水号"), str):
            notes.extend(hints.get(("bank", row["银行流水号"]), []))
        if isinstance(row.get("凭证号"), str):
            notes.extend(hints.get(("book", row["凭证号"]), []))
        return "；".join(dict.fromkeys(notes))

    detail["重复提示"] = detail.apply(duplicate_text, axis=1)
    detail["拆分合并提示"] = detail.apply(manual_text, axis=1)
    detail = detail.sort_values(["交易日期", "方向", "发生额", "对账标记"],
                                na_position="last").reset_index(drop=True)
    detail.insert(0, "序号", range(1, len(detail) + 1))
    return detail[DETAIL_COLUMNS]


def build_summary(detail: pd.DataFrame, bank: pd.DataFrame, book: pd.DataFrame,
                  invalid_rows: int, dup: pd.DataFrame, manual: pd.DataFrame) -> pd.DataFrame:
    matched = detail[detail["对账标记"] == "√匹配成功"]
    left = detail[detail["对账标记"] == "×银行流水存在，账面无记录"]
    right = detail[detail["对账标记"] == "×账面存在，银行流水无记录"]
    fake_match = int(matched["发生额"].isna().sum())
    rows = [
        ("输入-银行流水笔数", len(bank), "读取 data/银行流水.xlsx"),
        ("输入-企业日记账笔数", len(book), "读取 data/企业日记账.xlsx"),
        ("无效/空值记录数", invalid_rows, "日期无效或收付金额均为空，未参与匹配"),
        ("对账明细行数", len(detail), "含重复记录展开行"),
        ("匹配笔数", len(matched), "√匹配成功"),
        ("差异笔数", len(left) + len(right), "×行数合计"),
        ("其中：银行单边笔数", len(left), "银行有、账面无"),
        ("其中：账套单边笔数", len(right), "账面有、银行无"),
        ("假匹配数（发生额为空）", fake_match, "修复目标：必须为 0"),
        ("整行标红行数", len(left) + len(right), "差异行整行标红"),
        ("重复记录组数", len(dup), "同日期、同方向、同金额出现多笔"),
        ("拆分/合并候选组数", len(manual), "需人工按组勾稽"),
        ("匹配金额合计", round(float(matched["发生额"].sum()), 2), "重复记录会重复计入"),
        ("银行单边金额合计", round(float(left["发生额"].sum()), 2), "差异金额"),
        ("账套单边金额合计", round(float(right["发生额"].sum()), 2), "差异金额"),
        ("银行收款合计", round(float(bank["收款金额"].sum()), 2), "贷方发生额"),
        ("银行付款合计", round(float(bank["付款金额"].sum()), 2), "借方发生额"),
        ("账面贷方合计", round(float(book["贷方金额"].sum()), 2), "收款对应"),
        ("账面借方合计", round(float(book["借方金额"].sum()), 2), "付款对应"),
    ]
    return pd.DataFrame(rows, columns=["项目", "数值", "说明"])


def style_detail(path: Path, mark_red: bool) -> None:
    wb = load_workbook(path)
    ws = wb.active
    header_fill = PatternFill("solid", fgColor="1F4E78")
    red_fill = PatternFill("solid", fgColor="FFCCCC")
    headers = [cell.value for cell in ws[1]]
    status_col = headers.index("对账标记") + 1

    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    widths = {"A": 7, "B": 12, "C": 11, "D": 14, "E": 14, "F": 20,
              "G": 14, "H": 20, "I": 30, "J": 18, "K": 18}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    for row in range(2, ws.max_row + 1):
        ws.cell(row=row, column=2).number_format = "yyyy-mm-dd"
        ws.cell(row=row, column=4).number_format = "#,##0.00"
        if mark_red and "×" in str(ws.cell(row=row, column=status_col).value):
            for col in range(1, ws.max_column + 1):
                ws.cell(row=row, column=col).fill = red_fill

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(path)


def style_check(path: Path) -> None:
    wb = load_workbook(path)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for ws in wb.worksheets:
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.freeze_panes = "A2"
        if ws.max_row > 1:
            ws.auto_filter.ref = ws.dimensions

    ws = wb["汇总"]
    for col, width in {"A": 30, "B": 16, "C": 48}.items():
        ws.column_dimensions[col].width = width
    for row in range(2, ws.max_row + 1):
        value = ws.cell(row=row, column=2).value
        fmt = "#,##0" if isinstance(value, int) or float(value).is_integer() else "#,##0.00"
        ws.cell(row=row, column=2).number_format = fmt

    ws = wb["重复记录"]
    for col, width in {"A": 14, "B": 11, "C": 12, "D": 14, "E": 10, "F": 30, "G": 52}.items():
        ws.column_dimensions[col].width = width
    for row in range(2, ws.max_row + 1):
        ws.cell(row=row, column=3).number_format = "yyyy-mm-dd"
        ws.cell(row=row, column=4).number_format = "#,##0.00"

    ws = wb["拆分合并"]
    for col, width in {"A": 26, "B": 11, "C": 12, "D": 18, "E": 18,
                       "F": 14, "G": 14, "H": 44}.items():
        ws.column_dimensions[col].width = width
    for row in range(2, ws.max_row + 1):
        ws.cell(row=row, column=3).number_format = "yyyy-mm-dd"
        ws.cell(row=row, column=6).number_format = "#,##0.00"
        ws.cell(row=row, column=7).number_format = "#,##0.00"

    wb.save(path)


def main() -> None:
    df_bank, df_book, invalid_rows = read_inputs()
    bank_in = build_side(df_bank, "收款金额", "收款/贷方", "流水号", "银行流水号", "银行摘要")
    bank_out = build_side(df_bank, "付款金额", "付款/借方", "流水号", "银行流水号", "银行摘要")
    book_credit = build_side(df_book, "贷方金额", "收款/贷方", "凭证号", "凭证号", "账面摘要")
    book_debit = build_side(df_book, "借方金额", "付款/借方", "凭证号", "凭证号", "账面摘要")

    bank_side = pd.concat([bank_in, bank_out], ignore_index=True)
    book_side = pd.concat([book_credit, book_debit], ignore_index=True)
    bank_dup, book_dup, dup_df = build_duplicate_check(bank_side, book_side)
    manual_df, hints = build_manual_check(bank_side, book_side)
    detail = build_detail(bank_in, bank_out, book_credit, book_debit,
                          bank_dup, book_dup, hints)
    summary = build_summary(detail, df_bank, df_book, invalid_rows, dup_df, manual_df)

    OUT_DIR.mkdir(exist_ok=True)
    detail.to_excel(RAW_FILE, index=False)
    style_detail(RAW_FILE, mark_red=False)

    detail.to_excel(MARKED_FILE, index=False)
    style_detail(MARKED_FILE, mark_red=True)

    with pd.ExcelWriter(CHECK_FILE, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="汇总", index=False)
        dup_df.to_excel(writer, sheet_name="重复记录", index=False)
        manual_df.to_excel(writer, sheet_name="拆分合并", index=False)
    style_check(CHECK_FILE)

    matched = detail[detail["对账标记"] == "√匹配成功"]
    diff_count = len(detail) - len(matched)
    fake_match = int(matched["发生额"].isna().sum())

    print("√ 对账完成（修复版）")
    print(f"明细 {len(detail)} 行 | 匹配 {len(matched)} 笔 | 差异 {diff_count} 笔 | 假匹配 {fake_match} 笔")
    print(f"标红 {diff_count} 行 | 重复记录 {len(dup_df)} 组 | 拆分/合并候选 {len(manual_df)} 组")
    print(detail["对账标记"].value_counts().to_string())
    print(f"明细：{RAW_FILE}")
    print(f"标红：{MARKED_FILE}")
    print(f"检查：{CHECK_FILE}")


if __name__ == "__main__":
    main()
