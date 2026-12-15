# -*- coding: utf-8 -*-
"""模块1：生成模拟银行流水 / 企业日记账及场景清单（全部为虚构脱敏数据）。

随机种子：20260115（仅用于生成摘要与对方户名的排列，不影响金额与场景设计）
输出：
    data/银行流水_模拟.xlsx
    data/企业日记账_模拟.xlsx
    data/场景清单.xlsx
"""
from __future__ import annotations

import random
from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

SEED = 20260115
CASE_DIR = Path(__file__).resolve().parents[1]
DATA_DIR = CASE_DIR / "data"
DATA_DIR.mkdir(parents=True, exist_ok=True)

# 场景规格：(场景编号, 场景类型, 方向, 银行日期, 账面日期, 银行金额, 账面金额,
#           银行笔数, 账面笔数, 预期匹配行, 预期银行单边行, 预期账套单边行, 人工判断, 说明)
GROUPS = [
    # A. 完全匹配 8 组（5 收 / 3 付）
    ("A01", "完全匹配", "收款", date(2026, 1, 5), date(2026, 1, 5), 12500.00, 12500.00, 1, 1, 1, 0, 0, "否", "日期、金额、方向完全一致"),
    ("A02", "完全匹配", "收款", date(2026, 1, 8), date(2026, 1, 8), 8600.00, 8600.00, 1, 1, 1, 0, 0, "否", "日期、金额、方向完全一致"),
    ("A03", "完全匹配", "收款", date(2026, 1, 12), date(2026, 1, 12), 23400.00, 23400.00, 1, 1, 1, 0, 0, "否", "日期、金额、方向完全一致"),
    ("A04", "完全匹配", "收款", date(2026, 1, 19), date(2026, 1, 19), 6780.50, 6780.50, 1, 1, 1, 0, 0, "否", "含小数金额"),
    ("A05", "完全匹配", "收款", date(2026, 1, 26), date(2026, 1, 26), 45000.00, 45000.00, 1, 1, 1, 0, 0, "否", "大额收款"),
    ("A06", "完全匹配", "付款", date(2026, 1, 6), date(2026, 1, 6), 3200.00, 3200.00, 1, 1, 1, 0, 0, "否", "日期、金额、方向完全一致"),
    ("A07", "完全匹配", "付款", date(2026, 1, 15), date(2026, 1, 15), 18900.00, 18900.00, 1, 1, 1, 0, 0, "否", "日期、金额、方向完全一致"),
    ("A08", "完全匹配", "付款", date(2026, 1, 22), date(2026, 1, 22), 7450.00, 7450.00, 1, 1, 1, 0, 0, "否", "日期、金额、方向完全一致"),

    # B. 日期差异（跨期）3 组
    ("B01", "日期差异", "收款", date(2026, 1, 30), date(2026, 2, 2), 30000.00, 30000.00, 1, 1, 0, 1, 1, "是", "银行1月末到账，账面2月初入账（跨月）"),
    ("B02", "日期差异", "付款", date(2026, 1, 16), date(2026, 1, 20), 9800.00, 9800.00, 1, 1, 0, 1, 1, "是", "同月跨日，银行先付、账面后记"),
    ("B03", "日期差异", "收款", date(2026, 2, 27), date(2026, 3, 2), 16500.00, 16500.00, 1, 1, 0, 1, 1, "是", "银行2月末到账，账面3月初入账（跨月）"),

    # C. 金额差异 3 组
    ("C01", "金额差异", "收款", date(2026, 1, 9), date(2026, 1, 9), 49800.00, 50000.00, 1, 1, 0, 1, 1, "是", "银行扣收手续费200元，账面按合同额50000元入账"),
    ("C02", "金额差异", "付款", date(2026, 1, 13), date(2026, 1, 13), 12800.00, 12500.00, 1, 1, 0, 1, 1, "是", "银行付款含手续费300元，账面仅记货款12500元"),
    ("C03", "金额差异", "收款", date(2026, 1, 24), date(2026, 1, 24), 3300.00, 3000.00, 1, 1, 0, 1, 1, "是", "含代垫运费300元，账面未计入"),

    # D. 银行单边 2 笔
    ("D01", "银行单边", "收款", date(2026, 1, 28), None, 2000.00, None, 1, 0, 0, 1, 0, "是", "银行存款利息收入，账面未入账"),
    ("D02", "银行单边", "付款", date(2026, 1, 29), None, 560.00, None, 1, 0, 0, 1, 0, "是", "银行手续费，账面未入账"),

    # E. 账套单边 2 笔
    ("E01", "账套单边", "收款", None, date(2026, 1, 11), None, 4200.00, 0, 1, 0, 0, 1, "是", "账面确认收款，银行流水无对应到账"),
    ("E02", "账套单边", "付款", None, date(2026, 1, 18), None, 1350.00, 0, 1, 0, 0, 1, "是", "账面确认付款，银行流水无对应付款"),

    # F. 重复记录 2 组
    ("F01", "重复记录", "收款", date(2026, 1, 14), date(2026, 1, 14), 7000.00, 7000.00, 2, 1, 2, 0, 0, "是", "银行流水同一笔收款重复推送2条，账面1条"),
    ("F02", "重复记录", "付款", date(2026, 1, 21), date(2026, 1, 21), 5600.00, 5600.00, 1, 2, 2, 0, 0, "是", "账面同一笔付款重复记账2条，银行1条"),

    # G. 拆分：银行1笔 → 账面2笔
    ("G01", "拆分", "收款", date(2026, 1, 20), date(2026, 1, 20), 60000.00, 60000.00, 1, 2, 0, 1, 2, "是", "银行一笔60000元到账，账面按40000+20000拆分为两张凭证"),

    # H. 合并：银行2笔 → 账面1笔
    ("H01", "合并", "付款", date(2026, 1, 23), date(2026, 1, 23), 20000.00, 20000.00, 2, 1, 0, 2, 1, "是", "银行两笔15000+5000元付款，账面合并为一张20000元凭证"),
]

SUMMARY_ITEMS = {
    "收款": ["货款", "服务费", "项目回款", "保证金退回", "利息收入"],
    "付款": ["采购货款", "物流费", "服务费", "报销款", "手续费"],
}
COUNTERPARTIES = ["杭州云杉科技有限公司", "宁波海联贸易有限公司", "苏州恒达材料有限公司",
                  "上海谨信咨询有限公司", "深圳华创电子有限公司", "南京启明物流有限公司"]


def build_records() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    rng = random.Random(SEED)
    bank_rows: list[dict] = []
    book_rows: list[dict] = []
    manifest_rows: list[dict] = []

    bank_seq = 0
    book_seq = 0

    for (gid, gtype, direction, bdate, kdate, bamt, kamt, bcount, kcount,
         exp_match, exp_left, exp_right, manual, note) in GROUPS:
        bank_ids: list[str] = []
        book_ids: list[str] = []
        group_summary = rng.choice(SUMMARY_ITEMS[direction])
        group_party = rng.choice(COUNTERPARTIES)

        # 银行侧记录
        for i in range(bcount):
            bank_seq += 1
            bid = f"B2026-{bank_seq:03d}"
            bank_ids.append(bid)
            if gtype == "拆分":
                # 拆分场景银行只有一笔，金额为总额
                amount = bamt
                summary = "货款（一笔到账）"
            elif gtype == "合并":
                amount = 15000.00 if i == 0 else 5000.00
                summary = "采购货款（分笔支付）"
            else:
                amount = bamt
                summary = group_summary
            bank_rows.append({
                "流水号": bid,
                "交易时间": pd.Timestamp(bdate),
                "收款金额": amount if direction == "收款" else None,
                "付款金额": amount if direction == "付款" else None,
                "摘要": summary,
                "对方户名": group_party,
            })

        # 账面侧记录
        for i in range(kcount):
            book_seq += 1
            kid = f"记-2026-{book_seq:03d}"
            book_ids.append(kid)
            if gtype == "拆分":
                amount = 40000.00 if i == 0 else 20000.00
                summary = "货款（拆分入账）"
            else:
                amount = kamt
                summary = group_summary
            book_rows.append({
                "凭证号": kid,
                "日期": pd.Timestamp(kdate),
                "借方金额": amount if direction == "付款" else None,
                "贷方金额": amount if direction == "收款" else None,
                "摘要": summary,
                "对方户名": group_party,
            })

        bank_total = round(sum(r["收款金额"] if direction == "收款" else r["付款金额"]
                               for r in bank_rows[-bcount:]), 2) if bcount else 0.0
        book_total = round(sum(r["贷方金额"] if direction == "收款" else r["借方金额"]
                               for r in book_rows[-kcount:]), 2) if kcount else 0.0
        matched_amount = round(bamt * exp_match, 2) if exp_match else 0.0
        left_amount = bank_total if exp_left else 0.0
        right_amount = book_total if exp_right else 0.0

        manifest_rows.append({
            "场景编号": gid,
            "场景类型": gtype,
            "方向": "收款/贷方" if direction == "收款" else "付款/借方",
            "银行流水号": ";".join(bank_ids) if bank_ids else "",
            "凭证号": ";".join(book_ids) if book_ids else "",
            "银行日期": bdate.isoformat() if bdate else "",
            "账面日期": kdate.isoformat() if kdate else "",
            "银行金额": bamt,
            "账面金额": kamt,
            "银行金额合计": bank_total,
            "账面金额合计": book_total,
            "预期匹配行数": exp_match,
            "预期银行单边行数": exp_left,
            "预期账套单边行数": exp_right,
            "预期匹配金额": matched_amount,
            "预期银行单边金额": left_amount,
            "预期账套单边金额": right_amount,
            "需人工判断": manual,
            "说明": note,
        })

    bank_df = pd.DataFrame(bank_rows).sort_values(["交易时间", "流水号"]).reset_index(drop=True)
    book_df = pd.DataFrame(book_rows).sort_values(["日期", "凭证号"]).reset_index(drop=True)
    manifest_df = pd.DataFrame(manifest_rows)
    return bank_df, book_df, manifest_df


def style_input(path: Path) -> None:
    wb = load_workbook(path)
    ws = wb.active
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    headers = [cell.value for cell in ws[1]]
    widths = {"A": 14, "B": 14, "C": 14, "D": 14, "E": 24, "F": 26}
    if "场景编号" in headers:
        widths = {"A": 10, "B": 12, "C": 12, "D": 18, "E": 18, "F": 12, "G": 12,
                  "H": 12, "I": 12, "J": 14, "K": 14, "L": 12, "M": 14, "N": 14,
                  "O": 14, "P": 12, "Q": 46}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            header = headers[cell.column - 1]
            if header in ("收款金额", "付款金额", "借方金额", "贷方金额", "银行金额", "账面金额",
                          "银行金额合计", "账面金额合计", "预期匹配金额", "预期银行单边金额",
                          "预期账套单边金额"):
                cell.number_format = "#,##0.00"
            if header in ("交易时间", "日期"):
                cell.number_format = "yyyy-mm-dd"
    ws.freeze_panes = "A2"
    wb.save(path)


def main() -> None:
    bank_df, book_df, manifest_df = build_records()
    bank_path = DATA_DIR / "银行流水_模拟.xlsx"
    book_path = DATA_DIR / "企业日记账_模拟.xlsx"
    manifest_path = DATA_DIR / "场景清单.xlsx"

    bank_df.to_excel(bank_path, index=False)
    book_df.to_excel(book_path, index=False)
    manifest_df.to_excel(manifest_path, index=False, sheet_name="场景清单")
    style_input(bank_path)
    style_input(book_path)
    style_input(manifest_path)

    print(f"银行流水：{len(bank_df)} 笔，收款 {bank_df['收款金额'].notna().sum()} 笔，"
          f"付款 {bank_df['付款金额'].notna().sum()} 笔，合计收款 "
          f"{bank_df['收款金额'].sum():,.2f} 元，合计付款 {bank_df['付款金额'].sum():,.2f} 元")
    print(f"企业日记账：{len(book_df)} 笔，贷方 {book_df['贷方金额'].notna().sum()} 笔，"
          f"借方 {book_df['借方金额'].notna().sum()} 笔，合计贷方 "
          f"{book_df['贷方金额'].sum():,.2f} 元，合计借方 {book_df['借方金额'].sum():,.2f} 元")
    print(f"场景组：{len(manifest_df)} 组，预期明细行 {manifest_df['预期匹配行数'].sum() + manifest_df['预期银行单边行数'].sum() + manifest_df['预期账套单边行数'].sum()} 行")
    print(f"输出目录：{DATA_DIR}")


if __name__ == "__main__":
    main()
