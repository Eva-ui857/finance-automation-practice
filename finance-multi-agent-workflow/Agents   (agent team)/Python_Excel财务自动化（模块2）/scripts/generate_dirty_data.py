# -*- coding: utf-8 -*-
"""模块2：生成多 sheet 脏数据（全部为虚构脱敏数据），并固化基准指标。

随机种子：20260115
输出：
    data/脏数据_销售与费用.xlsx（销售明细 / 费用明细 / 字段说明）
    data/基准指标.json（由未弄脏的基准明细计算，用于独立校验）
"""
from __future__ import annotations

import json
import random

import numpy as np
from datetime import date, timedelta
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

SEED = 20260115
CASE_DIR = Path(__file__).resolve().parents[1]
DATA_DIR = CASE_DIR / "data"
DATA_DIR.mkdir(parents=True, exist_ok=True)

CUSTOMERS = [
    ("杭州云杉科技有限公司", "华东"),
    ("宁波海联贸易有限公司", "华东"),
    ("广州启明电子有限公司", "华南"),
    ("深圳华创电子有限公司", "华南"),
    ("北京恒达材料有限公司", "华北"),
    ("天津远航物流有限公司", "华北"),
    ("成都锦程商贸有限公司", "西南"),
    ("重庆新元机械有限公司", "西南"),
]
PRICES = [128.00, 356.50, 89.90, 1250.00, 42.00, 680.00]
SALESPEOPLE = ["张伟", "李娜", "王强", "赵敏", "陈晨"]
DEPARTMENTS = ["销售部", "市场部", "财务部", "行政部", "售后部"]
EXPENSE_TYPES = ["差旅费", "办公费", "广告费", "业务招待费", "物流费"]


def fmt_date(value: date, mode: int):
    if mode == 0:
        return pd.Timestamp(value)
    if mode == 1:
        return f"{value.year}/{value.month}/{value.day}"
    if mode == 2:
        return f"{value.year}年{value.month}月{value.day}日"
    if mode == 3:
        return f"{value.year}{value.month:02d}{value.day:02d}"
    return value.isoformat()


def build_base():
    rng = random.Random(SEED)
    sales = []
    start = date(2026, 1, 3)
    for i in range(1, 31):
        customer, region = rng.choice(CUSTOMERS)
        order_date = start + timedelta(days=rng.randint(0, 53))
        qty = rng.randint(5, 60)
        price = rng.choice(PRICES)
        cost_rate = rng.uniform(0.55, 0.75)
        unit_cost = round(price * cost_rate, 2)
        sales.append({
            "订单号": f"SO-2026-{i:03d}",
            "客户名称": customer,
            "区域": region,
            "订单日期": order_date,
            "数量": qty,
            "单价": price,
            "金额": round(qty * price, 2),
            "单位成本": unit_cost,
            "业务员": rng.choice(SALESPEOPLE),
        })

    expenses = []
    for i in range(1, 16):
        expense_date = date(2026, 1, 5) + timedelta(days=rng.randint(0, 50))
        expenses.append({
            "费用单号": f"FY-2026-{i:03d}",
            "部门": rng.choice(DEPARTMENTS),
            "费用类型": rng.choice(EXPENSE_TYPES),
            "发生日期": expense_date,
            "金额": round(rng.uniform(300, 8000), 2),
            "备注": rng.choice(["月度结算", "项目专项", "日常报销", "季度投放"]),
        })
    return pd.DataFrame(sales), pd.DataFrame(expenses)


def dirty_sales(base: pd.DataFrame):
    rows = []
    for idx, r in base.iterrows():
        row = r.to_dict()
        row["订单日期"] = fmt_date(row["订单日期"], idx % 5)
        # 文本型数字：数量、单价带千分位/文本格式
        if idx in (3, 11, 19, 26):
            # 数量保留空格，确保 Excel 中存为文本型数字
            row["数量"] = f" {row['数量']} "
            row["单价"] = f"{row['单价']:,.2f}"
        # 前后空格 / 全角空格
        if idx in (2, 9, 16):
            row["客户名称"] = f"  {row['客户名称']}　"
            row["区域"] = f" {row['区域']} "
        # 可选字段缺失
        if idx in (5, 13):
            row["区域"] = None
        if idx in (21, 27):
            row["客户名称"] = None
        # 金额列错误：0 / 空 / 加价 / 只填数量 / 空
        if idx == 4:
            row["金额"] = 0
        elif idx == 10:
            row["金额"] = None
        elif idx == 15:
            row["金额"] = round(row["数量"] * row["单价"] + 100, 2)
        elif idx == 22:
            row["金额"] = row["数量"]
        elif idx == 28:
            row["金额"] = None
        rows.append(row)

    raw = pd.DataFrame(rows)

    # 完全重复 3 行
    exact = raw.loc[[1, 9, 20]].copy()
    # 订单号冲突重复 2 行（同订单号，数量/单价/日期不同）
    conflict = raw.loc[[4, 17]].copy()
    conflict.loc[:, "数量"] = conflict["数量"].astype(int) + 5
    conflict.loc[:, "金额"] = (conflict["数量"].astype(float) * conflict["单价"].astype(float)).round(2)
    conflict.loc[:, "订单日期"] = "2026-03-05"
    # 关键字段缺失 2 行
    miss_price = raw.loc[[0]].copy()
    miss_price.loc[:, "订单号"] = "SO-2026-031"
    miss_price.loc[:, "单价"] = np.nan
    miss_price.loc[:, "金额"] = np.nan
    miss_order = raw.loc[[1]].copy()
    miss_order.loc[:, "订单号"] = np.nan
    miss_order.loc[:, "订单日期"] = "2026-02-10"
    # 非正数量 1 行
    neg_qty = raw.loc[[2]].copy()
    neg_qty.loc[:, "订单号"] = "SO-2026-033"
    neg_qty.loc[:, "数量"] = -5
    neg_qty.loc[:, "金额"] = -500.00
    # 零单价 1 行
    zero_price = raw.loc[[6]].copy()
    zero_price.loc[:, "订单号"] = "SO-2026-034"
    zero_price.loc[:, "单价"] = 0
    zero_price.loc[:, "金额"] = 0

    raw = pd.concat([raw, exact, conflict, miss_price, miss_order, neg_qty, zero_price],
                    ignore_index=True)
    return raw


def dirty_expenses(base: pd.DataFrame):
    rows = []
    for idx, r in base.iterrows():
        row = r.to_dict()
        row["发生日期"] = fmt_date(row["发生日期"], (idx + 1) % 5)
        if idx in (2, 7, 12):
            row["金额"] = f"{row['金额']:,.2f}"
        if idx in (4, 11):
            row["部门"] = f" {row['部门']}　"
        rows.append(row)
    raw = pd.DataFrame(rows)

    exact = raw.loc[[3, 8]].copy()
    miss_amount = raw.loc[[0]].copy()
    miss_amount.loc[:, "费用单号"] = "FY-2026-016"
    miss_amount.loc[:, "金额"] = np.nan
    negative = raw.loc[[1]].copy()
    negative.loc[:, "费用单号"] = "FY-2026-017"
    negative.loc[:, "金额"] = -1200.00
    raw = pd.concat([raw, exact, miss_amount, negative], ignore_index=True)
    return raw


def compute_metrics(sales: pd.DataFrame, expenses: pd.DataFrame) -> dict:
    sales = sales.copy()
    sales["金额"] = (sales["数量"] * sales["单价"]).round(2)
    sales["成本"] = (sales["数量"] * sales["单位成本"]).round(2)
    revenue = round(float(sales["金额"].sum()), 2)
    cost = round(float(sales["成本"].sum()), 2)
    qty = int(sales["数量"].sum())
    gross = round(revenue - cost, 2)
    expense_total = round(float(expenses["金额"].sum()), 2)
    regional = sales.groupby("区域", sort=True)["金额"].sum().round(2).to_dict()
    sales["月份"] = pd.to_datetime(sales["订单日期"]).dt.strftime("%Y-%m")
    monthly = sales.groupby("月份", sort=True)["金额"].sum().round(2).to_dict()
    return {
        "有效订单数": len(sales),
        "销售数量合计": qty,
        "销售收入合计": revenue,
        "销售成本合计": cost,
        "毛利": gross,
        "毛利率": round(gross / revenue, 6),
        "客单价": round(revenue / len(sales), 2),
        "费用合计": expense_total,
        "费用率": round(expense_total / revenue, 6),
        "净贡献": round(gross - expense_total, 2),
        "区域收入": {k: round(float(v), 2) for k, v in regional.items()},
        "月度收入": {k: round(float(v), 2) for k, v in monthly.items()},
    }


def style_raw(path: Path) -> None:
    wb = load_workbook(path)
    fill = PatternFill("solid", fgColor="1F4E78")
    for ws in wb.worksheets:
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.freeze_panes = "A2"
    ws = wb["销售明细"]
    for col, width in {"A": 14, "B": 26, "C": 9, "D": 16, "E": 8,
                       "F": 11, "G": 12, "H": 11, "I": 9}.items():
        ws.column_dimensions[col].width = width
    ws = wb["费用明细"]
    for col, width in {"A": 14, "B": 10, "C": 12, "D": 16, "E": 12, "F": 14}.items():
        ws.column_dimensions[col].width = width
    ws = wb["字段说明"]
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 60
    wb.save(path)


def main() -> None:
    sales_base, expense_base = build_base()
    sales_raw = dirty_sales(sales_base)
    expense_raw = dirty_expenses(expense_base)

    field_notes = pd.DataFrame([
        ("销售明细", "订单号 SO-2026-xxx；订单日期存在 datetime/斜杠/中文/纯数字/短横线 5 种形态；数量、单价含文本型数字（含千分位）；金额列存在 0、空值、与数量×单价不符等错误；客户与区域存在空值及前后/全角空格；含完全重复 3 行、订单号冲突重复 2 行、关键字段缺失 2 行、非正数量 1 行、零单价 1 行。"),
        ("费用明细", "费用单号 FY-2026-xxx；发生日期为混合格式；金额含文本型数字、空值、负数；部门含前后/全角空格；含完全重复 2 行。"),
        ("数据规模", f"销售明细 {len(sales_raw)} 行，费用明细 {len(expense_raw)} 行；基准有效订单 {len(sales_base)} 行，基准费用 {len(expense_base)} 行。"),
        ("随机种子", str(SEED)),
        ("用途", "仅用于财务自动化信任测试，全部为虚构数据，不含任何真实客户、金额或凭据。"),
    ], columns=["Sheet/项目", "说明"])

    out = DATA_DIR / "脏数据_销售与费用.xlsx"
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        sales_raw.to_excel(writer, sheet_name="销售明细", index=False)
        expense_raw.to_excel(writer, sheet_name="费用明细", index=False)
        field_notes.to_excel(writer, sheet_name="字段说明", index=False)
    style_raw(out)

    sales_expected = sales_base.copy()
    # 区域缺失按清洗规则填“未填写”，指标口径需与清洗脚本一致
    for idx in (5, 13):
        sales_expected.loc[idx, "区域"] = "未填写"

    expected = {
        "随机种子": SEED,
        "原始行数": {"销售明细": len(sales_raw), "费用明细": len(expense_raw)},
        "基准行数": {"销售明细": len(sales_base), "费用明细": len(expense_base)},
        "预期剔除": {
            "销售-完全重复": 3,
            "销售-关键字段缺失": 2,
            "销售-非正数量或单价": 2,
            "销售-订单号冲突重复": 2,
            "费用-完全重复": 2,
            "费用-关键字段缺失": 1,
            "费用-负金额": 1,
            "异常数据总行数": 13,
        },
        "原始金额错误行数": 7,
        "预期重算差异行数": 5,
        "指标": compute_metrics(sales_expected, expense_base),
    }
    (DATA_DIR / "基准指标.json").write_text(
        json.dumps(expected, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"脏数据已生成：{out}")
    print(f"销售明细 {len(sales_raw)} 行（基准 {len(sales_base)} 行），"
          f"费用明细 {len(expense_raw)} 行（基准 {len(expense_base)} 行）")
    print(json.dumps(expected["指标"], ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
