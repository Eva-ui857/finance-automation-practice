# -*- coding: utf-8 -*-
"""模块2：脏数据清洗与财务指标计算。

输入：data/脏数据_销售与费用.xlsx（销售明细 / 费用明细）
输出：outputs/清洗结果_指标汇总.xlsx、outputs/指标结果.json

清洗规则：
1. 文本去前后空格、全角空格；
2. 日期统一解析为 YYYY-MM-DD；
3. 文本型数字（含千分位）统一转数值；
4. 删除完全重复行；按订单号保留首条，隔离冲突重复；
5. 关键字段缺失、数量/单价非正、费用金额非正的记录隔离；
6. 销售收入按“数量×单价”重算，不直接采用原始金额列。
"""
from __future__ import annotations

import json
from datetime import date, datetime
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

CASE_DIR = Path(__file__).resolve().parents[1]
DATA_DIR = CASE_DIR / "data"
OUT_DIR = CASE_DIR / "outputs"
OUT_DIR.mkdir(exist_ok=True)
INPUT_FILE = DATA_DIR / "脏数据_销售与费用.xlsx"
OUTPUT_FILE = OUT_DIR / "清洗结果_指标汇总.xlsx"
METRICS_JSON = OUT_DIR / "指标结果.json"

SALES_COLUMNS = ["订单号", "客户名称", "区域", "订单日期", "数量", "单价", "金额", "单位成本", "业务员"]
EXPENSE_COLUMNS = ["费用单号", "部门", "费用类型", "发生日期", "金额", "备注"]
CLEAN_SALES_COLUMNS = ["订单号", "客户名称", "区域", "订单日期", "数量", "单价", "金额", "单位成本", "业务员"]
CLEAN_EXPENSE_COLUMNS = ["费用单号", "部门", "费用类型", "发生日期", "金额", "备注"]

log_rows: list[dict] = []
anomaly_rows: list[pd.DataFrame] = []


def record_anomaly(df: pd.DataFrame, sheet: str, reason: str) -> None:
    if df.empty:
        return
    part = pd.DataFrame({
        "来源表": sheet,
        "异常原因": reason,
        "单号": df["订单号"] if sheet == "销售明细" else df["费用单号"],
        "客户/部门": df["客户名称"] if sheet == "销售明细" else df["部门"],
        "日期": df["订单日期"] if sheet == "销售明细" else df["发生日期"],
        "数量": df["数量"] if sheet == "销售明细" else np.nan,
        "单价": df["单价"] if sheet == "销售明细" else np.nan,
        "金额": df["金额"],
        "原始行号": df["_原始行号"],
    })
    anomaly_rows.append(part)


def add_log(sheet: str, step: str, affected: int, remaining: int, note: str) -> None:
    log_rows.append({
        "数据表": sheet,
        "步骤": step,
        "影响行数": affected,
        "剩余行数": remaining,
        "说明": note,
    })


def norm_text(series: pd.Series) -> pd.Series:
    return (series.astype("string")
            .str.replace("\u3000", "", regex=False)
            .str.replace("\u00a0", "", regex=False)
            .str.strip())


def to_number(series: pd.Series) -> pd.Series:
    cleaned = (series.astype("string")
               .str.replace(",", "", regex=False)
               .str.replace("，", "", regex=False)
               .str.replace(" ", "", regex=False)
               .str.strip())
    return pd.to_numeric(cleaned, errors="coerce")


def parse_date(value):
    if isinstance(value, pd.Timestamp):
        return value.normalize()
    if isinstance(value, datetime):
        return pd.Timestamp(value.date())
    if isinstance(value, date):
        return pd.Timestamp(value)
    text = str(value).strip()
    if text in ("", "nan", "NaT", "None"):
        return pd.NaT
    for fmt in ("%Y/%m/%d", "%Y年%m月%d日", "%Y%m%d", "%Y-%m-%d", "%Y.%m.%d"):
        try:
            return pd.Timestamp(datetime.strptime(text, fmt))
        except ValueError:
            continue
    return pd.to_datetime(text, errors="coerce")


def clean_sales(raw: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    df = raw.copy()
    df["_原始行号"] = df.index + 2
    add_log("销售明细", "读取原始数据", len(df), len(df), "含完全重复、冲突重复、缺失与异常值")

    for col in ["订单号", "客户名称", "区域", "业务员"]:
        df[col] = norm_text(df[col])
    df["订单日期"] = df["订单日期"].apply(parse_date)
    for col in ["数量", "单价", "金额", "单位成本"]:
        df[col] = to_number(df[col])
    add_log("销售明细", "字段标准化", 0, len(df), "文本去空格/全角空格；日期统一；文本数字含千分位转数值")

    dup_mask = df.drop(columns=["_原始行号"]).duplicated(keep="first")
    record_anomaly(df[dup_mask], "销售明细", "完全重复")
    df = df[~dup_mask].copy()
    add_log("销售明细", "删除完全重复行", int(dup_mask.sum()), len(df), "所有字段完全一致，保留首条")

    critical = df["订单号"].isna() | df["订单日期"].isna() | df["数量"].isna() | df["单价"].isna()
    record_anomaly(df[critical], "销售明细", "关键字段缺失")
    df = df[~critical].copy()
    add_log("销售明细", "删除关键字段缺失", int(critical.sum()), len(df), "订单号/订单日期/数量/单价任一缺失")

    nonpositive = (df["数量"] <= 0) | (df["单价"] <= 0)
    record_anomaly(df[nonpositive], "销售明细", "数量或单价非正")
    df = df[~nonpositive].copy()
    add_log("销售明细", "隔离非正数量/单价", int(nonpositive.sum()), len(df), "数量≤0或单价≤0，转异常数据表")

    conflict = df["订单号"].duplicated(keep="first")
    record_anomaly(df[conflict], "销售明细", "订单号冲突重复")
    df = df[~conflict].copy()
    add_log("销售明细", "订单号冲突去重", int(conflict.sum()), len(df), "同一订单号保留首条，其余转异常数据表")

    calculated = (df["数量"] * df["单价"]).round(2)
    mismatch = df["金额"].isna() | ((df["金额"] - calculated).abs() > 0.005)
    mismatch_count = int(mismatch.sum())
    df["金额"] = calculated
    add_log("销售明细", "重算金额并核对", mismatch_count, len(df),
            "以数量×单价重算金额；原始金额为空/为0/不符的行已修正")

    df["客户名称"] = df["客户名称"].fillna("未填写")
    df["区域"] = df["区域"].fillna("未填写")
    df = df[CLEAN_SALES_COLUMNS].sort_values(["订单日期", "订单号"]).reset_index(drop=True)
    add_log("销售明细", "输出清洗后数据", 0, len(df), "按订单日期、订单号排序")
    return df, mismatch_count


def clean_expenses(raw: pd.DataFrame) -> pd.DataFrame:
    df = raw.copy()
    df["_原始行号"] = df.index + 2
    add_log("费用明细", "读取原始数据", len(df), len(df), "含完全重复、金额缺失与负金额")

    for col in ["费用单号", "部门", "费用类型", "备注"]:
        df[col] = norm_text(df[col])
    df["发生日期"] = df["发生日期"].apply(parse_date)
    df["金额"] = to_number(df["金额"])
    add_log("费用明细", "字段标准化", 0, len(df), "文本去空格/全角空格；日期统一；文本数字转数值")

    dup_mask = df.drop(columns=["_原始行号"]).duplicated(keep="first")
    record_anomaly(df[dup_mask], "费用明细", "完全重复")
    df = df[~dup_mask].copy()
    add_log("费用明细", "删除完全重复行", int(dup_mask.sum()), len(df), "所有字段完全一致，保留首条")

    critical = df["费用单号"].isna() | df["发生日期"].isna() | df["金额"].isna()
    record_anomaly(df[critical], "费用明细", "关键字段缺失")
    df = df[~critical].copy()
    add_log("费用明细", "删除关键字段缺失", int(critical.sum()), len(df), "费用单号/发生日期/金额任一缺失")

    nonpositive = df["金额"] <= 0
    record_anomaly(df[nonpositive], "费用明细", "费用金额非正")
    df = df[~nonpositive].copy()
    add_log("费用明细", "隔离非正金额", int(nonpositive.sum()), len(df), "金额≤0（红字冲销）转异常数据表")

    conflict = df["费用单号"].duplicated(keep="first")
    if conflict.any():
        record_anomaly(df[conflict], "费用明细", "费用单号冲突重复")
        df = df[~conflict].copy()
    add_log("费用明细", "费用单号去重", int(conflict.sum()), len(df), "同一费用单号保留首条")

    df = df[CLEAN_EXPENSE_COLUMNS].sort_values(["发生日期", "费用单号"]).reset_index(drop=True)
    add_log("费用明细", "输出清洗后数据", 0, len(df), "按发生日期、费用单号排序")
    return df


def build_metrics(sales: pd.DataFrame, expenses: pd.DataFrame,
                  sales_raw_rows: int, expense_raw_rows: int,
                  mismatch_count: int, dup_removed: int):
    sales = sales.copy()
    sales["成本"] = (sales["数量"] * sales["单位成本"]).round(2)
    revenue = round(float(sales["金额"].sum()), 2)
    cost = round(float(sales["成本"].sum()), 2)
    qty = int(sales["数量"].sum())
    gross = round(revenue - cost, 2)
    expense_total = round(float(expenses["金额"].sum()), 2)
    order_count = len(sales)

    sales["月份"] = pd.to_datetime(sales["订单日期"]).dt.strftime("%Y-%m")
    regional = sales.groupby("区域", sort=True).agg(
        销售收入=("金额", "sum"), 订单数=("订单号", "count")).reset_index()
    regional["销售收入"] = regional["销售收入"].round(2)
    regional["占比"] = (regional["销售收入"] / revenue).round(6)
    regional = regional[["区域", "销售收入", "占比", "订单数"]]

    monthly = sales.groupby("月份", sort=True).agg(
        销售收入=("金额", "sum"), 订单数=("订单号", "count")).reset_index()
    monthly["销售收入"] = monthly["销售收入"].round(2)
    monthly["占比"] = (monthly["销售收入"] / revenue).round(6)
    monthly = monthly[["月份", "销售收入", "占比", "订单数"]]

    metrics = [
        ("原始销售明细行数", sales_raw_rows, "行", "读取 Excel 原始行数"),
        ("原始费用明细行数", expense_raw_rows, "行", "读取 Excel 原始行数"),
        ("清洗后销售明细行数", order_count, "行", "去重、剔除异常后的有效订单数"),
        ("清洗后费用明细行数", len(expenses), "行", "去重、剔除异常后的有效费用数"),
        ("去重删除行数", dup_removed, "行", "完全重复 5 行 + 订单号冲突重复 2 行"),
        ("有效订单数", order_count, "单", "去重后订单号计数"),
        ("销售数量合计", qty, "件", "Σ数量"),
        ("销售收入合计", revenue, "元", "Σ(数量×单价)，不直接采用原始金额列"),
        ("销售成本合计", cost, "元", "Σ(数量×单位成本)"),
        ("毛利", gross, "元", "销售收入合计-销售成本合计"),
        ("毛利率", round(gross / revenue, 6), "%", "毛利/销售收入合计"),
        ("客单价", round(revenue / order_count, 2), "元/单", "销售收入合计/有效订单数"),
        ("费用合计", expense_total, "元", "Σ费用明细金额（已剔除非正金额）"),
        ("费用率", round(expense_total / revenue, 6), "%", "费用合计/销售收入合计"),
        ("净贡献", round(gross - expense_total, 2), "元", "毛利-费用合计"),
        ("金额重算差异行数", mismatch_count, "行", "原始金额与数量×单价不一致的行数"),
        ("区域收入合计校验", round(float(regional["销售收入"].sum()) - revenue, 2), "元",
         "Σ区域收入-销售收入合计，应为0"),
        ("月度收入合计校验", round(float(monthly["销售收入"].sum()) - revenue, 2), "元",
         "Σ月度收入-销售收入合计，应为0"),
    ]
    metrics_df = pd.DataFrame(metrics, columns=["指标名称", "指标值", "单位", "计算口径"])
    metrics_df.insert(0, "序号", range(1, len(metrics_df) + 1))

    result = {
        "原始行数": {"销售明细": sales_raw_rows, "费用明细": expense_raw_rows},
        "清洗后行数": {"销售明细": order_count, "费用明细": len(expenses)},
        "有效订单数": order_count,
        "销售数量合计": qty,
        "销售收入合计": revenue,
        "销售成本合计": cost,
        "毛利": gross,
        "毛利率": round(gross / revenue, 6),
        "客单价": round(revenue / order_count, 2),
        "费用合计": expense_total,
        "费用率": round(expense_total / revenue, 6),
        "净贡献": round(gross - expense_total, 2),
        "金额重算差异行数": mismatch_count,
        "去重删除行数": dup_removed,
        "区域收入": regional.set_index("区域")["销售收入"].to_dict(),
        "月度收入": monthly.set_index("月份")["销售收入"].to_dict(),
    }
    return metrics_df, result, regional, monthly


def style_output(path: Path) -> None:
    wb = load_workbook(path)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for ws in wb.worksheets:
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
        if ws.max_row > 1:
            ws.auto_filter.ref = ws.dimensions
        ws.freeze_panes = "A2"

    ws = wb["指标汇总"]
    for col, width in {"A": 6, "B": 24, "C": 16, "D": 9, "E": 46}.items():
        ws.column_dimensions[col].width = width
    for row in range(2, ws.max_row + 1):
        unit = ws.cell(row=row, column=4).value
        fmt = "0.00%" if unit == "%" else ("#,##0" if unit in ("行", "单", "件") else "#,##0.00")
        ws.cell(row=row, column=3).number_format = fmt

    ws = wb["清洗后_销售明细"]
    for col, width in {"A": 14, "B": 26, "C": 10, "D": 13, "E": 8,
                       "F": 11, "G": 12, "H": 11, "I": 9}.items():
        ws.column_dimensions[col].width = width
    for row in range(2, ws.max_row + 1):
        ws.cell(row=row, column=4).number_format = "yyyy-mm-dd"
        ws.cell(row=row, column=5).number_format = "#,##0"
        for col in (6, 7, 8):
            ws.cell(row=row, column=col).number_format = "#,##0.00"

    ws = wb["清洗后_费用明细"]
    for col, width in {"A": 14, "B": 10, "C": 12, "D": 13, "E": 12, "F": 14}.items():
        ws.column_dimensions[col].width = width
    for row in range(2, ws.max_row + 1):
        ws.cell(row=row, column=4).number_format = "yyyy-mm-dd"
        ws.cell(row=row, column=5).number_format = "#,##0.00"

    for name in ["区域收入汇总", "月度收入汇总"]:
        ws = wb[name]
        for col, width in {"A": 14, "B": 16, "C": 10, "D": 10}.items():
            ws.column_dimensions[col].width = width
        for row in range(2, ws.max_row + 1):
            ws.cell(row=row, column=2).number_format = "#,##0.00"
            ws.cell(row=row, column=3).number_format = "0.00%"
            ws.cell(row=row, column=4).number_format = "#,##0"

    ws = wb["清洗日志"]
    for col, width in {"A": 12, "B": 22, "C": 11, "D": 11, "E": 50}.items():
        ws.column_dimensions[col].width = width

    ws = wb["异常数据"]
    for col, width in {"A": 12, "B": 20, "C": 14, "D": 26, "E": 13,
                       "F": 8, "G": 11, "H": 12, "I": 10}.items():
        ws.column_dimensions[col].width = width
    for row in range(2, ws.max_row + 1):
        ws.cell(row=row, column=5).number_format = "yyyy-mm-dd"
        ws.cell(row=row, column=6).number_format = "#,##0"
        for col in (7, 8):
            ws.cell(row=row, column=col).number_format = "#,##0.00"

    wb.save(path)


def main() -> None:
    sheets = pd.read_excel(INPUT_FILE, sheet_name=None)
    expected_sheets = {"销售明细", "费用明细"}
    if not expected_sheets.issubset(sheets):
        raise ValueError(f"输入缺少 sheet：{expected_sheets - set(sheets)}")

    sales_raw = sheets["销售明细"]
    expense_raw = sheets["费用明细"]
    sales_clean, mismatch_count = clean_sales(sales_raw)
    expense_clean = clean_expenses(expense_raw)

    # 完全重复 + 订单号冲突重复，统一从清洗日志汇总
    log_dup_total = sum(r["影响行数"] for r in log_rows
                        if "重复" in r["步骤"] or "去重" in r["步骤"])
    metrics_df, result, regional, monthly = build_metrics(
        sales_clean, expense_clean, len(sales_raw), len(expense_raw),
        mismatch_count, log_dup_total)

    anomaly = pd.concat(anomaly_rows, ignore_index=True)
    log_df = pd.DataFrame(log_rows)

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        metrics_df.to_excel(writer, sheet_name="指标汇总", index=False)
        sales_clean.to_excel(writer, sheet_name="清洗后_销售明细", index=False)
        expense_clean.to_excel(writer, sheet_name="清洗后_费用明细", index=False)
        regional.to_excel(writer, sheet_name="区域收入汇总", index=False)
        monthly.to_excel(writer, sheet_name="月度收入汇总", index=False)
        log_df.to_excel(writer, sheet_name="清洗日志", index=False)
        anomaly.to_excel(writer, sheet_name="异常数据", index=False)
    style_output(OUTPUT_FILE)

    METRICS_JSON.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"√ 清洗完成：{OUTPUT_FILE}")
    print(f"销售明细 {len(sales_raw)} → {len(sales_clean)} 行 | "
          f"费用明细 {len(expense_raw)} → {len(expense_clean)} 行 | 异常 {len(anomaly)} 行")
    print(f"销售收入 {result['销售收入合计']:,.2f} 元 | 毛利率 {result['毛利率']:.2%} | "
          f"费用率 {result['费用率']:.2%} | 净贡献 {result['净贡献']:,.2f} 元")
    print(metrics_df.to_string(index=False))


if __name__ == "__main__":
    main()
