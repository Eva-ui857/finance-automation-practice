# -*- coding: utf-8 -*-
"""模块2：清洗与指标结果独立校验。

对照 data/基准指标.json（由未弄脏的基准数据计算）逐项核对：
行数、去重、异常隔离、金额重算、指标公式、分组汇总与输出格式。

输出：校验结果.json、控制台 PASS/FAIL 清单
"""
from __future__ import annotations

import hashlib
import json
import platform
import re
import sys
from datetime import datetime
from pathlib import Path

import openpyxl
import pandas as pd

CASE_DIR = Path(__file__).resolve().parents[1]
DATA_DIR = CASE_DIR / "data"
OUT_DIR = CASE_DIR / "outputs"
INPUT_FILE = DATA_DIR / "脏数据_销售与费用.xlsx"
OUTPUT_FILE = OUT_DIR / "清洗结果_指标汇总.xlsx"
EXPECTED_FILE = DATA_DIR / "基准指标.json"

checks: list[dict] = []


def add(code: str, item: str, expected, actual, ok: bool, note: str = "") -> None:
    checks.append({
        "编号": code, "核对项": item, "预期": expected, "实际": actual,
        "结果": "通过" if ok else "不通过", "说明": note,
    })
    print(f"[{'PASS' if ok else 'FAIL'}] {code} {item} | 预期={expected} | 实际={actual}"
          + (f" | {note}" if note else ""))


def to_number(value):
    if pd.isna(value):
        return float("nan")
    if isinstance(value, (int, float)):
        return float(value)
    return float(str(value).replace(",", "").replace("，", "").strip())


def money_eq(a, b, tol: float = 0.01) -> bool:
    return abs(float(a) - float(b)) <= tol


def date_kind(value) -> str:
    if not isinstance(value, str):
        return "datetime"
    if "/" in value:
        return "斜杠"
    if "年" in value:
        return "中文"
    if re.fullmatch(r"\d{8}", value):
        return "纯数字"
    if "-" in value:
        return "短横线"
    return "其他"


def main() -> int:
    expected = json.loads(EXPECTED_FILE.read_text(encoding="utf-8"))
    raw_sheets = pd.read_excel(INPUT_FILE, sheet_name=None)
    raw_sales = raw_sheets["销售明细"]
    raw_expense = raw_sheets["费用明细"]

    # ---------- 输入脏数据 ----------
    add("1.1", "输入 sheet 清单", "销售明细/费用明细/字段说明",
        "/".join(raw_sheets.keys()), set(raw_sheets) == {"销售明细", "费用明细", "字段说明"})
    add("1.2", "原始销售明细行数", 39, len(raw_sales), len(raw_sales) == 39)
    add("1.3", "原始费用明细行数", 19, len(raw_expense), len(raw_expense) == 19)
    add("1.4", "销售字段数", 9, len(raw_sales.columns), len(raw_sales.columns) == 9)
    add("1.5", "费用字段数", 6, len(raw_expense.columns), len(raw_expense.columns) == 6)

    sales_date_kinds = {date_kind(v) for v in raw_sales["订单日期"]}
    expense_date_kinds = {date_kind(v) for v in raw_expense["发生日期"]}
    add("1.6", "销售日期格式种类", "5种", f"{len(sales_date_kinds)}种：{sorted(sales_date_kinds)}",
        len(sales_date_kinds) == 5)
    add("1.7", "费用日期格式种类", "5种", f"{len(expense_date_kinds)}种：{sorted(expense_date_kinds)}",
        len(expense_date_kinds) == 5)

    raw_wb = openpyxl.load_workbook(INPUT_FILE, data_only=True)
    raw_ws = raw_wb["销售明细"]
    text_qty = sum(1 for r in range(2, raw_ws.max_row + 1)
                   if raw_ws.cell(row=r, column=5).data_type == "s")
    text_price = sum(1 for r in range(2, raw_ws.max_row + 1)
                     if raw_ws.cell(row=r, column=6).data_type == "s")
    add("1.8", "文本型数字行数（销售）", "4行数量+4行单价", f"{text_qty}行数量、{text_price}行单价",
        text_qty == 4 and text_price == 4)

    wrong_amount = 0
    for _, r in raw_sales.iterrows():
        try:
            qty = to_number(r["数量"])
            price = to_number(r["单价"])
            amount = to_number(r["金额"])
            if pd.isna(amount) or abs(amount - round(qty * price, 2)) > 0.005:
                wrong_amount += 1
        except (TypeError, ValueError):
            wrong_amount += 1
    add("1.9", "金额列错误行数", expected["原始金额错误行数"], wrong_amount,
        wrong_amount == expected["原始金额错误行数"],
        "含0、空值、与数量×单价不符；异常行金额错误在清洗前计入")

    add("1.10", "销售完全重复行数", 3, int(raw_sales.duplicated().sum()),
        int(raw_sales.duplicated().sum()) == 3)
    add("1.11", "费用完全重复行数", 2, int(raw_expense.duplicated().sum()),
        int(raw_expense.duplicated().sum()) == 2)
    raw_sales_no_exact = raw_sales[~raw_sales.duplicated(keep="first")]
    conflict_count = int(raw_sales_no_exact["订单号"].duplicated(keep="first").sum())
    add("1.12", "销售订单号冲突重复行数", 2, conflict_count, conflict_count == 2,
        "剔除完全重复后，同一订单号再次出现")
    add("1.13", "销售关键字段缺失行数", 2,
        int((raw_sales["订单号"].isna() | raw_sales["单价"].isna()).sum()),
        int((raw_sales["订单号"].isna() | raw_sales["单价"].isna()).sum()) == 2)
    add("1.14", "费用关键字段缺失行数", 1, int(raw_expense["金额"].isna().sum()),
        int(raw_expense["金额"].isna().sum()) == 1)
    nonpositive = int(sum(
        (not pd.isna(to_number(q)) and to_number(q) <= 0)
        or (not pd.isna(to_number(p)) and to_number(p) <= 0)
        for q, p in zip(raw_sales["数量"], raw_sales["单价"])
    ))
    add("1.15", "销售数量/单价非正行数", 2, nonpositive, nonpositive == 2)
    add("1.16", "费用负金额行数", 1,
        int(raw_expense["金额"].apply(lambda v: isinstance(v, (int, float)) and v < 0).sum()),
        int(raw_expense["金额"].apply(lambda v: isinstance(v, (int, float)) and v < 0).sum()) == 1)
    add("1.17", "客户/区域缺失行数", "2/2",
        f"{int(raw_sales['客户名称'].isna().sum())}/{int(raw_sales['区域'].isna().sum())}",
        int(raw_sales["客户名称"].isna().sum()) == 2 and int(raw_sales["区域"].isna().sum()) == 2)

    # ---------- 输出结构 ----------
    if not OUTPUT_FILE.exists():
        add("2.0", "输出文件存在", str(OUTPUT_FILE), "缺失", False)
        return finish()

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    expected_sheets = ["指标汇总", "清洗后_销售明细", "清洗后_费用明细", "区域收入汇总",
                       "月度收入汇总", "清洗日志", "异常数据"]
    add("2.1", "输出 sheet 清单", "/".join(expected_sheets), "/".join(wb.sheetnames),
        wb.sheetnames == expected_sheets)

    sales = pd.read_excel(OUTPUT_FILE, sheet_name="清洗后_销售明细")
    expense = pd.read_excel(OUTPUT_FILE, sheet_name="清洗后_费用明细")
    metrics = pd.read_excel(OUTPUT_FILE, sheet_name="指标汇总")
    regional = pd.read_excel(OUTPUT_FILE, sheet_name="区域收入汇总")
    monthly = pd.read_excel(OUTPUT_FILE, sheet_name="月度收入汇总")
    log = pd.read_excel(OUTPUT_FILE, sheet_name="清洗日志")
    anomaly = pd.read_excel(OUTPUT_FILE, sheet_name="异常数据")

    add("2.2", "清洗后销售行数", 30, len(sales), len(sales) == 30)
    add("2.3", "清洗后费用行数", 15, len(expense), len(expense) == 15)
    add("2.4", "清洗后订单号唯一", 30, int(sales["订单号"].nunique()),
        sales["订单号"].nunique() == 30)
    add("2.5", "清洗后费用单号唯一", 15, int(expense["费用单号"].nunique()),
        expense["费用单号"].nunique() == 15)

    def log_value(step: str) -> int:
        rows = log[log["步骤"] == step]
        return int(rows["影响行数"].iloc[0]) if len(rows) else -1

    add("2.6", "日志-销售完全重复删除", 3, log_value("删除完全重复行"),
        int(log[log["数据表"] == "销售明细"]["影响行数"].iloc[2]) == 3)
    sales_log = log[log["数据表"] == "销售明细"].reset_index(drop=True)
    expense_log = log[log["数据表"] == "费用明细"].reset_index(drop=True)
    add("2.7", "日志-销售关键缺失/非正/冲突", "2/2/2",
        f"{sales_log.loc[3, '影响行数']}/{sales_log.loc[4, '影响行数']}/{sales_log.loc[5, '影响行数']}",
        list(sales_log.loc[3:5, "影响行数"]) == [2, 2, 2])
    add("2.8", "日志-费用完全重复/缺失/负金额", "2/1/1",
        f"{expense_log.loc[2, '影响行数']}/{expense_log.loc[3, '影响行数']}/{expense_log.loc[4, '影响行数']}",
        list(expense_log.loc[2:4, "影响行数"]) == [2, 1, 1])
    add("2.9", "日志-金额重算差异行数", 5, log_value("重算金额并核对"),
        log_value("重算金额并核对") == 5)
    add("2.10", "异常数据表行数", 13, len(anomaly), len(anomaly) == 13)
    reason_counts = anomaly["异常原因"].value_counts().to_dict()
    add("2.11", "异常原因分布", "完全重复5/关键缺失3/数量或单价非正2/费用金额非正1/订单号冲突2",
        str(reason_counts),
        reason_counts.get("完全重复", 0) == 5 and reason_counts.get("关键字段缺失", 0) == 3
        and reason_counts.get("数量或单价非正", 0) == 2
        and reason_counts.get("费用金额非正", 0) == 1
        and reason_counts.get("订单号冲突重复", 0) == 2)

    # ---------- 指标核对 ----------
    metric_map = dict(zip(metrics["指标名称"], metrics["指标值"]))
    exp = expected["指标"]
    metric_checks = [
        ("有效订单数", exp["有效订单数"], 0),
        ("销售数量合计", exp["销售数量合计"], 0),
        ("销售收入合计", exp["销售收入合计"], 0.01),
        ("销售成本合计", exp["销售成本合计"], 0.01),
        ("毛利", exp["毛利"], 0.01),
        ("毛利率", exp["毛利率"], 1e-6),
        ("客单价", exp["客单价"], 0.01),
        ("费用合计", exp["费用合计"], 0.01),
        ("费用率", exp["费用率"], 1e-6),
        ("净贡献", exp["净贡献"], 0.01),
    ]
    code = 3
    for name, expected_value, tol in metric_checks:
        actual = metric_map.get(name)
        ok = actual is not None and abs(float(actual) - float(expected_value)) <= tol
        add(f"3.{code}", f"指标-{name}", expected_value, actual, ok)
        code += 1

    add("3.13", "金额重算差异行数", 5, metric_map.get("金额重算差异行数"),
        int(metric_map.get("金额重算差异行数", -1)) == 5)
    add("3.14", "区域收入合计校验", 0.0, metric_map.get("区域收入合计校验"),
        money_eq(0, metric_map.get("区域收入合计校验", 1)))
    add("3.15", "月度收入合计校验", 0.0, metric_map.get("月度收入合计校验"),
        money_eq(0, metric_map.get("月度收入合计校验", 1)))

    # 公式恒等式
    revenue = float(metric_map["销售收入合计"])
    cost = float(metric_map["销售成本合计"])
    gross = float(metric_map["毛利"])
    expense_total = float(metric_map["费用合计"])
    order_count = float(metric_map["有效订单数"])
    identity_ok = (
        money_eq(gross, revenue - cost)
        and money_eq(float(metric_map["毛利率"]), gross / revenue, 1e-6)
        and money_eq(float(metric_map["净贡献"]), gross - expense_total)
        and money_eq(float(metric_map["费用率"]), expense_total / revenue, 1e-6)
        and money_eq(float(metric_map["客单价"]), revenue / order_count)
    )
    add("3.16", "指标公式恒等式", "毛利=收入-成本；净贡献=毛利-费用；率值=分子/收入",
        f"毛利{gross:,.2f}、净贡献{float(metric_map['净贡献']):,.2f}", identity_ok)

    # ---------- 分组汇总 ----------
    actual_regional = regional.set_index("区域")["销售收入"].to_dict()
    expected_regional = {k: round(float(v), 2) for k, v in exp["区域收入"].items()}
    regional_ok = set(actual_regional) == set(expected_regional) and all(
        money_eq(actual_regional[k], expected_regional[k]) for k in expected_regional)
    add("4.1", "区域收入汇总", expected_regional, actual_regional, regional_ok)
    add("4.2", "区域收入合计=销售收入", revenue, round(float(regional["销售收入"].sum()), 2),
        money_eq(regional["销售收入"].sum(), revenue))

    actual_monthly = monthly.set_index("月份")["销售收入"].to_dict()
    expected_monthly = {k: round(float(v), 2) for k, v in exp["月度收入"].items()}
    monthly_ok = set(actual_monthly) == set(expected_monthly) and all(
        money_eq(actual_monthly[k], expected_monthly[k]) for k in expected_monthly)
    add("4.3", "月度收入汇总", expected_monthly, actual_monthly, monthly_ok)
    add("4.4", "月度收入合计=销售收入", revenue, round(float(monthly["销售收入"].sum()), 2),
        money_eq(monthly["销售收入"].sum(), revenue))

    # ---------- 明细质量 ----------
    recalculated = (sales["数量"] * sales["单价"]).round(2)
    amount_ok = bool(((sales["金额"] - recalculated).abs() <= 0.005).all())
    add("5.1", "明细金额=数量×单价", "全部一致", f"不一致{int(((sales['金额'] - recalculated).abs() > 0.005).sum())}行",
        amount_ok)
    numeric_cols = ["数量", "单价", "金额", "单位成本"]
    no_missing = bool(sales[numeric_cols].notna().all().all())
    add("5.2", "数值列无缺失", "0个缺失", f"{int(sales[numeric_cols].isna().sum().sum())}个缺失",
        no_missing)
    add("5.3", "数值列均为数值类型", "int/float",
        "/".join(str(sales[c].dtype) for c in numeric_cols),
        all(pd.api.types.is_numeric_dtype(sales[c]) for c in numeric_cols))
    add("5.4", "数量为整数类型", "int64", str(sales["数量"].dtype),
        pd.api.types.is_integer_dtype(sales["数量"]))
    add("5.5", "订单日期为日期类型且无空值", "datetime64 / 0空值",
        f"{sales['订单日期'].dtype} / {int(sales['订单日期'].isna().sum())}空值",
        pd.api.types.is_datetime64_any_dtype(sales["订单日期"])
        and int(sales["订单日期"].isna().sum()) == 0)
    add("5.6", "费用日期为日期类型且无空值", "datetime64 / 0空值",
        f"{expense['发生日期'].dtype} / {int(expense['发生日期'].isna().sum())}空值",
        pd.api.types.is_datetime64_any_dtype(expense["发生日期"])
        and int(expense["发生日期"].isna().sum()) == 0)
    add("5.7", "客户/区域未填写填充数", "2/2",
        f"{int((sales['客户名称'] == '未填写').sum())}/{int((sales['区域'] == '未填写').sum())}",
        int((sales["客户名称"] == "未填写").sum()) == 2
        and int((sales["区域"] == "未填写").sum()) == 2)

    raw_text = pd.concat([sales["客户名称"], sales["区域"]], ignore_index=True).astype(str)
    whitespace_bad = int((raw_text != raw_text.str.strip()).sum()
                         + raw_text.str.contains("\u3000", regex=False).sum())
    add("5.8", "文本空格清理", 0, whitespace_bad, whitespace_bad == 0)
    add("5.9", "费用金额合计", exp["费用合计"], round(float(expense["金额"].sum()), 2),
        money_eq(expense["金额"].sum(), exp["费用合计"]))

    # ---------- 输出格式 ----------
    ws = wb["清洗后_销售明细"]
    header_ok = all(str(cell.fill.fgColor.rgb).upper().endswith("1F4E78") for cell in ws[1])
    date_fmt = ws.cell(row=2, column=4).number_format
    qty_fmt = ws.cell(row=2, column=5).number_format
    amount_fmt = ws.cell(row=2, column=7).number_format
    add("6.1", "明细表头样式/冻结/筛选", "深蓝表头、A2冻结、自动筛选",
        f"{header_ok}/{ws.freeze_panes}/{bool(ws.auto_filter.ref)}",
        header_ok and ws.freeze_panes == "A2" and bool(ws.auto_filter.ref))
    add("6.2", "明细数字格式", "yyyy-mm-dd / #,##0 / #,##0.00",
        f"{date_fmt} / {qty_fmt} / {amount_fmt}",
        date_fmt == "yyyy-mm-dd" and qty_fmt == "#,##0" and amount_fmt == "#,##0.00")

    ws = wb["指标汇总"]
    metric_rows = {ws.cell(row=r, column=2).value: r for r in range(2, ws.max_row + 1)}
    revenue_fmt = ws.cell(row=metric_rows["销售收入合计"], column=3).number_format
    margin_fmt = ws.cell(row=metric_rows["毛利率"], column=3).number_format
    formula_filled = all(
        str(ws.cell(row=r, column=5).value or "").strip() != ""
        for r in range(2, ws.max_row + 1)
    )
    add("6.3", "指标汇总数字格式", "金额#,##0.00、比率0.00%",
        f"{revenue_fmt} / {margin_fmt}",
        revenue_fmt == "#,##0.00" and margin_fmt == "0.00%")
    add("6.4", "指标计算口径完整", "全部填写", f"{ws.max_row - 1}行，口径齐全={formula_filled}",
        formula_filled and ws.max_row - 1 == 18)

    # 清洗脚本输出的 JSON 与工作簿一致
    metrics_json = json.loads((OUT_DIR / "指标结果.json").read_text(encoding="utf-8"))
    add("6.5", "指标 JSON 与 Excel 一致", exp["销售收入合计"], metrics_json["销售收入合计"],
        money_eq(exp["销售收入合计"], metrics_json["销售收入合计"])
        and money_eq(exp["净贡献"], metrics_json["净贡献"]))

    # ---------- 随机种子可复现 ----------
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    import generate_dirty_data as gen

    def content_sig(df: pd.DataFrame) -> str:
        def norm_cell(value) -> str:
            if value is None:
                return ""
            if isinstance(value, str):
                text = value.replace("\u3000", "").strip()
                try:
                    return f"{float(text):.2f}"
                except ValueError:
                    return text
            if hasattr(value, "strftime"):
                return pd.Timestamp(value).strftime("%Y-%m-%d")
            if pd.isna(value):
                return ""
            if isinstance(value, (int, float)) or hasattr(value, "item"):
                return f"{float(value):.2f}"
            return str(value)

        view = df.copy()
        for col in view.columns:
            view[col] = view[col].map(norm_cell)
        return hashlib.sha256(view.to_csv(index=False).encode("utf-8")).hexdigest()

    sales_base, expense_base = gen.build_base()
    sales_re = gen.dirty_sales(sales_base)
    expense_re = gen.dirty_expenses(expense_base)
    add("6.6", "随机种子可复现-销售脏数据", content_sig(sales_re)[:12],
        content_sig(raw_sales)[:12], content_sig(sales_re) == content_sig(raw_sales),
        "调用 generate_dirty_data.dirty_sales() 重算并与 data/ 中 xlsx 比对")
    add("6.7", "随机种子可复现-费用脏数据", content_sig(expense_re)[:12],
        content_sig(raw_expense)[:12], content_sig(expense_re) == content_sig(raw_expense))
    sales_expected = sales_base.copy()
    for idx in (5, 13):
        sales_expected.loc[idx, "区域"] = "未填写"
    regenerated = gen.compute_metrics(sales_expected, expense_base)
    add("6.8", "随机种子可复现-基准指标", exp["销售收入合计"], regenerated["销售收入合计"],
        money_eq(exp["销售收入合计"], regenerated["销售收入合计"])
        and money_eq(exp["净贡献"], regenerated["净贡献"])
        and int(exp["有效订单数"]) == int(regenerated["有效订单数"]))
    add("6.9", "生成脚本随机种子", 20260115, gen.SEED, gen.SEED == 20260115)

    return finish()


def finish() -> int:
    failed = [c for c in checks if c["结果"] == "不通过"]
    result = {
        "生成时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "Python": sys.version.split()[0],
        "平台": platform.platform(),
        "pandas": pd.__version__,
        "openpyxl": openpyxl.__version__,
        "工作目录": str(CASE_DIR),
        "校验项总数": len(checks),
        "通过": len(checks) - len(failed),
        "不通过": len(failed),
        "校验明细": checks,
    }
    out = OUT_DIR / "校验结果.json"
    out.write_text(json.dumps(result, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    print(f"\n合计 {len(checks)} 项：通过 {result['通过']}，不通过 {len(failed)}")
    print(f"结果已写入：{out}")
    return 0 if not failed else 1


if __name__ == "__main__":
    raise SystemExit(main())
