#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""模块 4 案例核对脚本（只读数据包，复算 + 溯源 + 结构检查）。

用法：
    python scripts/verify_report.py

依赖：openpyxl（读取数字溯源表）。
输出：outputs/核对结果.json；终端打印 PASS/FAIL。
"""

from __future__ import annotations

import csv
import json
import re
import sys
from datetime import datetime, timezone
from pathlib import Path

try:
    import openpyxl
except ImportError:  # pragma: no cover
    print("缺少 openpyxl：请先执行 pip install openpyxl", file=sys.stderr)
    sys.exit(2)

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data" / "module3_data"
TRACE = ROOT / "data" / "module3_outputs" / "数字溯源表.xlsx"
REPORT = ROOT / "outputs" / "经营分析报告_模块4.md"
EXPECTED = ROOT / "calculations" / "expected_metrics.csv"
RESULT = ROOT / "outputs" / "核对结果.json"


def load(name: str) -> list[dict]:
    with open(DATA / name, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def f(x) -> float:
    return float(str(x).replace(",", ""))


def g(rows: list[dict], key: str, period: str) -> float:
    for r in rows:
        if r.get("期间") == period:
            return f(r[key])
    raise KeyError(f"{period} {key}")


def compute() -> dict[str, float]:
    p = load("01_利润表.csv")
    b = load("02_资产负债表.csv")
    c = load("03_现金流量表.csv")
    q = load("04_季度收入.csv")
    ce = load("05_成本费用拆分.csv")
    rev = load("07_收入拆分.csv")
    imp = load("08_减值明细.csv")
    wc = load("09_应收存货与周转.csv")
    risk = load("10_风险明细.csv")
    warn = load("11_预警阈值.csv")
    pol_rows = load("12_政策变更桥.csv")
    bud_rows = load("13_预算与实际.csv")

    out: dict[str, float] = {}

    def year_sum(rows, key, year):
        return sum(f(r[key]) for r in rows if r["期间"].startswith(str(year)))

    rev24 = year_sum(p, "营业收入", 2024)
    rev25 = year_sum(p, "营业收入", 2025)
    cost24 = year_sum(p, "营业成本", 2024)
    cost25 = year_sum(p, "营业成本", 2025)
    np24 = year_sum(p, "净利润", 2024)
    np25 = year_sum(p, "净利润", 2025)
    pe24 = sum(f(r["销售费用"]) + f(r["管理费用"]) + f(r["研发费用"]) for r in p if r["期间"].startswith("2024"))
    pe25 = sum(f(r["销售费用"]) + f(r["管理费用"]) + f(r["研发费用"]) for r in p if r["期间"].startswith("2025"))
    ocf24 = year_sum(c, "经营活动现金流量净额", 2024)
    ocf25 = year_sum(c, "经营活动现金流量净额", 2025)
    capex25 = year_sum(c, "购建固定资产等支付的现金", 2025)

    out["rev24"] = round(rev24, 2)
    out["rev25"] = round(rev25, 2)
    out["gm24"] = round((1 - cost24 / rev24) * 100, 4)
    out["gm25"] = round((1 - cost25 / rev25) * 100, 4)
    out["np24"] = round(np24, 2)
    out["np25"] = round(np25, 2)
    out["per24"] = round(pe24 / rev24 * 100, 4)
    out["per25"] = round(pe25 / rev25 * 100, 4)
    out["pe_abs24"] = round(pe24, 2)
    out["pe_abs25"] = round(pe25, 2)
    out["ocf24"] = round(ocf24, 2)
    out["ocf25"] = round(ocf25, 2)

    out["debt_ratio24"] = round(g(b, "负债合计", "2024Q4") / g(b, "资产总计", "2024Q4") * 100, 4)
    out["debt_ratio25"] = round(g(b, "负债合计", "2025Q4") / g(b, "资产总计", "2025Q4") * 100, 4)
    out["ar_days24"] = round(g(b, "应收账款", "2024Q4") / rev24 * 365, 2)
    out["ar_days25"] = round(g(b, "应收账款", "2025Q4") / rev25 * 365, 2)
    out["inv_days24"] = round(g(b, "存货", "2024Q4") / cost24 * 365, 2)
    out["inv_days25"] = round(g(b, "存货", "2025Q4") / cost25 * 365, 2)
    out["ap_days24"] = round(g(b, "应付账款", "2024Q4") / cost24 * 365, 2)
    out["ap_days25"] = round(g(b, "应付账款", "2025Q4") / cost25 * 365, 2)
    out["ccc24"] = g(wc, "现金转换周期", "2024Q4")
    out["ccc25"] = g(wc, "现金转换周期", "2025Q4")
    out["wc24"] = round(g(b, "应收账款", "2024Q4") + g(b, "存货", "2024Q4") - g(b, "应付账款", "2024Q4"), 2)
    out["wc25"] = round(g(b, "应收账款", "2025Q4") + g(b, "存货", "2025Q4") - g(b, "应付账款", "2025Q4"), 2)
    out["wc_inc"] = round(out["wc25"] - out["wc24"], 2)
    out["ibd24"] = g(b, "短期借款", "2024Q4") + g(b, "长期借款", "2024Q4") + g(b, "一年内到期的非流动负债", "2024Q4")
    out["ibd25"] = g(b, "短期借款", "2025Q4") + g(b, "长期借款", "2025Q4") + g(b, "一年内到期的非流动负债", "2025Q4")
    out["short_share25"] = round((g(b, "短期借款", "2025Q4") + g(b, "一年内到期的非流动负债", "2025Q4")) / out["ibd25"] * 100, 4)
    out["cash_short25"] = round(g(b, "货币资金", "2025Q4") / (g(b, "短期借款", "2025Q4") + g(b, "一年内到期的非流动负债", "2025Q4")), 4)
    out["quick25"] = round((g(b, "流动资产合计", "2025Q4") - g(b, "存货", "2025Q4")) / g(b, "流动负债合计", "2025Q4"), 4)
    out["current25"] = round(g(b, "流动资产合计", "2025Q4") / g(b, "流动负债合计", "2025Q4"), 4)
    out["fcf25"] = round(ocf25 - capex25, 2)

    pol = {r["项目"]: f(r["数值"]) for r in pol_rows}
    out["pol_true"] = pol["真实经营变动（2025 原政策 − 2024 原政策）"]
    out["pol_net"] = pol["政策变更净影响（本期 − 基期）"]
    out["pol_res"] = pol["报表内同比变动（2025 报告 − 2024 重述）"]
    out["pol_cross"] = pol["跨期直接比较差异（2025 报告 − 2024 原披露，口径不可比）"]

    bud = {(r["指标"], r["期间"]): r for r in bud_rows}
    out["bud_rev"] = f(bud[("营业收入(万元)", "2025FY")]["完成率(%)"])
    out["bud_np"] = f(bud[("净利润(万元)", "2025FY")]["完成率(%)"])
    out["bud_vol"] = f(bud[("销量(万件)", "2025FY")]["完成率(%)"])
    out["bud_price"] = f(bud[("平均单价(元/件)", "2025FY")]["完成率(%)"])
    out["vol_eff"] = f(bud[("量价分解-销量影响(万元)", "2025FY")]["差异额"])
    out["price_eff"] = f(bud[("量价分解-单价影响(万元)", "2025FY")]["差异额"])
    out["cross_eff"] = f(bud[("量价分解-交叉影响(万元)", "2025FY")]["差异额"])

    out["risk_n"] = float(len(risk))
    out["risk_high"] = float(sum(1 for r in risk if r["等级"] == "高"))
    out["risk_mid"] = float(sum(1 for r in risk if r["等级"] == "中"))
    out["warn_yes"] = float(sum(1 for r in warn if r["是否触发"] == "是"))

    cust25 = {r["项目"]: f(r["占比(%)"]) for r in rev if r["拆分维度"] == "按客户" and r["期间"] == "2025FY"}
    out["top1_25"] = cust25["客户甲（第一大）"]
    out["top5_25"] = round(sum(v for k, v in cust25.items() if k != "其他客户"), 1)
    out["imp_total"] = round(sum(f(r["减值金额(万元)"]) for r in imp if r["资产类别"] != "合计"), 2)
    out["imp_ratio25"] = round(out["imp_total"] / rev25 * 100, 4)

    rev23 = year_sum(p, "营业收入", 2023)
    np23 = year_sum(p, "净利润", 2023)
    ocf23 = year_sum(c, "经营活动现金流量净额", 2023)
    cost23 = year_sum(p, "营业成本", 2023)
    out["rev23"] = round(rev23, 2)
    out["np23"] = round(np23, 2)
    out["ocf23"] = round(ocf23, 2)
    out["gm23"] = round((1 - cost23 / rev23) * 100, 4)

    qmap = {r["季度"]: r for r in q}
    for key, quarter in [("q1_yoy", "2025Q1"), ("q2_yoy", "2025Q2"), ("q3_yoy", "2025Q3"), ("q4_yoy", "2025Q4")]:
        prev = str(int(quarter[:4]) - 1) + quarter[4:]
        out[key] = round((f(qmap[quarter]["营业收入"]) / f(qmap[prev]["营业收入"]) - 1) * 100, 4)

    out["vol25"] = round(sum(f(r["销量(万件)"]) for r in q if r["季度"].startswith("2025")), 1)
    out["vol24"] = round(sum(f(r["销量(万件)"]) for r in q if r["季度"].startswith("2024")), 1)
    return out


def load_expected() -> list[dict]:
    with open(EXPECTED, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def table_issues(text: str) -> list[tuple]:
    lines = text.splitlines()
    issues = []
    i = 0
    while i < len(lines):
        if lines[i].strip().startswith("|") and i + 1 < len(lines) and re.match(r"^\s*\|[\s\-:|]+\|\s*$", lines[i + 1]):
            n = lines[i].count("|")
            j = i
            while j < len(lines) and lines[j].strip().startswith("|"):
                if lines[j].count("|") != n:
                    issues.append((j + 1, lines[j].count("|"), n))
                j += 1
            i = j
        else:
            i += 1
    return issues


def main() -> int:
    report = REPORT.read_text(encoding="utf-8")
    wb = openpyxl.load_workbook(TRACE, data_only=True)
    ws = wb["数字溯源"]
    trace_ids = {r[0] for r in ws.iter_rows(min_row=2, values_only=True) if r[0]}

    actual = compute()
    expected = load_expected()
    items = []
    passed = 0
    for row in expected:
        key = row["key"]
        exp = float(row["数据包值"])
        tol = float(row["容差"])
        got = actual.get(key)
        ok = got is not None and abs(got - exp) <= max(tol, abs(exp) * 1e-6)
        if ok:
            passed += 1
        items.append({"key": key, "指标": row["指标名称"], "复算值": got, "数据包值": exp, "结果": "通过" if ok else "未通过"})

    t_ids = re.findall(r"T\d{4}", report)
    missing_t = sorted({t for t in t_ids if t not in trace_ids})
    chapters = re.findall(r"^## (\d)\. ", report, re.M)
    issues = table_issues(report)
    q4_ok = "2025Q4 期末单季口径" in report
    full_year_absent = ("32.35" not in report) and ("60.70" not in report)
    policy_ok = all(x in report for x in ["-2.72", "-3.53", "0.81"])
    structure_ok = chapters == ["1", "2", "3", "4", "5", "6"]

    status = "PASS" if (passed == len(expected) and not missing_t and structure_ok and not issues and q4_ok and full_year_absent and policy_ok) else "FAIL"
    result = {
        "status": status,
        "generated_at": datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds"),
        "metrics": {"total": len(expected), "passed": passed, "failed": len(expected) - passed, "items": items},
        "report": {
            "path": str(REPORT.relative_to(ROOT)),
            "t_ids_total": len(t_ids),
            "t_ids_unique": len(set(t_ids)),
            "missing_t_ids": missing_t,
            "chapters": chapters,
            "structure_ok": structure_ok,
            "table_issues": issues,
            "q4_customer_caliber_present": q4_ok,
            "full_year_caliber_absent": full_year_absent,
            "policy_bridge_tokens_present": policy_ok,
        },
    }
    RESULT.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

    print("=" * 64)
    print("模块 4 报告核对")
    print("=" * 64)
    print(f"数字复算：{passed}/{len(expected)} 通过")
    print(f"T 编号：{len(t_ids)} 个（唯一 {len(set(t_ids))}），缺失 {len(missing_t)}")
    print(f"六章结构：{'通过' if structure_ok else '未通过'}（{chapters}）")
    print(f"客户 Q4 口径：{'存在' if q4_ok else '缺失'}；全年加权数值：{'未出现' if full_year_absent else '出现'}")
    print(f"政策桥 -2.72/-3.53/0.81：{'存在' if policy_ok else '缺失'}")
    print(f"表格列数异常：{len(issues)}")
    print(f"总体：{status}")
    print(f"结果文件：{RESULT.relative_to(ROOT)}")
    if status != "PASS":
        for it in items:
            if it["结果"] != "通过":
                print(f"  失败：{it['key']} 复算 {it['复算值']} vs 数据包 {it['数据包值']}")
        if missing_t:
            print("  缺失 T：", ", ".join(missing_t))
    return 0 if status == "PASS" else 1


if __name__ == "__main__":
    raise SystemExit(main())
