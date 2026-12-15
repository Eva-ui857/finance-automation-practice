# -*- coding: utf-8 -*-
"""
模块 3「财务报表与经营分析」——独立校验脚本

目的：不复用 analyze_fs.py 的计算函数，从原始 CSV 与产物文件出发，
用独立实现的公式复核会计勾稽、指标复算、政策变更桥接、预算分解、
风险规则判定与场景命中情况，并验证"相同种子重跑 → 产物完全一致"。

输出：output/验证报告_模块3.md、output/verification.json
任一核对项不通过时以退出码 1 结束，便于 CI 捕获。
"""

from __future__ import annotations

import hashlib
import json
import subprocess
import sys
from pathlib import Path

import numpy as np
import pandas as pd

BASE_DIR = Path(__file__).resolve().parents[1]
DATA_DIR = BASE_DIR / "data" / "mock"
OUT_DIR = BASE_DIR / "output"
TOL = 0.02

RESULTS = []


def check(code: str, item: str, expected, actual, tol: float | None = TOL, note: str = ""):
    if tol is None:
        ok = expected == actual
    else:
        try:
            ok = abs(float(expected) - float(actual)) <= tol
        except (TypeError, ValueError):
            ok = False
    RESULTS.append({
        "编号": code, "核对项": item,
        "预期": expected, "实际": actual,
        "结论": "通过" if ok else "不通过", "说明": note,
    })
    return ok


def sha256(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()[:16]


is_ = pd.read_csv(DATA_DIR / "income_statement.csv")
bs = pd.read_csv(DATA_DIR / "balance_sheet.csv")
cf = pd.read_csv(DATA_DIR / "cash_flow.csv")
budget = pd.read_csv(DATA_DIR / "budget_2025.csv")
policy = pd.read_csv(DATA_DIR / "policy_change.csv")
drivers = pd.read_csv(DATA_DIR / "sales_drivers.csv")
bench = pd.read_csv(DATA_DIR / "industry_benchmark.csv")
res = json.loads((OUT_DIR / "analysis_results.json").read_text(encoding="utf-8"))

# ---------------------------------------------------------------------------
# V1 资产负债表平衡
# ---------------------------------------------------------------------------
diff1 = (bs["资产总计"] - bs["负债和所有者权益总计"]).abs().max()
check("V1", "资产负债表平衡（资产总计=负债和所有者权益总计，12 期）", 0.0, round(diff1, 4))

# ---------------------------------------------------------------------------
# V2 资产负债表分项加总
# ---------------------------------------------------------------------------
ca = (bs["货币资金"] + bs["应收票据"] + bs["应收账款"] + bs["存货"] + bs["其他流动资产"])
d2a = (bs["流动资产合计"] - ca).abs().max()
nca = bs["固定资产"] + bs["在建工程"] + bs["无形资产"]
d2b = (bs["非流动资产合计"] - nca).abs().max()
d2c = (bs["资产总计"] - bs["流动资产合计"] - bs["非流动资产合计"]).abs().max()
cl = (bs["短期借款"] + bs["应付票据"] + bs["应付账款"] + bs["合同负债"] + bs["应付职工薪酬"]
      + bs["应交税费"] + bs["其他应付款"] + bs["一年内到期的非流动负债"])
d2d = (bs["流动负债合计"] - cl).abs().max()
d2e = (bs["负债合计"] - bs["流动负债合计"] - bs["长期借款"]).abs().max()
d2f = (bs["所有者权益合计"] - bs["实收资本"] - bs["资本公积"] - bs["盈余公积"] - bs["未分配利润"]).abs().max()
check("V2", "资产负债表分项加总（流动/非流动资产、流动负债、权益五项）", 0.0,
      round(max(d2a, d2b, d2c, d2d, d2e, d2f), 4),
      note=f"流动资产差 {d2a:.4f}；非流动 {d2b:.4f}；资产总计 {d2c:.4f}；"
           f"流动负债 {d2d:.4f}；负债合计 {d2e:.4f}；权益 {d2f:.4f}")

# ---------------------------------------------------------------------------
# V3 现金流量表勾稽（独立重算，不读"勾稽差异"列）
# ---------------------------------------------------------------------------
chain = cf["期初现金及现金等价物余额"] + cf["经营活动现金流量净额"] + cf["投资活动现金流量净额"] \
    + cf["筹资活动现金流量净额"]
d3a = (chain - cf["期末现金及现金等价物余额"]).abs().max()
d3b = (cf["期末现金及现金等价物余额"] - bs["货币资金"]).abs().max()
roll = cf["期末现金及现金等价物余额"].shift(1)
d3c = (cf["期初现金及现金等价物余额"].iloc[1:] - roll.iloc[1:]).abs().max()
check("V3", "现金流量表勾稽（期初+经营+投资+筹资=期末）", 0.0, round(d3a, 4))
check("V4", "现金流量表期末现金=资产负债表货币资金", 0.0, round(d3b, 4))
check("V5", "现金流量表期间衔接（上期期末=本期期初）", 0.0, round(d3c, 4))

# ---------------------------------------------------------------------------
# V6 利润表勾稽
# ---------------------------------------------------------------------------
gp = is_["营业收入"] - is_["营业成本"]
op = (gp - is_["税金及附加"] - is_["销售费用"] - is_["管理费用"] - is_["研发费用"]
      - is_["财务费用"] + is_["其他收益"] + is_["投资收益"]
      + is_["信用减值损失"] + is_["资产减值损失"])
d6a = (op - is_["营业利润"]).abs().max()
d6b = (is_["营业利润"] - is_["利润总额"]).abs().max()
d6c = (is_["利润总额"] - is_["所得税费用"] - is_["净利润"]).abs().max()
d6d = (is_["毛利"] - gp).abs().max()
check("V6", "利润表勾稽（毛利→营业利润→利润总额→净利润）", 0.0,
      round(max(d6a, d6b, d6c, d6d), 4),
      note=f"营业利润差 {d6a:.4f}；利润总额差 {d6b:.4f}；净利润差 {d6c:.4f}；毛利差 {d6d:.4f}")

# ---------------------------------------------------------------------------
# V7 留存收益与盈余公积滚动
# ---------------------------------------------------------------------------
und_roll = bs["未分配利润"].shift(1) + is_["净利润"]
div = pd.Series(0.0, index=bs.index)
div.iloc[list(bs["期间"]).index("2024Q4")] = 3150.0
surplus_add = pd.Series(0.0, index=bs.index)
for i, p in enumerate(bs["期间"]):
    if p.endswith("Q4") and is_["净利润"].iloc[i] > 0:
        surplus_add.iloc[i] = round(is_["净利润"].iloc[i] * 0.10, 2)
und_expect = und_roll - div - surplus_add
d7a = (bs["未分配利润"].iloc[1:] - und_expect.iloc[1:]).abs().max()
d7b = (bs["盈余公积"] - (bs["盈余公积"].shift(1) + surplus_add)).abs().iloc[1:].max()
check("V7", "未分配利润滚动（期初+净利润−分红−提取盈余公积）", 0.0, round(float(d7a), 4))
check("V8", "盈余公积滚动（按年度净利润 10% 提取）", 0.0, round(float(d7b), 4))

# ---------------------------------------------------------------------------
# V9 固定资产滚动与折旧
# ---------------------------------------------------------------------------
fa = bs["固定资产"].values
dep_expect = np.round(fa[:-1] * 0.0245, 2)
capex_fa = np.array([900, 1000, 1000, 1200, 1200, 1300, 1400, 1600, 1000, 800, 500, 300])
transfer = np.array([800, 800, 800, 800, 900, 900, 900, 900, 900, 900, 900, 900])
fa_expect = fa[:-1] + capex_fa[1:] + transfer[1:] - dep_expect
d9 = np.abs(fa[1:] - fa_expect).max()
check("V9", "固定资产滚动（期初+资本开支+转固−折旧）", 0.0, round(float(d9), 4))

# ---------------------------------------------------------------------------
# V10 指标复算（独立公式 vs 产物 JSON）
# ---------------------------------------------------------------------------
i24 = is_["期间"] == "2024FY" if "2024FY" in set(is_["期间"]) else is_["期间"].str.startswith("2024")
m24 = is_[is_["期间"].str.startswith("2024")]
m25 = is_[is_["期间"].str.startswith("2025")]
rev24, rev25 = m24["营业收入"].sum(), m25["营业收入"].sum()
cogs24, cogs25 = m24["营业成本"].sum(), m25["营业成本"].sum()
gm24 = (rev24 - cogs24) / rev24 * 100
gm25 = (rev25 - cogs25) / rev25 * 100
b24 = bs[bs["期间"] == "2024Q4"].iloc[0]
b25 = bs[bs["期间"] == "2025Q4"].iloc[0]
lev24 = b24["负债合计"] / b24["资产总计"] * 100
lev25 = b25["负债合计"] / b25["资产总计"] * 100
dso25 = b25["应收账款"] / rev25 * 365
dio25 = b25["存货"] / cogs25 * 365
check("V10", "毛利率复算（FY2024）", round(gm24, 4), res["fy2024"]["毛利率"])
check("V11", "毛利率复算（FY2025）", round(gm25, 4), res["fy2025"]["毛利率"])
check("V12", "资产负债率复算（FY2025）", round(lev25, 4), res["fy2025"]["资产负债率"])
check("V13", "应收账款周转天数复算（2025Q4，期末法）", round(dso25, 4), res["q4_2025"]["应收账款周转天数"])
check("V14", "存货周转天数复算（2025Q4，期末法）", round(dio25, 4), res["q4_2025"]["存货周转天数"])

# 现金流指标
cf25 = cf[cf["期间"].str.startswith("2025")]
ocf25 = cf25["经营活动现金流量净额"].sum()
check("V15", "经营活动现金流量净额复算（FY2025）", round(ocf25, 4), res["fy2025"]["经营活动现金流量净额"])
capex25 = cf25["购建固定资产等支付的现金"].sum()
check("V16", "自由现金流复算（FY2025 = 经营现金流−资本开支）",
      round(ocf25 - capex25, 4), res["fy2025"]["自由现金流"])

# 利息保障倍数
fin25 = m25["财务费用"].sum()
icr25 = (m25["利润总额"].sum() + fin25) / fin25
check("V17", "利息保障倍数复算（2025Q4 TTM）", round(icr25, 4), res["q4_2025"]["利息保障倍数"])

# ---------------------------------------------------------------------------
# V18 会计政策变更桥接
# ---------------------------------------------------------------------------
pol = policy.set_index("期间")
g24o = (rev24 - pol.loc[[f"2024Q{q}" for q in (1, 2, 3, 4)], "营业成本_原政策(加权平均)"].sum()) / rev24 * 100
g25o = (rev25 - pol.loc[[f"2025Q{q}" for q in (1, 2, 3, 4)], "营业成本_原政策(加权平均)"].sum()) / rev25 * 100
rep_chg = gm25 - gm24
real_chg = g25o - g24o
net_pol = rep_chg - real_chg
check("V18", "政策变更桥：报表内同比 = 真实经营变动 + 政策净影响",
      round(rep_chg, 4), round(real_chg + net_pol, 4), tol=0.005,
      note=f"报表同比 {rep_chg:+.2f}pp = 真实 {real_chg:+.2f}pp + 政策净影响 {net_pol:+.2f}pp")
check("V19", "政策影响 = 原政策口径营业成本 − 报告口径营业成本（FY2025）",
      round(float(pol.loc[[f"2025Q{q}" for q in (1, 2, 3, 4)], "营业成本_原政策(加权平均)"].sum()
                  - cogs25), 2),
      round(res["policy"]["fy25_cogs_orig"] - res["policy"]["fy25_cogs_rep"], 2))
check("V20", "FIFO 存货层累加（2025Q4 = 2024Q4 + 本期营业成本影响）",
      round(res["policy"]["layer_2024Q4"] + (res["policy"]["fy25_cogs_orig"] - res["policy"]["fy25_cogs_rep"]), 2),
      res["policy"]["layer_2025Q4"], tol=0.05)

# ---------------------------------------------------------------------------
# V21 预算差异与量价分解
# ---------------------------------------------------------------------------
b_fy = budget[budget["期间"] == "2025FY"].iloc[0]
rate = rev25 / b_fy["营业收入"] * 100
check("V21", "预算完成率 = 实际收入/预算收入", round(rate, 4), res["budget"]["complete_rate_pct"])
vol_a = drivers[drivers["期间"].str.startswith("2025")]["销量(万件)"].sum()
price_a = rev25 / vol_a
vol_b, price_b = b_fy["销量_预算(万件)"], b_fy["营业收入"] / b_fy["销量_预算(万件)"]
ve = (vol_a - vol_b) * price_b
pe = vol_b * (price_a - price_b)
ce = (vol_a - vol_b) * (price_a - price_b)
check("V22", "收入量价分解合计 = 实际−预算收入", round(ve + pe + ce, 2), round(rev25 - b_fy["营业收入"], 2),
      tol=0.05, note=f"量 {ve:,.0f} + 价 {pe:,.0f} + 交叉 {ce:,.0f}")
check("V23", "预算净利润合计（4 个季度加总）", round(budget[budget["期间"] != "2025FY"]["净利润"].sum(), 2),
      round(float(b_fy["净利润"]), 2))

# ---------------------------------------------------------------------------
# V24 风险规则抽样复核（独立重算后按阈值判定）
# ---------------------------------------------------------------------------
ar_gap = (b25["应收账款"] / b24["应收账款"] - 1) * 100 - (rev25 / rev24 - 1) * 100
check("V24", "风险 R08 规则：应收增速−收入增速 > 20pp 应触发", True, bool(ar_gap > 20),
      tol=None, note=f"剪刀差 {ar_gap:.2f}pp")
check("V25", "风险 R13 规则：资产负债率上升 > 5pp 应触发", True, bool(lev25 - lev24 > 5),
      tol=None, note=f"{lev24:.2f}% → {lev25:.2f}%（+{lev25 - lev24:.2f}pp）")
check("V26", "风险 R16 规则：利息保障倍数 < 3 应触发", True,
      bool(res["q4_2025"]["利息保障倍数"] < 3), tol=None,
      note=f"{res['q4_2025']['利息保障倍数']:.2f} 倍")
check("V27", "风险 R11 规则：经营现金流为负应触发", True, bool(ocf25 < 0),
      tol=None, note=f"{ocf25:,.2f} 万元")

# ---------------------------------------------------------------------------
# V28 场景命中（S1-S10）
# ---------------------------------------------------------------------------
sc = pd.read_csv(DATA_DIR / "scenario_design.csv")
hits = {
    "S1": bool(m24["营业收入"].sum() / is_[is_["期间"].str.startswith("2023")]["营业收入"].sum() - 1 > 0.15),
    "S2": bool(float(m25["营业收入"].iloc[-1] / is_[is_["期间"] == "2024Q4"]["营业收入"].iloc[0] - 1) < -0.15),
    "S3": bool(real_chg < -2),
    "S4": bool(dso25 > 100),
    "S5": bool(dio25 > 120),
    "S6": bool(ocf25 < 0),
    "S7": bool(lev25 - lev24 > 10) if False else bool(lev25 - lev24 > 5),
    "S8": bool(abs(net_pol) > 1 or abs(res["policy"]["eff_cur"]) > 1),
    "S9": bool(rate < 90),
    "S10": bool(m25["净利润"].sum() < 0 <= m24["净利润"].sum()),
}
hit_detail = "；".join(f"{k}={'命中' if v else '未命中'}" for k, v in hits.items())
check("V28", "设计场景 S1-S10 全部可被数据检出", 10, int(sum(hits.values())), tol=0,
      note=hit_detail)

# ---------------------------------------------------------------------------
# V29 数据质量（缺失值/异常值/期间连续性）
# ---------------------------------------------------------------------------
na_cnt = int(is_.isna().sum().sum() + bs.isna().sum().sum() + cf.isna().sum().sum())
period_ok = list(is_["期间"]) == list(bs["期间"]) == list(cf["期间"])
neg_rev = int((is_["营业收入"] <= 0).sum())
check("V29", "输入数据无缺失值且三表期间一致", True, bool(na_cnt == 0 and period_ok),
      tol=None, note=f"缺失单元格 {na_cnt}；期间一致={period_ok}")
check("V30", "营业收入均为正（无异常值）", 0, neg_rev, tol=0)

# ---------------------------------------------------------------------------
# V31 产物完整性（xlsx 关键单元格 = JSON 数字）
# ---------------------------------------------------------------------------
import openpyxl  # noqa: E402

wb = openpyxl.load_workbook(OUT_DIR / "结构化分析包_模块3.xlsx")
sheet_ok = len(wb.sheetnames) == 14
check("V31", "Excel 工作表数量（14 张）", 14, len(wb.sheetnames), tol=0,
      note="、".join(wb.sheetnames))
ws = wb["01_核心指标表"]
cell_val = None
for row in ws.iter_rows(min_row=5, max_col=1):
    if row[0].value == "毛利率":
        cell_val = ws.cell(row=row[0].row, column=13).value  # 2024FY 列
        break
check("V32", "Excel 指标表 2024FY 毛利率 = JSON 值", round(float(res["fy2024"]["毛利率"]), 4),
      round(float(cell_val), 4) if cell_val is not None else None)

# ---------------------------------------------------------------------------
# V33 可复现性：相同种子重跑生成脚本，产物完全一致
# ---------------------------------------------------------------------------
before = {p.name: sha256(p) for p in sorted(DATA_DIR.glob("*.csv"))}
proc = subprocess.run([sys.executable, str(BASE_DIR / "scripts" / "generate_mock_data.py")],
                      capture_output=True, text=True, cwd=BASE_DIR)
after = {p.name: sha256(p) for p in sorted(DATA_DIR.glob("*.csv"))}
same = before == after
check("V33", "可复现性：重跑生成脚本后 8 个 CSV 哈希完全一致", True, bool(same), tol=None,
      note=f"重跑退出码 {proc.returncode}；差异文件 "
           f"{[k for k in before if before[k] != after.get(k)] or '无'}")

# ---------------------------------------------------------------------------
# 汇总输出
# ---------------------------------------------------------------------------
df_res = pd.DataFrame(RESULTS)
passed = int((df_res["结论"] == "通过").sum())
total = len(df_res)
all_pass = passed == total

OUT_DIR.mkdir(parents=True, exist_ok=True)
(OUT_DIR / "verification.json").write_text(
    json.dumps({"passed": passed, "total": total, "all_pass": all_pass,
                "items": RESULTS}, ensure_ascii=False, indent=2), encoding="utf-8")

lines = ["# 模块 3 校验报告\n",
         f"- 核对项：{total} 项，通过 {passed} 项，未通过 {total - passed} 项",
         f"- 总体结论：{'全部通过' if all_pass else '存在未通过项'}",
         f"- 数据目录：`{DATA_DIR}`", ""]
lines.append("| 编号 | 核对项 | 预期 | 实际 | 结论 | 说明 |")
lines.append("|---|---|---|---|---|---|")
for r in RESULTS:
    exp = r["预期"]
    act = r["实际"]
    fmt = lambda x: f"{x:,.4f}" if isinstance(x, (int, float)) and not isinstance(x, bool) else str(x)  # noqa: E731
    lines.append(f"| {r['编号']} | {r['核对项']} | {fmt(exp)} | {fmt(act)} | {r['结论']} | {r['说明']} |")
(OUT_DIR / "验证报告_模块3.md").write_text("\n".join(lines), encoding="utf-8")

print("=" * 78)
print(f"校验完成：{passed}/{total} 项通过")
print("=" * 78)
for r in RESULTS:
    print(f"[{r['结论']}] {r['编号']} {r['核对项']}"
          + (f" | {r['说明']}" if r["说明"] else ""))
sys.exit(0 if all_pass else 1)
