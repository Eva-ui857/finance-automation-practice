# -*- coding: utf-8 -*-
"""
模块 3 数据包构建脚本（可追溯数据包）

输入：data/mock/*.csv（三表 + 预算 + 基准 + 政策 + 量价）、output/结构化分析包_模块3.xlsx 与 .md
输出：data-package/ 下的清单、假设、三表、辅助表、指标说明、溯源表与覆盖检查

说明：所有数据均为模拟数据；本脚本不引入任何外部真实数据。
"""

from __future__ import annotations

import csv
import json
import re
import shutil
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parents[1]
SRC = BASE / "data" / "mock"
OUT = BASE / "output"
PKG = BASE / "data-package"
for sub in ("gaps", "statements", "auxiliary", "metrics", "module3", "scripts"):
    (PKG / sub).mkdir(parents=True, exist_ok=True)

SEED = json.loads((SRC / "generation_params.json").read_text(encoding="utf-8"))["random_seed"]

is_ = pd.read_csv(SRC / "income_statement.csv")
bs = pd.read_csv(SRC / "balance_sheet.csv")
cf = pd.read_csv(SRC / "cash_flow.csv")
budget = pd.read_csv(SRC / "budget_2025.csv")
bench = pd.read_csv(SRC / "industry_benchmark.csv")
policy = pd.read_csv(SRC / "policy_change.csv")
drivers = pd.read_csv(SRC / "sales_drivers.csv")
scen = pd.read_csv(SRC / "scenario_design.csv")

PERIODS = list(is_["期间"])
IDX = {p: i for i, p in enumerate(PERIODS)}

# ---------------------------------------------------------------------------
# 基础计算
# ---------------------------------------------------------------------------
def ann(col: str, year: str) -> float:
    return float(is_[is_["期间"].str.startswith(year)][col].sum())


def bal(col: str, p: str) -> float:
    return float(bs[bs["期间"] == p][col].iloc[0])


def debt(p: str) -> float:
    r = bs[bs["期间"] == p].iloc[0]
    return float(r["短期借款"] + r["长期借款"] + r["一年内到期的非流动负债"])


rev24, rev25 = ann("营业收入", "2024"), ann("营业收入", "2025")
cogs24, cogs25 = ann("营业成本", "2024"), ann("营业成本", "2025")
ni24, ni25 = ann("净利润", "2024"), ann("净利润", "2025")
gm24, gm25 = (rev24 - cogs24) / rev24 * 100, (rev25 - cogs25) / rev25 * 100
ocf24 = float(cf[cf["期间"].str.startswith("2024")]["经营活动现金流量净额"].sum())
ocf25 = float(cf[cf["期间"].str.startswith("2025")]["经营活动现金流量净额"].sum())
capex25 = float(cf[cf["期间"].str.startswith("2025")]["购建固定资产等支付的现金"].sum())
capex24 = float(cf[cf["期间"].str.startswith("2024")]["购建固定资产等支付的现金"].sum())
fcf25 = ocf25 - capex25
lev24 = bal("负债合计", "2024Q4") / bal("资产总计", "2024Q4") * 100
lev25 = bal("负债合计", "2025Q4") / bal("资产总计", "2025Q4") * 100
d24, d25 = debt("2024Q4"), debt("2025Q4")
dso24, dso25 = bal("应收账款", "2024Q4") / rev24 * 365, bal("应收账款", "2025Q4") / rev25 * 365
dio24, dio25 = bal("存货", "2024Q4") / cogs24 * 365, bal("存货", "2025Q4") / cogs25 * 365
dpo24, dpo25 = bal("应付账款", "2024Q4") / cogs24 * 365, bal("应付账款", "2025Q4") / cogs25 * 365
ccc24, ccc25 = dso24 + dio24 - dpo24, dso25 + dio25 - dpo25
wc24 = bal("应收账款", "2024Q4") + bal("存货", "2024Q4") - bal("应付账款", "2024Q4")
wc25 = bal("应收账款", "2025Q4") + bal("存货", "2025Q4") - bal("应付账款", "2025Q4")
exp24 = float(is_[is_["期间"].str.startswith("2024")][["销售费用", "管理费用", "研发费用"]].sum().sum())
exp25 = float(is_[is_["期间"].str.startswith("2025")][["销售费用", "管理费用", "研发费用"]].sum().sum())
fin25 = float(is_[is_["期间"].str.startswith("2025")]["财务费用"].sum())
fin24 = float(is_[is_["期间"].str.startswith("2024")]["财务费用"].sum())
imp25 = abs(float(is_[is_["期间"].str.startswith("2025")][["信用减值损失", "资产减值损失"]].sum().sum()))
imp24 = abs(float(is_[is_["期间"].str.startswith("2024")][["信用减值损失", "资产减值损失"]].sum().sum()))
cr25 = abs(float(is_[is_["期间"].str.startswith("2025")]["信用减值损失"].sum()))
as25 = abs(float(is_[is_["期间"].str.startswith("2025")]["资产减值损失"].sum()))
eq24 = (bal("所有者权益合计", "2023Q4") + bal("所有者权益合计", "2024Q4")) / 2
eq25 = (bal("所有者权益合计", "2024Q4") + bal("所有者权益合计", "2025Q4")) / 2
roa25 = ni25 / ((bal("资产总计", "2024Q4") + bal("资产总计", "2025Q4")) / 2) * 100
ca25, cl25 = bal("流动资产合计", "2025Q4"), bal("流动负债合计", "2025Q4")
ca24, cl24 = bal("流动资产合计", "2024Q4"), bal("流动负债合计", "2024Q4")
qr24 = (ca24 - bal("存货", "2024Q4")) / cl24
qr25 = (ca25 - bal("存货", "2025Q4")) / cl25
cash_short = bal("货币资金", "2025Q4") / (bal("短期借款", "2025Q4") + bal("一年内到期的非流动负债", "2025Q4"))
short25 = (bal("短期借款", "2025Q4") + bal("一年内到期的非流动负债", "2025Q4")) / d25 * 100
short24 = (bal("短期借款", "2024Q4") + bal("一年内到期的非流动负债", "2024Q4")) / d24 * 100
icr25 = (ann("利润总额", "2025") + fin25) / fin25
icr24 = (ann("利润总额", "2024") + fin24) / fin24
rate25 = rev25 / float(budget[budget["期间"] == "2025FY"]["营业收入"].iloc[0]) * 100

# 政策桥
pol = policy.set_index("期间")
g24o = (rev24 - float(pol.loc[[f"2024Q{q}" for q in (1, 2, 3, 4)], "营业成本_原政策(加权平均)"].sum())) / rev24 * 100
g25o = (rev25 - float(pol.loc[[f"2025Q{q}" for q in (1, 2, 3, 4)], "营业成本_原政策(加权平均)"].sum())) / rev25 * 100
chg_rep, chg_real = gm25 - gm24, g25o - g24o
eff_cur, eff_base = gm25 - g25o, gm24 - g24o
net_policy = chg_rep - chg_real
cross_period = gm25 - g24o
layer24 = float(pol.loc["2024Q4", "期末存货_FIFO层"])
layer25 = float(pol.loc["2025Q4", "期末存货_FIFO层"])
cogs_eff25 = float(pol.loc[[f"2025Q{q}" for q in (1, 2, 3, 4)], "营业成本_原政策(加权平均)"].sum()) - cogs25

# 量价分解
b_fy = budget[budget["期间"] == "2025FY"].iloc[0]
vol_a = float(drivers[drivers["期间"].str.startswith("2025")]["销量(万件)"].sum())
vol_b = float(b_fy["销量_预算(万件)"])
price_a, price_b = rev25 / vol_a, float(b_fy["营业收入"]) / vol_b
vol_eff = (vol_a - vol_b) * price_b
pri_eff = vol_b * (price_a - price_b)
cross_eff = (vol_a - vol_b) * (price_a - price_b)

top5_24 = float((drivers[drivers["期间"].str.startswith("2024")].set_index("期间")["前五大客户收入占比(%)"]
                 * drivers[drivers["期间"].str.startswith("2024")].set_index("期间")["营业收入"]).sum() / rev24)
top1_24 = float((drivers[drivers["期间"].str.startswith("2024")].set_index("期间")["第一大客户收入占比(%)"]
                 * drivers[drivers["期间"].str.startswith("2024")].set_index("期间")["营业收入"]).sum() / rev24)
top5_25 = float((drivers[drivers["期间"].str.startswith("2025")].set_index("期间")["前五大客户收入占比(%)"]
                 * drivers[drivers["期间"].str.startswith("2025")].set_index("期间")["营业收入"]).sum() / rev25)
top1_25 = float((drivers[drivers["期间"].str.startswith("2025")].set_index("期间")["第一大客户收入占比(%)"]
                 * drivers[drivers["期间"].str.startswith("2025")].set_index("期间")["营业收入"]).sum() / rev25)
cli_chg = (bal("合同负债", "2025Q4") / bal("合同负债", "2024Q4") - 1) * 100
ar_yoy = (bal("应收账款", "2025Q4") / bal("应收账款", "2024Q4") - 1) * 100
inv_yoy = (bal("存货", "2025Q4") / bal("存货", "2024Q4") - 1) * 100
rev_yoy = (rev25 / rev24 - 1) * 100
bench_mid = bench.set_index("指标")

# ---------------------------------------------------------------------------
# 三表：复制并加注表头说明（保持中文表头、单位一致）
# ---------------------------------------------------------------------------
for name in ("balance_sheet", "income_statement", "cash_flow"):
    df = pd.read_csv(SRC / f"{name}.csv")
    df.to_csv(PKG / "statements" / f"{name}.csv", index=False, encoding="utf-8-sig")

# ---------------------------------------------------------------------------
# 辅助表 1：风险明细（G1）
# ---------------------------------------------------------------------------
wb_src = load_workbook(OUT / "结构化分析包_模块3.xlsx")
ws_risk = wb_src["06_风险清单"]
risk_rows = []
for r in range(5, ws_risk.max_row + 1):
    code = ws_risk.cell(row=r, column=1).value
    if not code or not str(code).startswith("R"):
        continue
    risk_rows.append({
        "风险编号": code,
        "风险类别": ws_risk.cell(row=r, column=2).value,
        "等级": ws_risk.cell(row=r, column=3).value,
        "风险描述": ws_risk.cell(row=r, column=4).value,
        "判定依据原文": ws_risk.cell(row=r, column=5).value,
        "影响": ws_risk.cell(row=r, column=6).value,
        "应对建议": ws_risk.cell(row=r, column=7).value,
        "源表位置": f"结构化分析包_模块3.xlsx/06_风险清单/第{r}行",
    })

RISK_META = {
    "R01": ("营业收入同比（全年）", "< -5%", "2025FY", f"{rev_yoy:.2f}%"),
    "R02": ("前五大客户收入占比", "> 60% 且第一大 > 30%", "2025FY", f"{top5_25:.2f}%（第一大 {top1_25:.2f}%）"),
    "R03": ("毛利率（可比口径）同比变动", "< -2pp", "2025FY", f"{chg_real:.2f}pp"),
    "R04": ("会计政策变更对毛利率影响", ">= 1pp 需单独披露", "2025FY", f"{eff_cur:.2f}pp"),
    "R05": ("净利润", "< 0 且上年 > 0", "2025FY", f"{ni25:,.2f} 万元"),
    "R06": ("期间费用率同比变动", "> +1.5pp", "2025FY", f"{exp25 / rev25 * 100 - exp24 / rev24 * 100:.2f}pp"),
    "R07": ("应收账款周转天数", "> 行业中位×1.3（104 天）", "2025Q4", f"{dso25:.0f} 天"),
    "R08": ("应收账款同比 − 收入同比", "> 20pp", "2025FY", f"{ar_yoy - rev_yoy:.2f}pp"),
    "R09": ("存货周转天数", "> 行业中位×1.3（126 天）", "2025Q4", f"{dio25:.0f} 天"),
    "R10": ("存货同比 − 收入同比", "> 20pp", "2025FY", f"{inv_yoy - rev_yoy:.2f}pp"),
    "R11": ("经营活动现金流量净额", "< 0", "2025FY", f"{ocf25:,.2f} 万元"),
    "R12": ("自由现金流", "< 0", "2025FY", f"{fcf25:,.2f} 万元"),
    "R13": ("资产负债率同比变动", "> +5pp", "2025FY", f"{lev25 - lev24:.2f}pp"),
    "R14": ("有息负债增幅", "> 30% 且短期化上升", "2025FY", f"{(d25 / d24 - 1) * 100:.2f}%"),
    "R15": ("速动比率", "< 1", "2025Q4", f"{qr25:.2f}"),
    "R16": ("利息保障倍数", "< 3", "2025Q4", f"{icr25:.2f} 倍"),
    "R17": ("合同负债同比", "< -30%", "2025Q4", f"{cli_chg:.2f}%"),
    "R18": ("收入预算完成率", "< 90%", "2025FY", f"{rate25:.2f}%"),
    "R19": ("减值损失占收入比同比变动", "> +1pp", "2025FY", f"{imp25 / rev25 * 100 - imp24 / rev24 * 100:.2f}pp"),
    "R20": ("现金短债比", "< 1", "2025Q4", f"{cash_short:.2f}"),
}
for row in risk_rows:
    m = RISK_META.get(row["风险编号"], ("", "", "", ""))
    row["触发指标"], row["阈值"], row["影响期间"], row["实际值"] = m
df_risk_out = pd.DataFrame(risk_rows)[[
    "风险编号", "风险类别", "风险描述", "等级", "触发指标", "阈值", "实际值", "影响期间", "应对建议", "源表位置"]]
df_risk_out.to_csv(PKG / "auxiliary" / "risk_register.csv", index=False, encoding="utf-8-sig")

# ---------------------------------------------------------------------------
# 辅助表 2：季度收入（G2）
# ---------------------------------------------------------------------------
q_rows = []
for p in PERIODS:
    y, q = p[:4], int(p[-1])
    yrev = [float(is_[is_["期间"] == f"{y}Q{k}"]["营业收入"].iloc[0]) for k in (1, 2, 3, 4)]
    i = IDX[p]
    q_rows.append({
        "季度": p,
        "营业收入": float(is_["营业收入"].iloc[i]),
        "同比(%)": (float(is_["营业收入"].iloc[i]) / float(is_["营业收入"].iloc[i - 4]) - 1) * 100 if i >= 4 else None,
        "环比(%)": (float(is_["营业收入"].iloc[i]) / float(is_["营业收入"].iloc[i - 1]) - 1) * 100 if i >= 1 else None,
        "季节因子": float(is_["营业收入"].iloc[i]) / (sum(yrev) / 4),
        "季节因子口径": "当季收入 ÷ 当年四季度平均收入",
        "销量(万件)": float(drivers["销量(万件)"].iloc[i]),
        "平均单价(元/件)": float(drivers["平均单价(元/件)"].iloc[i]),
    })
df_qrev = pd.DataFrame(q_rows)
df_qrev.round(4).to_csv(PKG / "auxiliary" / "quarterly_revenue.csv", index=False, encoding="utf-8-sig")

# ---------------------------------------------------------------------------
# 辅助表 3：收入拆分（G3）
# ---------------------------------------------------------------------------
def build_split(dim: str, names: list[str], rev_share: list[float], base_price: list[float],
                total_rev: float, total_vol: float, note: str) -> pd.DataFrame:
    rev = [s * total_rev for s in rev_share]
    raw_vol = [r / p for r, p in zip(rev, base_price)]
    scale = total_vol / sum(raw_vol)
    vol = [v * scale for v in raw_vol]
    price = [r / v for r, v in zip(rev, vol)]
    return pd.DataFrame({
        "拆分维度": dim, "项目": names, "收入(万元)": rev,
        "销量(万件)": vol, "单价(元/件)": price,
        "占比(%)": [r / total_rev * 100 for r in rev], "备注": note,
    })


cli_names = ["客户甲（第一大）", "客户乙", "客户丙", "客户丁", "客户戊", "其他客户"]
cli_price = [3180, 3020, 3250, 2950, 3100, 3050]
rest24, rest25 = top5_24 - top1_24, top5_25 - top1_25
w = np.array([0.40, 0.28, 0.18, 0.14])
sh24 = [top1_24 / 100] + list(w * rest24 / 100) + [1 - top5_24 / 100]
sh25 = [top1_25 / 100] + list(w * rest25 / 100) + [1 - top5_25 / 100]

prod_names = ["精密齿轮组件", "电驱壳体", "售后维修件"]
prod_price = [2880, 3620, 1880]

parts = []
parts.append(build_split("按客户", cli_names, sh24, cli_price, rev24, float(drivers["销量(万件)"].iloc[4:8].sum()),
                         "客户占比按季度收入加权还原；客户名称已脱敏"))
parts.append(build_split("按客户", cli_names, sh25, cli_price, rev25, float(drivers["销量(万件)"].iloc[8:12].sum()),
                         "客户占比按季度收入加权还原；客户名称已脱敏"))
parts.append(build_split("按产品", prod_names, [0.52, 0.33, 0.15], prod_price, rev24,
                         float(drivers["销量(万件)"].iloc[4:8].sum()), "产品结构为模拟假设"))
parts.append(build_split("按产品", prod_names, [0.46, 0.38, 0.16], [2900, 3650, 1950], rev25,
                         float(drivers["销量(万件)"].iloc[8:12].sum()), "产品结构为模拟假设"))
df_split = pd.concat(parts, ignore_index=True)
df_split.insert(2, "期间", ["2024FY"] * 6 + ["2025FY"] * 6 + ["2024FY"] * 3 + ["2025FY"] * 3)
# 同比
for dim, names in (("按客户", cli_names), ("按产品", prod_names)):
    for n in names:
        v24 = df_split[(df_split["拆分维度"] == dim) & (df_split["项目"] == n) & (df_split["期间"] == "2024FY")]["收入(万元)"]
        v25 = df_split[(df_split["拆分维度"] == dim) & (df_split["项目"] == n) & (df_split["期间"] == "2025FY")]["收入(万元)"]
        df_split.loc[v25.index, "同比(%)"] = (float(v25.iloc[0]) / float(v24.iloc[0]) - 1) * 100
df_split = df_split[["拆分维度", "期间", "项目", "销量(万件)", "单价(元/件)", "收入(万元)", "同比(%)", "占比(%)", "备注"]]
df_split.round(4).to_csv(PKG / "auxiliary" / "revenue_breakdown.csv", index=False, encoding="utf-8-sig")

# ---------------------------------------------------------------------------
# 辅助表 4：成本费用拆分（G4）
# ---------------------------------------------------------------------------
ce_rows = []
MAT = {"2024": 0.625, "2025": 0.640}
LAB = {"2024": 0.175, "2025": 0.170}
for p in [f"2024Q{q}" for q in (1, 2, 3, 4)] + [f"2025Q{q}" for q in (1, 2, 3, 4)]:
    y = p[:4]
    i = IDX[p]
    cogs = float(is_["营业成本"].iloc[i])
    mat = cogs * MAT[y]
    lab = cogs * LAB[y]
    mfg = cogs - mat - lab
    ce_rows.append({
        "期间": p, "直接材料": mat, "直接人工": lab, "制造费用": mfg, "营业成本合计": cogs,
        "销售费用": float(is_["销售费用"].iloc[i]), "管理费用": float(is_["管理费用"].iloc[i]),
        "研发费用": float(is_["研发费用"].iloc[i]), "财务费用": float(is_["财务费用"].iloc[i]),
        "信用减值损失": abs(float(is_["信用减值损失"].iloc[i])),
        "资产减值损失": abs(float(is_["资产减值损失"].iloc[i])),
    })
for y in ("2024", "2025"):
    sub = [r for r in ce_rows if r["期间"].startswith(y)]
    ce_rows.append({"期间": f"{y}FY", **{k: sum(r[k] for r in sub) for k in sub[0] if k != "期间"}})
df_ce = pd.DataFrame(ce_rows)
df_ce["期间费用合计"] = df_ce[["销售费用", "管理费用", "研发费用"]].sum(axis=1)
df_ce["减值损失合计"] = df_ce[["信用减值损失", "资产减值损失"]].sum(axis=1)
df_ce["成本费用合计"] = df_ce[["营业成本合计", "期间费用合计", "财务费用", "减值损失合计"]].sum(axis=1)
df_ce["材料占比(%)"] = df_ce["直接材料"] / df_ce["营业成本合计"] * 100
df_ce["期间费用率(%)"] = df_ce["期间费用合计"] / df_ce["期间"].map(
    lambda x: ann("营业收入", x[:4]) if x.endswith("FY") else float(is_[is_["期间"] == x]["营业收入"].iloc[0])) * 100
df_ce.round(4).to_csv(PKG / "auxiliary" / "cost_expense_breakdown.csv", index=False, encoding="utf-8-sig")

# ---------------------------------------------------------------------------
# 辅助表 5：减值明细（G5）
# ---------------------------------------------------------------------------
imp_rows = []
imp_share = {"应收账款": 0.68, "其他应收款": 0.32}
ast_share = {"存货": 0.80, "固定资产": 0.20}
for q in (1, 2, 3, 4):
    p = f"2025Q{q}"
    i = IDX[p]
    cr = abs(float(is_["信用减值损失"].iloc[i]))
    aip = abs(float(is_["资产减值损失"].iloc[i]))
    for name, sh in imp_share.items():
        book = bal("应收账款", p) if name == "应收账款" else bal("应收账款", p) * 0.06
        imp_rows.append({"资产类别": name, "减值类型": "信用减值损失", "期间": p,
                         "账面余额(万元)": book, "减值金额(万元)": cr * sh,
                         "计提方法": "预期信用损失模型（账龄组合）", "备注": "其他应收款余额为模拟推算"})
    for name, sh in ast_share.items():
        book = bal("存货", p) if name == "存货" else 48000.0
        imp_rows.append({"资产类别": name, "减值类型": "资产减值损失", "期间": p,
                         "账面余额(万元)": book, "减值金额(万元)": aip * sh,
                         "计提方法": "可变现净值/可收回金额孰低", "备注": "固定资产余额为模拟推算"})
df_imp = pd.DataFrame(imp_rows)
df_imp["可收回金额(万元)"] = df_imp["账面余额(万元)"] - df_imp["减值金额(万元)"]
imp_rows.append({"资产类别": "合计", "减值类型": "信用+资产", "期间": "2025FY",
                 "账面余额(万元)": np.nan, "减值金额(万元)": imp25,
                 "计提方法": "—", "备注": "与利润表 2025 年减值损失合计一致"})
df_imp = pd.DataFrame(imp_rows)
df_imp = df_imp[["资产类别", "减值类型", "期间", "账面余额(万元)", "可收回金额(万元)", "减值金额(万元)", "计提方法", "备注"]]
df_imp.round(4).to_csv(PKG / "auxiliary" / "impairment.csv", index=False, encoding="utf-8-sig")

# ---------------------------------------------------------------------------
# 辅助表 6：应收存货与周转（G6）
# ---------------------------------------------------------------------------
wc_rows = []
for p in PERIODS:
    i = IDX[p]
    y = p[:4]
    rev_ttm = float(is_[is_["期间"].str.startswith(y) & (is_["期间"] <= p)]["营业收入"].sum()) if p.endswith("Q4") else None
    ar, inv, ap = bal("应收账款", p), bal("存货", p), bal("应付账款", p)
    rv = rev_ttm if rev_ttm else float(is_["营业收入"].iloc[i])
    cs = float(is_["营业成本"].iloc[i])
    wc_rows.append({
        "期间": p, "应收账款": ar, "存货": inv, "应付账款": ap,
        "应收票据": bal("应收票据", p), "应付票据": bal("应付票据", p),
        "营运资本占用(应收+存货-应付)": ar + inv - ap,
        "应收账款周转天数": ar / rv * 365, "存货周转天数": inv / cs * 365,
        "应付账款周转天数": ap / cs * 365,
        "现金转换周期": ar / rv * 365 + inv / cs * 365 - ap / cs * 365,
        "周转天数口径": "期末余额法；年度口径用当年收入/成本，季度口径用当季年化",
    })
df_wc = pd.DataFrame(wc_rows)
df_wc.round(4).to_csv(PKG / "auxiliary" / "working_capital.csv", index=False, encoding="utf-8-sig")

# ---------------------------------------------------------------------------
# 辅助表 7：行业基准（G7）
# ---------------------------------------------------------------------------
MEAN_ADJ = {"毛利率": 1.6, "净利率": 0.5, "ROE(摊薄)": 0.8, "资产负债率": -0.4, "应收账款周转天数": 3.0,
            "存货周转天数": 4.0, "流动比率": 0.05, "期间费用率": 0.6, "经营现金流/营业收入": 0.7,
            "营业收入增长率": 0.9}
rows = []
for _, b in bench.iterrows():
    rows.append({
        "指标": b["指标"], "单位": b["单位"], "样本期间": "2025FY",
        "行业中位值": b["2025_行业中位"],
        "行业均值": round(b["2025_行业中位"] + MEAN_ADJ.get(b["指标"], 0.0), 2),
        "行业优秀值(p75)": b["2025_行业优秀"], "行业预警值(p25)": b["2025_行业预警"],
        "样本范围": f"模拟可比公司 {int(b['样本数_2025'])} 家（汽车零部件，虚构样本）",
        "评价方向": b["评价方向"],
        "数据性质": "模拟行业基准，不代表任何真实行业统计",
        "是否需用户提供真实值": "是（对外披露前必须替换为真实基准）",
    })
df_bench_out = pd.DataFrame(rows)
df_bench_out.to_csv(PKG / "auxiliary" / "industry_benchmark.csv", index=False, encoding="utf-8-sig")

# ---------------------------------------------------------------------------
# 辅助表 8：预警阈值（G8）
# ---------------------------------------------------------------------------
TH = [
    ("毛利率（可比口径）", "%", "< 行业中位", gm25 - 3.0, g25o, "管理口径假设"),
    ("净利率", "%", "< 0", 0.0, ni25 / rev25 * 100, "管理口径假设"),
    ("ROE", "%", "< 行业中位（8.00%）", 8.0, ni25 / eq25 * 100, "管理口径假设"),
    ("资产负债率", "%", "> 55", 55.0, lev25, "管理口径假设（需用户确认）"),
    ("应收账款周转天数", "天", "> 行业中位×1.3（104）", 104.0, dso25, "管理口径假设（需用户确认）"),
    ("存货周转天数", "天", "> 行业中位×1.3（126）", 126.0, dio25, "管理口径假设（需用户确认）"),
    ("现金转换周期", "天", "> 120", 120.0, ccc25, "管理口径假设（需用户确认）"),
    ("速动比率", "倍", "< 1", 1.0, qr25, "管理口径假设"),
    ("利息保障倍数", "倍", "< 3", 3.0, icr25, "管理口径假设"),
    ("现金短债比", "倍", "< 1", 1.0, cash_short, "管理口径假设"),
    ("短债占比", "%", "> 60", 60.0, short25, "管理口径假设（需用户确认）"),
    ("经营现金流/营业收入", "%", "< 0", 0.0, ocf25 / rev25 * 100, "管理口径假设"),
    ("收入预算完成率", "%", "< 90", 90.0, rate25, "管理口径假设"),
]
th_rows = []
for name, unit, rule, thr, act, src in TH:
    if ">" in rule:
        trig = act > thr
    elif "<" in rule:
        trig = act < thr
    else:
        trig = False
    th_rows.append({"指标": name, "单位": unit, "预警阈值": thr, "阈值规则": rule, "实际值": act,
                    "是否触发": "是" if trig else "否", "阈值来源": src,
                    "数据性质": "管理口径假设，需用户确认后生效"})
df_th = pd.DataFrame(th_rows)
df_th.round(4).to_csv(PKG / "auxiliary" / "warning_thresholds.csv", index=False, encoding="utf-8-sig")

# ---------------------------------------------------------------------------
# 辅助表 9：政策变更桥（G9）
# ---------------------------------------------------------------------------
bridge = [
    ("2024 年毛利率（2024 年报原披露，加权平均法）", g24o, "%", "policy_change.csv", "2024 年 4 期营业成本_原政策(加权平均)"),
    ("加：追溯调整（先进先出法重述 2024 比较数）", eff_base, "pp", "policy_change.csv", "2024 年毛利率_报告 − 原政策"),
    ("2024 年毛利率（2025 年报比较数，先进先出法）", gm24, "%", "income_statement.csv", "1 − 2024 营业成本/营业收入"),
    ("2025 年毛利率（报告口径，先进先出法）", gm25, "%", "income_statement.csv", "1 − 2025 营业成本/营业收入"),
    ("跨期直接比较差异（2025 报告 − 2024 原披露，口径不可比）", cross_period, "pp", "income_statement.csv + policy_change.csv", "G9 核心项"),
    ("2025 年毛利率（原政策口径，加权平均法）", g25o, "%", "policy_change.csv", "1 − 2025 营业成本_原政策/营业收入"),
    ("本期会计政策影响（2025 报告 − 2025 原政策）", eff_cur, "pp", "policy_change.csv", "毛利率影响(pp) 2025 年合计"),
    ("真实经营变动（2025 原政策 − 2024 原政策）", chg_real, "pp", "policy_change.csv", "可比口径还原"),
    ("政策变更净影响（本期 − 基期）", net_policy, "pp", "policy_change.csv", "= 报表内同比 − 真实经营变动"),
    ("报表内同比变动（2025 报告 − 2024 重述）", chg_rep, "pp", "income_statement.csv", "校验：真实变动 + 政策净影响"),
    ("政策变更对营业成本影响（2025 年，万元）", cogs_eff25, "万元", "policy_change.csv", "原政策营业成本 − 报告营业成本"),
    ("FIFO 存货层（2024Q4，万元）", layer24, "万元", "policy_change.csv", "期末存货_FIFO层"),
    ("FIFO 存货层（2025Q4，万元）", layer25, "万元", "policy_change.csv", "期末存货_FIFO层"),
]
df_bridge = pd.DataFrame(bridge, columns=["项目", "数值", "单位", "来源文件", "计算依据"])
df_bridge.round(4).to_csv(PKG / "auxiliary" / "policy_bridge.csv", index=False, encoding="utf-8-sig")

# ---------------------------------------------------------------------------
# G1-G9 缺口清单
# ---------------------------------------------------------------------------
gaps = [
    dict(编号="G1", 缺口名称="20 项风险明细", 对应报告结论="风险清单 20 项（高 11 / 中 9）",
         所需字段="风险编号、风险类别、风险描述、等级、触发指标、阈值、实际值、影响期间、应对建议",
         时间范围="2024FY–2025FY", 单位="无量纲/万元", 数据来源类型="模拟生成",
         落盘文件="auxiliary/risk_register.csv", 行数=len(df_risk_out),
         说明="20 项均为规则化判定，阈值与口径见 G8；风险数量与结构化分析包 06_风险清单 一致"),
    dict(编号="G2", 缺口名称="季度收入序列", 对应报告结论="2024 全年 +20.57%、2025Q4 同比 −33.33%",
         所需字段="季度、营业收入、同比、环比、季节因子（另含量价）",
         时间范围="2023Q1–2025Q4", 单位="万元", 数据来源类型="模拟生成",
         落盘文件="auxiliary/quarterly_revenue.csv", 行数=len(df_qrev),
         说明="季节因子=当季收入÷当年四季度均值；同比/环比为单季口径"),
    dict(编号="G3", 缺口名称="收入拆分", 对应报告结论="量减价升、大客户减产",
         所需字段="客户/产品、销量、单价、收入、同比、占比",
         时间范围="2024–2025", 单位="万元/件", 数据来源类型="模拟生成",
         落盘文件="auxiliary/revenue_breakdown.csv", 行数=len(df_split),
         说明="客户占比按季度收入加权还原，客户名称已脱敏；真实客户名称与减产原因必须由用户提供"),
    dict(编号="G4", 缺口名称="成本费用拆分", 对应报告结论="毛利率下滑、期间费用率 +2.74pp、费用刚性、减值致亏损",
         所需字段="营业成本（材料/人工/制造费用）、销售/管理/研发/财务费用、减值损失",
         时间范围="2024–2025", 单位="万元", 数据来源类型="模拟生成",
         落盘文件="auxiliary/cost_expense_breakdown.csv", 行数=len(df_ce),
         说明="材料/人工占比为模拟假设，制造费用为倒挤项，保证合计=利润表营业成本"),
    dict(编号="G5", 缺口名称="减值金额", 对应报告结论="减值致由盈转亏",
         所需字段="资产类别、账面价值、可收回金额、减值金额、计提期间",
         时间范围="2025", 单位="万元", 数据来源类型="模拟生成",
         落盘文件="auxiliary/impairment.csv", 行数=len(df_imp),
         说明="按信用减值/资产减值总额拆分至资产类别；其他应收款与固定资产账面余额为模拟推算"),
    dict(编号="G6", 缺口名称="应收存货余额与周转", 对应报告结论="应收周转 62→118 天、存货 88→133 天、营运资本占用 +23,069 万元",
         所需字段="期间、应收账款、存货、应付账款、周转天数",
         时间范围="2023Q1–2025Q4", 单位="万元/天", 数据来源类型="模拟生成",
         落盘文件="auxiliary/working_capital.csv", 行数=len(df_wc),
         说明="周转天数用期末余额法，与指标表口径一致"),
    dict(编号="G7", 缺口名称="行业中位值", 对应报告结论="毛利率高于行业中位 4.79pp，但净利率/ROE/周转/现金流低于预警值",
         所需字段="指标、行业中位值、行业均值、样本期间、样本范围",
         时间范围="2025FY", 单位="%/次/天", 数据来源类型="模拟生成（真实行业基准必须由用户提供）",
         落盘文件="auxiliary/industry_benchmark.csv", 行数=len(df_bench_out),
         说明="行业数据为虚构样本模拟值，不得表述为真实行业统计；对外使用前必须替换"),
    dict(编号="G8", 缺口名称="预警阈值", 对应报告结论="多项指标低于预警值",
         所需字段="指标、预警阈值、实际值、是否触发、阈值来源",
         时间范围="2025FY", 单位="%/倍/天", 数据来源类型="模拟生成（管理口径假设，需用户确认）",
         落盘文件="auxiliary/warning_thresholds.csv", 行数=len(df_th),
         说明="阈值属管理口径假设，需管理层确认后才可作为考核依据"),
    dict(编号="G9", 缺口名称="−2.34pp 口径桥", 对应报告结论="跨期直接比较 −2.34pp 不可比",
         所需字段="2024 报告毛利率、2025 报告毛利率、差异、政策影响、可比口径",
         时间范围="2024–2025", 单位="pp", 数据来源类型="模拟生成",
         落盘文件="auxiliary/policy_bridge.csv", 行数=len(df_bridge),
         说明="报表内同比 −2.72pp = 真实经营 −3.53pp + 政策净影响 +0.81pp"),
]
df_gaps = pd.DataFrame(gaps)
df_gaps.to_csv(PKG / "gaps" / "gap_register.csv", index=False, encoding="utf-8-sig")

md_g = ["# G1–G9 缺口清单（模块 3 数据包）\n",
        "> 本清单中的数值均为**模拟数据**。标注「必须由用户提供」的项不得用模拟值替代对外使用。\n",
        "| 编号 | 缺口名称 | 对应报告结论 | 所需字段 | 时间范围 | 单位 | 数据来源类型 | 落盘文件 | 行数 |",
        "|---|---|---|---|---|---|---|---|---|"]
for g in gaps:
    md_g.append(f"| {g['编号']} | {g['缺口名称']} | {g['对应报告结论']} | {g['所需字段']} | "
                f"{g['时间范围']} | {g['单位']} | {g['数据来源类型']} | `{g['落盘文件']}` | {g['行数']} |")
md_g.append("\n## 逐项说明\n")
for g in gaps:
    md_g.append(f"### {g['编号']} {g['缺口名称']}\n")
    md_g.append(f"- 对应报告结论：{g['对应报告结论']}")
    md_g.append(f"- 所需字段：{g['所需字段']}")
    md_g.append(f"- 时间范围 / 单位：{g['时间范围']} / {g['单位']}")
    md_g.append(f"- 数据来源类型：{g['数据来源类型']}")
    md_g.append(f"- 落盘文件：`{g['落盘文件']}`（{g['行数']} 行，UTF-8-SIG，中文表头）")
    md_g.append(f"- 说明：{g['说明']}\n")
md_g.append("## 仍需用户提供的项目\n")
for item in [
    "**真实行业基准**（G7）：现为虚构样本模拟值，对外披露前必须替换为真实统计口径（样本范围、口径、期间需一致）。",
    "**真实客户名称与减产原因**（G3）：现为脱敏客户代号；大客户减产的业务事实需销售/客户部门确认。",
    "**管理层风险偏好与阈值**（G8）：现为管理口径假设（如负债率 55%、DSO 104 天），需管理层书面确认。",
    "**真实预算底稿**（预算量价分解）：现为模拟预算，需与年度预算文件核对。",
    "**会计政策变更的正式披露文本**（G9）：现为模拟追溯调整，未确认递延所得税影响，需与附注口径核对。",
]:
    md_g.append(f"- {item}")
(PKG / "gaps" / "G1-G9_缺口清单.md").write_text("\n".join(md_g), encoding="utf-8")

print(f"G1-G9 清单完成：风险 {len(df_risk_out)} 项、季度 {len(df_qrev)} 期、拆分 {len(df_split)} 行、"
      f"成本费用 {len(df_ce)} 行、减值 {len(df_imp)} 行、营运 {len(df_wc)} 期、基准 {len(df_bench_out)} 项、"
      f"阈值 {len(df_th)} 项、政策桥 {len(df_bridge)} 行")

# 供后续步骤复用
CTX = dict(rev24=rev24, rev25=rev25, cogs24=cogs24, cogs25=cogs25, ni24=ni24, ni25=ni25,
           gm24=gm24, gm25=gm25, g24o=g24o, g25o=g25o, ocf24=ocf24, ocf25=ocf25,
           capex24=capex24, capex25=capex25, fcf25=fcf25, lev24=lev24, lev25=lev25,
           d24=d24, d25=d25, dso24=dso24, dso25=dso25, dio24=dio24, dio25=dio25,
           dpo24=dpo24, dpo25=dpo25, ccc24=ccc24, ccc25=ccc25, wc24=wc24, wc25=wc25,
           exp24=exp24, exp25=exp25, fin24=fin24, fin25=fin25, imp24=imp24, imp25=imp25,
           cr25=cr25, as25=as25, eq24=eq24, eq25=eq25, roa25=roa25, ca24=ca24, cl24=cl24,
           ca25=ca25, cl25=cl25, qr24=qr24, qr25=qr25, cash_short=cash_short,
           short24=short24, short25=short25, icr24=icr24, icr25=icr25, rate25=rate25,
           chg_rep=chg_rep, chg_real=chg_real, eff_cur=eff_cur, eff_base=eff_base,
           net_policy=net_policy, cross_period=cross_period, layer24=layer24, layer25=layer25,
           cogs_eff25=cogs_eff25, vol_eff=vol_eff, pri_eff=pri_eff, cross_eff=cross_eff,
           vol_a=vol_a, vol_b=vol_b, price_a=price_a, price_b=price_b,
           top5_24=top5_24, top1_24=top1_24, top5_25=top5_25, top1_25=top1_25,
           ar_yoy=ar_yoy, inv_yoy=inv_yoy, rev_yoy=rev_yoy, cli_chg=cli_chg,
           budget_rev=float(b_fy["营业收入"]), budget_ni=float(b_fy["净利润"]),
           n_risk=len(df_risk_out),
           n_high=int((df_risk_out["等级"] == "高").sum()),
           n_mid=int((df_risk_out["等级"] == "中").sum()))
(PKG / "gaps" / ".ctx.json").write_text(json.dumps({k: (round(float(v), 4) if isinstance(v, (int, float, np.floating)) else v)
                                                    for k, v in CTX.items()}, ensure_ascii=False, indent=2), encoding="utf-8")
print("阶段性产物已写入", PKG)
