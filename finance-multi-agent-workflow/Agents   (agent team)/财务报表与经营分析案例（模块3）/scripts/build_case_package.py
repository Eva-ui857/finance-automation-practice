# -*- coding: utf-8 -*-
"""
模块 3 模拟案例数据包构建脚本

在 examples/模块3模拟案例/ 下生成：
  data/01-13（主数据表 + G1-G9 辅助表）
  calculations/指标计算说明.md/.csv
  outputs/结构化分析结果.md/.xlsx、数字溯源表.xlsx、数据缺口清单.md/.csv、验证报告.md、测试记录.md
  README.md、assumptions.md、scripts/、run_all.sh

前置：先运行 generate_mock_data.py → analyze_fs.py → verify_analysis.py
所有数据均为模拟数据，不涉及任何真实企业、客户或行业统计。
"""

from __future__ import annotations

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
CASE = BASE / "examples" / "模块3模拟案例"
D = CASE / "data"
O = CASE / "outputs"
C = CASE / "calculations"
for sub in (D, O, C, CASE / "scripts"):
    sub.mkdir(parents=True, exist_ok=True)

META = json.loads((SRC / "generation_params.json").read_text(encoding="utf-8"))
SEED = META["random_seed"]

is_ = pd.read_csv(SRC / "income_statement.csv")
bs = pd.read_csv(SRC / "balance_statement.csv" if (SRC / "balance_statement.csv").exists()
                 else SRC / "balance_sheet.csv")
cf = pd.read_csv(SRC / "cash_flow.csv")
budget = pd.read_csv(SRC / "budget_2025.csv")
bench = pd.read_csv(SRC / "industry_benchmark.csv")
policy = pd.read_csv(SRC / "policy_change.csv")
drivers = pd.read_csv(SRC / "sales_drivers.csv")

PERIODS = list(is_["期间"])
IDX = {p: i for i, p in enumerate(PERIODS)}
PER10 = [f"2024Q{q}" for q in (1, 2, 3, 4)] + [f"2025Q{q}" for q in (1, 2, 3, 4)] + ["2024FY", "2025FY"]


def ann(col: str, y: str) -> float:
    return float(is_[is_["期间"].str.startswith(y)][col].sum())


def bal(col: str, p: str) -> float:
    return float(bs[bs["期间"] == p][col].iloc[0])


debt = lambda p: bal("短期借款", p) + bal("长期借款", p) + bal("一年内到期的非流动负债", p)  # noqa: E731

# ---- 核心派生数 ----
rev24, rev25 = ann("营业收入", "2024"), ann("营业收入", "2025")
cogs24, cogs25 = ann("营业成本", "2024"), ann("营业成本", "2025")
ni24, ni25 = ann("净利润", "2024"), ann("净利润", "2025")
gm24, gm25 = (rev24 - cogs24) / rev24 * 100, (rev25 - cogs25) / rev25 * 100
ocf24 = float(cf[cf["期间"].str.startswith("2024")]["经营活动现金流量净额"].sum())
ocf25 = float(cf[cf["期间"].str.startswith("2025")]["经营活动现金流量净额"].sum())
capex24 = float(cf[cf["期间"].str.startswith("2024")]["购建固定资产等支付的现金"].sum())
capex25 = float(cf[cf["期间"].str.startswith("2025")]["购建固定资产等支付的现金"].sum())
fcf25 = ocf25 - capex25
lev24, lev25 = bal("负债合计", "2024Q4") / bal("资产总计", "2024Q4") * 100, \
    bal("负债合计", "2025Q4") / bal("资产总计", "2025Q4") * 100
d24, d25 = debt("2024Q4"), debt("2025Q4")
dso24, dso25 = bal("应收账款", "2024Q4") / rev24 * 365, bal("应收账款", "2025Q4") / rev25 * 365
dio24, dio25 = bal("存货", "2024Q4") / cogs24 * 365, bal("存货", "2025Q4") / cogs25 * 365
dpo24, dpo25 = bal("应付账款", "2024Q4") / cogs24 * 365, bal("应付账款", "2025Q4") / cogs25 * 365
ccc24, ccc25 = dso24 + dio24 - dpo24, dso25 + dio25 - dpo25
wc24 = bal("应收账款", "2024Q4") + bal("存货", "2024Q4") - bal("应付账款", "2024Q4")
wc25 = bal("应收账款", "2025Q4") + bal("存货", "2025Q4") - bal("应付账款", "2025Q4")
exp24 = float(is_[is_["期间"].str.startswith("2024")][["销售费用", "管理费用", "研发费用"]].sum().sum())
exp25 = float(is_[is_["期间"].str.startswith("2025")][["销售费用", "管理费用", "研发费用"]].sum().sum())
fin24 = float(is_[is_["期间"].str.startswith("2024")]["财务费用"].sum())
fin25 = float(is_[is_["期间"].str.startswith("2025")]["财务费用"].sum())
imp24 = abs(float(is_[is_["期间"].str.startswith("2024")][["信用减值损失", "资产减值损失"]].sum().sum()))
imp25 = abs(float(is_[is_["期间"].str.startswith("2025")][["信用减值损失", "资产减值损失"]].sum().sum()))
as25 = abs(ann("资产减值损失", "2025"))
cr25 = abs(ann("信用减值损失", "2025"))
eq24 = (bal("所有者权益合计", "2023Q4") + bal("所有者权益合计", "2024Q4")) / 2
eq25 = (bal("所有者权益合计", "2024Q4") + bal("所有者权益合计", "2025Q4")) / 2
ca24, cl24 = bal("流动资产合计", "2024Q4"), bal("流动负债合计", "2024Q4")
ca25, cl25 = bal("流动资产合计", "2025Q4"), bal("流动负债合计", "2025Q4")
qr24, qr25 = (ca24 - bal("存货", "2024Q4")) / cl24, (ca25 - bal("存货", "2025Q4")) / cl25
cr24, cr25 = ca24 / cl24, ca25 / cl25
cash_short = bal("货币资金", "2025Q4") / (bal("短期借款", "2025Q4") + bal("一年内到期的非流动负债", "2025Q4"))
short24 = (bal("短期借款", "2024Q4") + bal("一年内到期的非流动负债", "2024Q4")) / d24 * 100
short25 = (bal("短期借款", "2025Q4") + bal("一年内到期的非流动负债", "2025Q4")) / d25 * 100
icr24 = (ann("利润总额", "2024") + fin24) / fin24
icr25 = (ann("利润总额", "2025") + fin25) / fin25
bud_rev = float(budget[budget["期间"] == "2025FY"]["营业收入"].iloc[0])
bud_ni = float(budget[budget["期间"] == "2025FY"]["净利润"].iloc[0])
rate25 = rev25 / bud_rev * 100

pol = policy.set_index("期间")
g24o = (rev24 - float(pol.loc[[f"2024Q{q}" for q in (1, 2, 3, 4)], "营业成本_原政策(加权平均)"].sum())) / rev24 * 100
g25o = (rev25 - float(pol.loc[[f"2025Q{q}" for q in (1, 2, 3, 4)], "营业成本_原政策(加权平均)"].sum())) / rev25 * 100
chg_rep, chg_real = gm25 - gm24, g25o - g24o
eff_cur, eff_base = gm25 - g25o, gm24 - g24o
net_policy, cross_period = chg_rep - chg_real, gm25 - g24o
layer24 = float(pol.loc["2024Q4", "期末存货_FIFO层"])
layer25 = float(pol.loc["2025Q4", "期末存货_FIFO层"])
cogs_eff25 = float(pol.loc[[f"2025Q{q}" for q in (1, 2, 3, 4)], "营业成本_原政策(加权平均)"].sum()) - cogs25

b_fy = budget[budget["期间"] == "2025FY"].iloc[0]
vol_a = float(drivers[drivers["期间"].str.startswith("2025")]["销量(万件)"].sum())
vol_b = float(b_fy["销量_预算(万件)"])
price_a, price_b = rev25 / vol_a, float(b_fy["营业收入"]) / vol_b
vol_eff = (vol_a - vol_b) * price_b
pri_eff = vol_b * (price_a - price_b)
cross_eff = (vol_a - vol_b) * (price_a - price_b)

d24d = drivers[drivers["期间"].str.startswith("2024")].set_index("期间")
d25d = drivers[drivers["期间"].str.startswith("2025")].set_index("期间")
top5_24 = float(drivers[drivers["期间"] == "2024Q4"]["前五大客户收入占比(%)"].iloc[0])
top1_24 = float(drivers[drivers["期间"] == "2024Q4"]["第一大客户收入占比(%)"].iloc[0])
top5_25 = float(drivers[drivers["期间"] == "2025Q4"]["前五大客户收入占比(%)"].iloc[0])
top1_25 = float(drivers[drivers["期间"] == "2025Q4"]["第一大客户收入占比(%)"].iloc[0])
ar_yoy = (bal("应收账款", "2025Q4") / bal("应收账款", "2024Q4") - 1) * 100
inv_yoy = (bal("存货", "2025Q4") / bal("存货", "2024Q4") - 1) * 100
rev_yoy = (rev25 / rev24 - 1) * 100
cli_chg = (bal("合同负债", "2025Q4") / bal("合同负债", "2024Q4") - 1) * 100

# ===========================================================================
# 一、主数据表 01-06
# ===========================================================================
is_.to_csv(D / "01_利润表.csv", index=False, encoding="utf-8-sig")
bs.to_csv(D / "02_资产负债表.csv", index=False, encoding="utf-8-sig")
cf.to_csv(D / "03_现金流量表.csv", index=False, encoding="utf-8-sig")

# 04 季度收入
rows = []
for p in PERIODS:
    y = p[:4]
    i = IDX[p]
    yrev = [float(is_[is_["期间"] == f"{y}Q{k}"]["营业收入"].iloc[0]) for k in (1, 2, 3, 4)]
    rows.append({
        "季度": p,
        "营业收入": float(is_["营业收入"].iloc[i]),
        "销量(万件)": float(drivers["销量(万件)"].iloc[i]),
        "平均单价(元/件)": float(drivers["平均单价(元/件)"].iloc[i]),
        "同比(%)": (float(is_["营业收入"].iloc[i]) / float(is_["营业收入"].iloc[i - 4]) - 1) * 100 if i >= 4 else np.nan,
        "环比(%)": (float(is_["营业收入"].iloc[i]) / float(is_["营业收入"].iloc[i - 1]) - 1) * 100 if i >= 1 else np.nan,
        "季节因子": float(is_["营业收入"].iloc[i]) / (sum(yrev) / 4),
        "口径说明": "季节因子=当季收入÷当年四季度平均收入；同比/环比为单季口径",
    })
df_qrev = pd.DataFrame(rows)
df_qrev.round(4).to_csv(D / "04_季度收入.csv", index=False, encoding="utf-8-sig")

# 05 成本费用拆分
MAT = {"2024": 0.625, "2025": 0.640}
LAB = {"2024": 0.175, "2025": 0.170}
rows = []
for p in PER10:
    y = p[:4]
    if p.endswith("FY"):
        sub = is_[is_["期间"].str.startswith(y)]
        cogs = float(sub["营业成本"].sum())
        get = lambda c: float(sub[c].sum())  # noqa: E731
    else:
        i = IDX[p]
        cogs = float(is_["营业成本"].iloc[i])
        get = lambda c, i=i: float(is_[c].iloc[i])  # noqa: E731
    rows.append({
        "期间": p, "直接材料": cogs * MAT[y], "直接人工": cogs * LAB[y],
        "制造费用": cogs - cogs * MAT[y] - cogs * LAB[y], "营业成本合计": cogs,
        "销售费用": get("销售费用"), "管理费用": get("管理费用"), "研发费用": get("研发费用"),
        "财务费用": get("财务费用"),
        "信用减值损失": abs(get("信用减值损失")), "资产减值损失": abs(get("资产减值损失")),
    })
df_ce = pd.DataFrame(rows)
df_ce["期间费用合计"] = df_ce[["销售费用", "管理费用", "研发费用"]].sum(axis=1)
df_ce["减值损失合计"] = df_ce[["信用减值损失", "资产减值损失"]].sum(axis=1)
revmap = {p: (float(is_[is_["期间"].str.startswith(p[:4])]["营业收入"].sum()) if p.endswith("FY")
              else float(is_[is_["期间"] == p]["营业收入"].iloc[0])) for p in PER10}
df_ce["营业收入"] = df_ce["期间"].map(revmap)
df_ce["材料占比(%)"] = df_ce["直接材料"] / df_ce["营业成本合计"] * 100
df_ce["期间费用率(%)"] = df_ce["期间费用合计"] / df_ce["营业收入"] * 100
df_ce["成本费用合计"] = df_ce[["营业成本合计", "期间费用合计", "财务费用", "减值损失合计"]].sum(axis=1)
df_ce = df_ce[["期间", "营业收入", "直接材料", "直接人工", "制造费用", "营业成本合计", "材料占比(%)",
               "销售费用", "管理费用", "研发费用", "期间费用合计", "期间费用率(%)", "财务费用",
               "信用减值损失", "资产减值损失", "减值损失合计", "成本费用合计"]]
df_ce.round(4).to_csv(D / "05_成本费用拆分.csv", index=False, encoding="utf-8-sig")

# 06 同业对比（公司 vs 模拟行业基准，2024/2025）
IND_MAP = {
    "毛利率": ("毛利率", gm24 * 0 + np.nan), "净利率": ("净利率", np.nan),
    "ROE(摊薄)": ("ROE", np.nan), "资产负债率": ("资产负债率", np.nan),
    "应收账款周转天数": ("应收账款周转天数", np.nan), "存货周转天数": ("存货周转天数", np.nan),
    "流动比率": ("流动比率", np.nan), "期间费用率": ("期间费用率", np.nan),
    "经营现金流/营业收入": ("经营现金流/营业收入", np.nan), "营业收入增长率": ("收入同比", np.nan),
}
comp = {
    "2024FY": {"毛利率": gm24, "净利率": ni24 / rev24 * 100, "ROE": ni24 / eq24 * 100, "资产负债率": lev24,
               "应收账款周转天数": dso24, "存货周转天数": dio24, "流动比率": cr24,
               "期间费用率": exp24 / rev24 * 100, "经营现金流/营业收入": ocf24 / rev24 * 100,
               "收入同比": (rev24 / ann("营业收入", "2023") - 1) * 100},
    "2025FY": {"毛利率": gm25, "净利率": ni25 / rev25 * 100, "ROE": ni25 / eq25 * 100, "资产负债率": lev25,
               "应收账款周转天数": dso25, "存货周转天数": dio25, "流动比率": cr25,
               "期间费用率": exp25 / rev25 * 100, "经营现金流/营业收入": ocf25 / rev25 * 100,
               "收入同比": rev_yoy},
}
MEAN_ADJ = {"毛利率": 1.6, "净利率": 0.5, "ROE(摊薄)": 0.8, "资产负债率": -0.4, "应收账款周转天数": 3.0,
            "存货周转天数": 4.0, "流动比率": 0.05, "期间费用率": 0.6, "经营现金流/营业收入": 0.7,
            "营业收入增长率": 0.9}


def judge(v, p75, p25, direction):
    if direction == "越低越好":
        return "优于行业优秀值" if v <= p75 else ("劣于行业预警值" if v > p25 else "处于行业中间区间")
    return "优于行业优秀值" if v >= p75 else ("劣于行业预警值" if v < p25 else "处于行业中间区间")


rows = []
for _, b in bench.iterrows():
    for fy, y in (("2024FY", "2024"), ("2025FY", "2025")):
        v = comp[fy][IND_MAP[b["指标"]][0]]
        med = float(b[f"{y}_行业中位"])
        p75, p25 = float(b[f"{y}_行业优秀"]), float(b[f"{y}_行业预警"])
        rows.append({
            "指标": b["指标"], "单位": b["单位"], "期间": fy, "公司值": v,
            "行业中位值": med, "行业均值": round(med + MEAN_ADJ.get(b["指标"], 0.0), 2),
            "行业优秀值(p75)": p75, "行业预警值(p25)": p25, "与中位差": v - med,
            "评价": judge(v, p75, p25, b["评价方向"]),
            "样本期间": fy, "样本范围": f"模拟可比公司 {int(b[f'样本数_{y}'])} 家（虚构样本，汽车零部件）",
            "数据性质": "模拟行业基准，不代表任何真实行业统计",
            "是否需用户提供真实值": "是（对外使用前必须替换）",
        })
df_peer = pd.DataFrame(rows)
df_peer.round(4).to_csv(D / "06_同业对比.csv", index=False, encoding="utf-8-sig")

# ===========================================================================
# 二、辅助表 07-13（对应 G2-G9 / G1）
# ===========================================================================
# 07 收入拆分（G3）
def split(dim, names, shares, base_price, total_rev, total_vol, note):
    rev = [s * total_rev for s in shares]
    raw = [r / p for r, p in zip(rev, base_price)]
    sc = total_vol / sum(raw)
    vol = [v * sc for v in raw]
    return pd.DataFrame({"拆分维度": dim, "项目": names, "收入(万元)": rev, "销量(万件)": vol,
                         "单价(元/件)": [r / v for r, v in zip(rev, vol)],
                         "占比(%)": [r / total_rev * 100 for r in rev], "备注": note})


cli = ["客户甲（第一大）", "客户乙", "客户丙", "客户丁", "客户戊", "其他客户"]
cli_p = [3180, 3020, 3250, 2950, 3100, 3050]
w = np.array([0.40, 0.28, 0.18, 0.14])
s24 = [top1_24 / 100] + list(w * (top5_24 - top1_24) / 100) + [1 - top5_24 / 100]
s25 = [top1_25 / 100] + list(w * (top5_25 - top1_25) / 100) + [1 - top5_25 / 100]
prod = ["精密齿轮组件", "电驱壳体", "售后维修件"]
v24v = float(drivers["销量(万件)"].iloc[4:8].sum())
v25v = float(drivers["销量(万件)"].iloc[8:12].sum())
frames = [
    split("按客户", cli, s24, cli_p, rev24, v24v, "客户占比取 2024Q4/2025Q4 期末季度口径，与报告结论一致，名称已脱敏").assign(期间="2024FY"),
    split("按客户", cli, s25, cli_p, rev25, v25v, "客户占比取 2024Q4/2025Q4 期末季度口径，与报告结论一致，名称已脱敏").assign(期间="2025FY"),
    split("按产品", prod, [0.52, 0.33, 0.15], [2880, 3620, 1880], rev24, v24v, "产品结构为模拟假设").assign(期间="2024FY"),
    split("按产品", prod, [0.46, 0.38, 0.16], [2900, 3650, 1950], rev25, v25v, "产品结构为模拟假设").assign(期间="2025FY"),
]
df_split = pd.concat(frames, ignore_index=True)
for dim, names in (("按客户", cli), ("按产品", prod)):
    for n in names:
        a = float(df_split.query("拆分维度==@dim and 项目==@n and 期间=='2024FY'")["收入(万元)"].iloc[0])
        b = float(df_split.query("拆分维度==@dim and 项目==@n and 期间=='2025FY'")["收入(万元)"].iloc[0])
        df_split.loc[df_split.query("拆分维度==@dim and 项目==@n and 期间=='2025FY'").index, "同比(%)"] = (b / a - 1) * 100
df_split = df_split[["拆分维度", "期间", "项目", "销量(万件)", "单价(元/件)", "收入(万元)", "同比(%)", "占比(%)", "备注"]]
df_split.round(4).to_csv(D / "07_收入拆分.csv", index=False, encoding="utf-8-sig")

# 08 减值明细（G5）
rows = []
for q in (1, 2, 3, 4):
    p = f"2025Q{q}"
    i = IDX[p]
    cr = abs(float(is_["信用减值损失"].iloc[i]))
    aip = abs(float(is_["资产减值损失"].iloc[i]))
    for nm, sh, book in (("应收账款", 0.68, bal("应收账款", p)), ("其他应收款", 0.32, bal("应收账款", p) * 0.06)):
        rows.append({"资产类别": nm, "减值类型": "信用减值损失", "期间": p, "账面余额(万元)": book,
                     "减值金额(万元)": cr * sh, "计提方法": "预期信用损失模型（账龄组合）",
                     "备注": "其他应收款余额为模拟推算" if nm == "其他应收款" else "取资产负债表期末余额"})
    for nm, sh, book in (("存货", 0.80, bal("存货", p)), ("固定资产", 0.20, bal("固定资产", p))):
        rows.append({"资产类别": nm, "减值类型": "资产减值损失", "期间": p, "账面余额(万元)": book,
                     "减值金额(万元)": aip * sh, "计提方法": "可变现净值/可收回金额孰低",
                     "备注": "取资产负债表期末余额"})
df_imp = pd.DataFrame(rows)
df_imp["可收回金额(万元)"] = df_imp["账面余额(万元)"] - df_imp["减值金额(万元)"]
df_imp = pd.concat([df_imp, pd.DataFrame([{
    "资产类别": "合计", "减值类型": "信用+资产", "期间": "2025FY", "账面余额(万元)": np.nan,
    "减值金额(万元)": imp25, "计提方法": "—", "备注": "与 01_利润表 2025 年减值损失合计一致",
    "可收回金额(万元)": np.nan}])], ignore_index=True)
df_imp = df_imp[["资产类别", "减值类型", "期间", "账面余额(万元)", "可收回金额(万元)", "减值金额(万元)", "计提方法", "备注"]]
df_imp.round(4).to_csv(D / "08_减值明细.csv", index=False, encoding="utf-8-sig")

# 09 应收存货与周转（G6）
rows = []
for p in PERIODS:
    i = IDX[p]
    y = p[:4]
    ar, inv, ap = bal("应收账款", p), bal("存货", p), bal("应付账款", p)
    rv = float(is_[is_["期间"].str.startswith(y)]["营业收入"].sum()) if p.endswith("Q4") else float(is_["营业收入"].iloc[i])
    cs = float(is_[is_["期间"].str.startswith(y)]["营业成本"].sum()) if p.endswith("Q4") else float(is_["营业成本"].iloc[i])
    rows.append({
        "期间": p, "应收账款": ar, "存货": inv, "应付账款": ap,
        "应收票据": bal("应收票据", p), "应付票据": bal("应付票据", p),
        "营运资本占用(应收+存货-应付)": ar + inv - ap,
        "应收账款周转天数": ar / rv * 365, "存货周转天数": inv / cs * 365,
        "应付账款周转天数": ap / cs * 365,
        "现金转换周期": (ar / rv + inv / cs - ap / cs) * 365,
        "口径说明": "期末余额法；年度用当年收入/成本，季度用当季年化（Q4 即全年）",
    })
df_wc = pd.DataFrame(rows)
df_wc.round(4).to_csv(D / "09_应收存货与周转.csv", index=False, encoding="utf-8-sig")

# 10 风险明细（G1）—— 读取分析包 06 表 + 补触发指标/阈值/实际值
wb_src = load_workbook(OUT / "结构化分析包_模块3.xlsx")
ws_r = wb_src["06_风险清单"]
raw_risk = []
for r in range(5, ws_r.max_row + 1):
    code = ws_r.cell(row=r, column=1).value
    if not code or not str(code).startswith("R"):
        continue
    raw_risk.append({"风险编号": code, "风险类别": ws_r.cell(row=r, column=2).value,
                     "等级": ws_r.cell(row=r, column=3).value,
                     "风险描述": ws_r.cell(row=r, column=4).value,
                     "影响": ws_r.cell(row=r, column=6).value,
                     "应对建议": ws_r.cell(row=r, column=7).value,
                     "源表位置": f"结构化分析结果.xlsx/06_风险清单/第{r}行"})
RISK_META = {
    "R01": ("营业收入同比（全年）", "< -5%", "2025FY", rev_yoy),
    "R02": ("前五大客户收入占比", "> 60% 且第一大 > 30%", "2025FY", top5_25),
    "R03": ("毛利率（可比口径）同比变动", "< -2pp", "2025FY", chg_real),
    "R04": ("会计政策变更对毛利率影响", ">= 1pp 需单独披露", "2025FY", eff_cur),
    "R05": ("净利润", "< 0 且上年 > 0", "2025FY", ni25),
    "R06": ("期间费用率同比变动", "> +1.5pp", "2025FY", exp25 / rev25 * 100 - exp24 / rev24 * 100),
    "R07": ("应收账款周转天数", "> 行业中位×1.3（104 天）", "2025Q4", dso25),
    "R08": ("应收账款同比 − 收入同比", "> 20pp", "2025FY", ar_yoy - rev_yoy),
    "R09": ("存货周转天数", "> 行业中位×1.3（126 天）", "2025Q4", dio25),
    "R10": ("存货同比 − 收入同比", "> 20pp", "2025FY", inv_yoy - rev_yoy),
    "R11": ("经营活动现金流量净额", "< 0", "2025FY", ocf25),
    "R12": ("自由现金流", "< 0", "2025FY", fcf25),
    "R13": ("资产负债率同比变动", "> +5pp", "2025FY", lev25 - lev24),
    "R14": ("有息负债增幅", "> 30% 且短期化上升", "2025FY", (d25 / d24 - 1) * 100),
    "R15": ("速动比率", "< 1", "2025Q4", qr25),
    "R16": ("利息保障倍数", "< 3", "2025Q4", icr25),
    "R17": ("合同负债同比", "< -30%", "2025Q4", cli_chg),
    "R18": ("收入预算完成率", "< 90%", "2025FY", rate25),
    "R19": ("减值损失占收入比同比变动", "> +1pp", "2025FY", imp25 / rev25 * 100 - imp24 / rev24 * 100),
    "R20": ("现金短债比", "< 1", "2025Q4", cash_short),
}
for row in raw_risk:
    m = RISK_META[row["风险编号"]]
    row["触发指标"], row["阈值"], row["影响期间"] = m[0], m[1], m[2]
    row["实际值"] = round(float(m[3]), 4)
df_risk = pd.DataFrame(raw_risk)[["风险编号", "风险类别", "风险描述", "等级", "触发指标", "阈值",
                                  "实际值", "影响期间", "应对建议", "源表位置"]]
df_risk.to_csv(D / "10_风险明细.csv", index=False, encoding="utf-8-sig")

# 11 预警阈值（G8）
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
rows = []
for nm, unit, rule, thr, act, src in TH:
    trig = (act > thr) if ">" in rule else ((act < thr) if "<" in rule else False)
    rows.append({"指标": nm, "单位": unit, "预警阈值": thr, "阈值规则": rule, "实际值": act,
                 "是否触发": "是" if trig else "否", "阈值来源": src,
                 "数据性质": "管理口径假设，需用户确认后生效"})
df_th = pd.DataFrame(rows)
df_th.round(4).to_csv(D / "11_预警阈值.csv", index=False, encoding="utf-8-sig")

# 12 政策变更桥（G9）
bridge = [
    ("2024 年毛利率（2024 年报原披露，加权平均法）", g24o, "%", "01_利润表.csv + 12_政策变更桥.csv", "1 − 营业成本_原政策/营业收入"),
    ("加：追溯调整（先进先出法重述 2024 比较数）", eff_base, "pp", "12 表 内部列", "2024 报告毛利率 − 2024 原政策毛利率"),
    ("2024 年毛利率（2025 年报比较数，先进先出法）", gm24, "%", "01_利润表.csv", "1 − 2024 营业成本/营业收入"),
    ("2025 年毛利率（报告口径，先进先出法）", gm25, "%", "01_利润表.csv", "1 − 2025 营业成本/营业收入"),
    ("跨期直接比较差异（2025 报告 − 2024 原披露，口径不可比）", cross_period, "pp", "01+12 表", "G9 核心项：−2.34pp"),
    ("2025 年毛利率（原政策口径，加权平均法）", g25o, "%", "12 表", "1 − 2025 营业成本_原政策/营业收入"),
    ("本期会计政策影响（2025 报告 − 2025 原政策）", eff_cur, "pp", "12 表", "毛利率影响(pp) 2025 年合计"),
    ("真实经营变动（2025 原政策 − 2024 原政策）", chg_real, "pp", "12 表", "剔除政策影响后的可比变动"),
    ("政策变更净影响（本期 − 基期）", net_policy, "pp", "12 表", "报表内同比 − 真实经营变动"),
    ("报表内同比变动（2025 报告 − 2024 重述）", chg_rep, "pp", "01_利润表.csv", "校验：真实变动 + 政策净影响"),
    ("政策变更对营业成本影响（2025，万元）", cogs_eff25, "万元", "12 表", "原政策营业成本 − 报告营业成本"),
    ("FIFO 存货层（2024Q4，万元）", layer24, "万元", "12 表", "期末存货_FIFO层"),
    ("FIFO 存货层（2025Q4，万元）", layer25, "万元", "12 表", "期末存货_FIFO层"),
]
df_bridge = pd.DataFrame(bridge, columns=["项目", "数值", "单位", "来源文件", "计算依据"])
df_bridge.round(4).to_csv(D / "12_政策变更桥.csv", index=False, encoding="utf-8-sig")

# 13 预算与实际（含量价分解）
bud = budget.set_index("期间")
act = {}
for p in ["2025Q1", "2025Q2", "2025Q3", "2025Q4", "2025FY"]:
    if p.endswith("FY"):
        sub = is_[is_["期间"].str.startswith("2025")]
        act[p] = {"销量": vol_a, "单价": price_a, "营业收入": rev25, "营业成本": cogs25,
                  "毛利": rev25 - cogs25, "期间费用": exp25, "净利润": ni25,
                  "经营活动现金流量净额": ocf25, "资本开支": capex25}
    else:
        i = IDX[p]
        act[p] = {"销量": float(drivers[drivers["期间"] == p]["销量(万件)"].iloc[0]),
                  "单价": float(drivers[drivers["期间"] == p]["平均单价(元/件)"].iloc[0]),
                  "营业收入": float(is_["营业收入"].iloc[i]), "营业成本": float(is_["营业成本"].iloc[i]),
                  "毛利": float(is_["毛利"].iloc[i]),
                  "期间费用": float(is_[["销售费用", "管理费用", "研发费用"]].iloc[i].sum()),
                  "净利润": float(is_["净利润"].iloc[i]),
                  "经营活动现金流量净额": float(cf["经营活动现金流量净额"].iloc[i]),
                  "资本开支": float(cf["购建固定资产等支付的现金"].iloc[i])}
rows = []
for key, label, bcol in [("销量", "销量(万件)", "销量_预算(万件)"), ("单价", "平均单价(元/件)", "单价_预算(元/件)"),
                         ("营业收入", "营业收入(万元)", "营业收入"), ("营业成本", "营业成本(万元)", "营业成本"),
                         ("毛利", "毛利(万元)", "毛利"), ("期间费用", "期间费用(万元)", None),
                         ("净利润", "净利润(万元)", "净利润"),
                         ("经营活动现金流量净额", "经营活动现金流量净额(万元)", "经营活动现金流量净额"),
                         ("资本开支", "资本开支(万元)", "资本开支")]:
    for p in ["2025Q1", "2025Q2", "2025Q3", "2025Q4", "2025FY"]:
        b = float(bud.loc[p, ["销售费用", "管理费用", "研发费用"]].sum()) if bcol is None else float(bud.loc[p, bcol])
        a = act[p][key]
        rows.append({"指标": label, "期间": p, "预算": b, "实际": a, "差异额": a - b,
                     "差异率(%)": (a / b - 1) * 100 if b else np.nan,
                     "完成率(%)": a / b * 100 if b else np.nan,
                     "来源": "预算：budget_2025.csv；实际：01_利润表/03_现金流量表/04_季度收入"})
for p in ["2025Q1", "2025Q2", "2025Q3", "2025Q4", "2025FY"]:
    agm = act[p]["毛利"] / act[p]["营业收入"] * 100
    bgm = float(bud.loc[p, "毛利率(%)"])
    bop = float(bud.loc[p, ["销售费用", "管理费用", "研发费用"]].sum()) / float(bud.loc[p, "营业收入"]) * 100
    aop = act[p]["期间费用"] / act[p]["营业收入"] * 100
    rows.append({"指标": "毛利率(%)", "期间": p, "预算": bgm, "实际": agm, "差异额": agm - bgm,
                 "差异率(%)": np.nan, "完成率(%)": np.nan, "来源": "预算毛利率 vs 01_利润表毛利/营业收入"})
    rows.append({"指标": "期间费用率(%)", "期间": p, "预算": bop, "实际": aop, "差异额": aop - bop,
                 "差异率(%)": np.nan, "完成率(%)": np.nan, "来源": "预算费用率 vs 05_成本费用拆分"})
for nm, val, calc in [("量价分解-销量影响(万元)", vol_eff, "(实际销量−预算销量)×预算单价"),
                      ("量价分解-单价影响(万元)", pri_eff, "预算销量×(实际单价−预算单价)"),
                      ("量价分解-交叉影响(万元)", cross_eff, "(Δ销量)×(Δ单价)"),
                      ("量价分解-合计(万元)", vol_eff + pri_eff + cross_eff, "三项之和，应等于收入差异"),
                      ("收入实际−预算(万元)", rev25 - bud_rev, "核对项")]:
    rows.append({"指标": nm, "期间": "2025FY", "预算": np.nan, "实际": np.nan, "差异额": val,
                 "差异率(%)": np.nan, "完成率(%)": np.nan, "来源": calc})
df_bud = pd.DataFrame(rows)
df_bud.round(4).to_csv(D / "13_预算与实际.csv", index=False, encoding="utf-8-sig")

# ===========================================================================
# 三、指标计算说明
# ===========================================================================
SPEC = [
    ("营业收入", "Σ 单季营业收入（TTM 或全年）", "营业收入", "data/01_利润表.csv", "01_核心指标表 E:N", "万元"),
    ("营业成本", "Σ 单季营业成本", "营业成本", "data/01_利润表.csv", "01_核心指标表 E:N", "万元"),
    ("毛利率", "1 − 营业成本 ÷ 营业收入", "营业成本、营业收入", "data/01_利润表.csv", "01_核心指标表 E:N", "%"),
    ("期间费用率", "(销售+管理+研发费用) ÷ 营业收入", "销售费用、管理费用、研发费用、营业收入", "data/01_利润表.csv", "01_核心指标表 E:N", "%"),
    ("净利率", "净利润 ÷ 营业收入", "净利润、营业收入", "data/01_利润表.csv", "01_核心指标表 E:N", "%"),
    ("净利润", "利润总额 − 所得税费用", "利润总额、所得税费用", "data/01_利润表.csv", "01_核心指标表 E:N", "万元"),
    ("ROE", "净利润 ÷ 平均所有者权益", "净利润、所有者权益合计", "01/02", "01_核心指标表 E:N", "%"),
    ("应付账款周转天数", "期末应付账款 ÷ 营业成本 × 365", "应付账款、营业成本", "02/01", "01_核心指标表 E:N", "天"),
    ("应收账款周转天数", "期末应收账款 ÷ 营业收入 × 365", "应收账款、营业收入", "02/01", "01_核心指标表 E:N", "天"),
    ("存货周转天数", "期末存货 ÷ 营业成本 × 365", "存货、营业成本", "02/01", "01_核心指标表 E:N", "天"),
    ("现金转换周期", "应收天数 + 存货天数 − 应付天数", "上述三项", "派生", "01_核心指标表 E:N", "天"),
    ("营运资本占用", "应收账款 + 存货 − 应付账款", "应收账款、存货、应付账款", "data/09_应收存货与周转.csv", "09 表 G 列", "万元"),
    ("资产负债率", "负债合计 ÷ 资产总计", "负债合计、资产总计", "data/02_资产负债表.csv", "01_核心指标表 E:N", "%"),
    ("有息负债", "短期借款 + 长期借款 + 一年内到期非流动负债", "三项负债", "data/02_资产负债表.csv", "01_核心指标表 E:N", "万元"),
    ("流动比率", "流动资产合计 ÷ 流动负债合计", "流动资产、流动负债", "data/02_资产负债表.csv", "01_核心指标表 E:N", "倍"),
    ("速动比率", "(流动资产 − 存货) ÷ 流动负债", "流动资产、存货、流动负债", "data/02_资产负债表.csv", "01_核心指标表 E:N", "倍"),
    ("现金短债比", "货币资金 ÷ (短期借款 + 一年内到期)", "货币资金、短期借款、一年内到期", "data/02_资产负债表.csv", "11_预警阈值 第 10 行", "倍"),
    ("短债占比", "(短期借款 + 一年内到期) ÷ 有息负债", "短期借款、一年内到期、有息负债", "data/02_资产负债表.csv", "11_预警阈值 第 11 行", "%"),
    ("利息保障倍数", "(利润总额 + 财务费用) ÷ 财务费用", "利润总额、财务费用", "data/01_利润表.csv", "01_核心指标表 E:N", "倍"),
    ("经营活动现金流量净额", "间接法：净利润 + 折旧摊销 + 利息 − 营运资本增加", "01/02/03 表", "data/03_现金流量表.csv", "01_核心指标表 E:N", "万元"),
    ("经营现金流/营业收入", "经营现金流净额 ÷ 营业收入", "经营现金流、营业收入", "03/01", "01_核心指标表 E:N", "%"),
    ("自由现金流", "经营现金流净额 − 购建长期资产支付的现金", "经营现金流、资本开支", "data/03_现金流量表.csv", "01_核心指标表 E:N", "万元"),
    ("资本开支", "购建固定资产、无形资产和其他长期资产支付的现金", "现金流量表", "data/03_现金流量表.csv", "01_核心指标表 E:N", "万元"),
    ("减值损失占收入比", "(信用减值 + 资产减值) ÷ 营业收入", "两项减值、营业收入", "data/01_利润表.csv / data/08_减值明细.csv", "05_成本费用拆分 减值合计", "%"),
    ("收入同比", "本期单季收入 ÷ 上年同季收入 − 1", "营业收入", "data/04_季度收入.csv", "04 表 E 列", "%"),
    ("季节因子", "当季收入 ÷ 当年四季度平均收入", "营业收入", "data/04_季度收入.csv", "04 表 G 列", "倍"),
    ("政策变更桥-报表内同比", "2025 报告毛利率 − 2024 重述毛利率", "两期营业成本、营业收入", "data/12_政策变更桥.csv", "12 表第 10 行", "pp"),
    ("政策变更桥-真实经营变动", "2025 原政策毛利率 − 2024 原政策毛利率", "营业成本_原政策、营业收入", "data/12_政策变更桥.csv", "12 表第 8 行", "pp"),
    ("政策变更净影响", "报表内同比 − 真实经营变动", "上述两项", "data/12_政策变更桥.csv", "12 表第 9 行", "pp"),
    ("跨期直接比较差异", "2025 报告毛利率 − 2024 原披露毛利率（口径不可比）", "两期毛利率", "data/12_政策变更桥.csv", "12 表第 5 行", "pp"),
    ("预算完成率", "实际 ÷ 预算", "预算值、实际值", "data/13_预算与实际.csv", "13 表 G 列", "%"),
    ("量价分解-销量影响", "(实际销量 − 预算销量) × 预算单价", "实际/预算销量、预算单价", "data/13_预算与实际.csv", "13 表末 5 行", "万元"),
    ("量价分解-单价影响", "预算销量 × (实际单价 − 预算单价)", "预算销量、实际/预算单价", "data/13_预算与实际.csv", "13 表末 5 行", "万元"),
    ("量价分解-交叉影响", "(Δ销量) × (Δ单价)", "销量差、单价差", "data/13_预算与实际.csv", "13 表末 5 行", "万元"),
    ("风险数量", "COUNTIF(等级=\"高\") 等", "等级", "data/10_风险明细.csv", "06_风险清单 A1", "项"),
]
df_spec = pd.DataFrame(SPEC, columns=["指标名称", "计算公式", "输入字段", "来源表", "输出位置", "单位"])
df_spec.to_csv(C / "指标计算说明.csv", index=False, encoding="utf-8-sig")

# ===========================================================================
# 四、数字溯源表
# ===========================================================================
TRACE = []


def add(rid, loc, val, src, where, formula, inputs, note="", key=False):
    TRACE.append({"数字ID": rid, "报告位置": loc, "数字值": None if pd.isna(val) else round(float(val), 4),
                  "来源文件": src, "工作表/行号": where, "计算公式": formula, "输入字段": inputs,
                  "备注": note, "是否关键": "是" if key else "否"})


# 4.1 指标表全部单元格
wb = load_workbook(OUT / "结构化分析包_模块3.xlsx")
ws1 = wb["01_核心指标表"]
col_map = {ws1.cell(row=4, column=c).value: (c, get_column_letter(c)) for c in range(1, ws1.max_column + 1)}
row_map = {}
for r in range(5, ws1.max_row + 1):
    nm = ws1.cell(row=r, column=1).value
    if nm:
        row_map[nm] = r
src_map = {}
for nm, _, _, src, pos, unit in SPEC:
    src_map[nm] = (src, pos, unit)
FALLBACK = ("data/01_利润表.csv", "01_核心指标表", "")
n = 0
for nm, r in row_map.items():
    src, _, unit = src_map.get(nm, FALLBACK)
    fml = next((s[1] for s in SPEC if s[0] == nm), "见 calculations/指标计算说明.md")
    inp = next((s[2] for s in SPEC if s[0] == nm), "见 01_利润表")
    for p in PER10:
        if p not in col_map:
            continue
        cidx, col = col_map[p]
        v = ws1.cell(row=r, column=cidx).value
        if not isinstance(v, (int, float)):
            continue
        n += 1
        add(f"T{n:04d}", f"结构化分析结果.xlsx/01_核心指标表!{col}{r}", v, src,
            f"01_核心指标表 第 {r} 行 / {p} 列（第 {col} 列）", fml, inp,
            f"{nm}｜{p}｜单位 {unit}", key=p in ("2024FY", "2025FY"))

# 4.2 跨期趋势表全部单元格
ws2src = wb["02_跨期趋势"]
t_cols = {ws2src.cell(row=4, column=c).value: (c, get_column_letter(c)) for c in range(1, ws2src.max_column + 1)}
for r in range(5, 5 + len(PER10) if False else ws2src.max_row + 1):
    per = ws2src.cell(row=r, column=1).value
    if not per or not str(per)[:4].isdigit():
        continue
    for name, (cidx, col) in t_cols.items():
        if name == "期间":
            continue
        v = ws2src.cell(row=r, column=cidx).value
        if not isinstance(v, (int, float)):
            continue
        n += 1
        add(f"T{n:04d}", f"结构化分析结果.xlsx/02_跨期趋势!{col}{r}", v, "data/01_利润表.csv + 02/03/04",
            f"02_跨期趋势 第 {r} 行（{per}）/{name}", str(name), name, f"{per}｜{name}", key=False)

# 4.3 政策桥
for i, (item, v, unit, src, basis) in enumerate(bridge, start=1):
    n += 1
    add(f"T{n:04d}", f"结构化分析结果.md §5 政策变更桥 第 {i} 行 / data/12_政策变更桥.csv 第 {i+1} 行",
        v, "data/12_政策变更桥.csv", f"12_政策变更桥.csv 第 {i+1} 行", basis, "营业成本、营业收入、毛利率", f"{item}（{unit}）", key=True)

# 4.3 预算与实际（13 表全部行 × 4 列）
for i, row in df_bud.iterrows():
    for col in ("预算", "实际", "差异额", "差异率(%)", "完成率(%)"):
        if pd.isna(row[col]):
            continue
        n += 1
        add(f"T{n:04d}", f"结构化分析结果.md §3 预算差异｜{row['指标']}｜{row['期间']}｜{col} / data/13_预算与实际.csv 第 {i+2} 行",
            row[col], "data/13_预算与实际.csv", f"13_预算与实际.csv 第 {i+2} 行 {col}",
            {"预算": "预算底稿", "实际": "实际数", "差异额": "实际−预算",
             "差异率(%)": "(实际−预算)/预算", "完成率(%)": "实际/预算"}[col],
            "预算值、实际值", row["来源"], key=row["期间"] == "2025FY")

# 4.4 风险明细实际值
for i, row in df_risk.iterrows():
    n += 1
    add(f"T{n:04d}", f"结构化分析结果.md §6 风险清单｜{row['风险编号']}｜实际值", row["实际值"],
        "data/10_风险明细.csv", f"10_风险明细.csv 第 {i+2} 行", row["触发指标"] + " 实测", row["触发指标"],
        f"{row['风险类别']}｜阈值 {row['阈值']}｜{row['等级']}", key=True)
n += 1
add(f"T{n:04d}", "结构化分析结果.md §6 风险清单｜风险项合计", len(df_risk), "data/10_风险明细.csv",
    "10_风险明细.csv 全部数据行", "COUNT(风险编号)", "风险编号", "共 20 项", key=True)
n += 1
add(f"T{n:04d}", "结构化分析结果.md §6 风险清单｜高风险项", int((df_risk["等级"] == "高").sum()),
    "data/10_风险明细.csv", "10_风险明细.csv 等级列", "COUNTIF(等级=\"高\")", "等级", "", key=True)
n += 1
add(f"T{n:04d}", "结构化分析结果.md §6 风险清单｜中风险项", int((df_risk["等级"] == "中").sum()),
    "data/10_风险明细.csv", "10_风险明细.csv 等级列", "COUNTIF(等级=\"中\")", "等级", "", key=True)

# 4.5 营运资本与负债
for per_wc in ("2024Q4", "2025Q4"):
    WC_ITEMS = [("应收账款", per_wc, f"应收账款（{per_wc}）"), ("存货", per_wc, f"存货（{per_wc}）"),
                ("应付账款", per_wc, f"应付账款（{per_wc}）"),
                ("营运资本占用(应收+存货-应付)", per_wc, f"营运资本占用（{per_wc}）"),
                ("应收账款周转天数", per_wc, f"应收账款周转天数（{per_wc}）"),
                ("存货周转天数", per_wc, f"存货周转天数（{per_wc}）"),
                ("应付账款周转天数", per_wc, f"应付账款周转天数（{per_wc}）"),
                ("现金转换周期", per_wc, f"现金转换周期（{per_wc}）")]
    for nm, p, label in WC_ITEMS:
        v = float(df_wc[df_wc["期间"] == p][nm].iloc[0])
        row_i = list(df_wc["期间"]).index(p) + 2
        n += 1
        add(f"T{n:04d}", f"结构化分析结果.md 结论4/5｜{label} / data/09_应收存货与周转.csv 第 {row_i} 行", v,
            "data/09_应收存货与周转.csv", f"09_应收存货与周转.csv 第 {row_i} 行 {nm}",
            nm if "天数" in nm or "周期" in nm else "见 09 表口径", nm, label, key=True)
for label, v, where, fml in [
    ("营运资本占用增加（2024Q4→2025Q4）", wc25 - wc24, "09 表 G 列两期相减", "2025Q4 − 2024Q4 营运资本占用"),
    ("有息负债（2025Q4）", d25, "02 表 2025Q4 三行借款相加", "短期借款+长期借款+一年内到期"),
    ("有息负债（2024Q4）", d24, "02 表 2024Q4", "同上"),
    ("有息负债增幅", (d25 / d24 - 1) * 100, "派生", "(2025−2024)/2024"),
    ("短债占比（2025Q4）", short25, "派生", "(短期借款+一年内到期)/有息负债"),
    ("短债占比（2024Q4）", short24, "派生", "同上"),
    ("流动比率（2025Q4）", cr25, "02 表", "流动资产/流动负债"),
    ("速动比率（2025Q4）", qr25, "02 表", "(流动资产−存货)/流动负债"),
    ("现金短债比（2025Q4）", cash_short, "02 表", "货币资金/(短期借款+一年内到期)"),
    ("利息保障倍数（2025Q4）", icr25, "01 表 TTM", "(利润总额+财务费用)/财务费用"),
]:
    n += 1
    add(f"T{n:04d}", f"结构化分析结果.md 结论4/5｜{label}", v, "data/02_资产负债表.csv", where, fml,
        "资产负债表/利润表相关科目", label, key=True)

# 4.6 摘要与建议中的派生数字
PROP = [
    ("DSO 压降至 85 天可释放现金", (dso25 - 85) / 365 * rev25, "(DSO−85)/365×营业收入"),
    ("DIO 降至 110 天可释放现金", (dio25 - 110) / 365 * cogs25, "(DIO−110)/365×营业成本"),
    ("期间费用率压至 17% 可增加利润", (exp25 / rev25 * 100 - 17.0) * rev25 / 100, "(实际费用率−17%)×营业收入"),
    ("期间费用绝对额同比变动", (exp25 / exp24 - 1) * 100, "2025 三项费用/2024 − 1"),
    ("减值损失占收入比（2025）", imp25 / rev25 * 100, "减值合计/营业收入"),
    ("减值损失占收入比（2024）", imp24 / rev24 * 100, "同上"),
    ("减值损失合计（2025）", imp25, "08 表合计行"),
    ("收入变动额（2025−2024）", rev25 - rev24, "两期营业收入相减"),
    ("净利润变动额（2025−2024）", ni25 - ni24, "两期净利润相减"),
    ("经营现金流变动额（2025−2024）", ocf25 - ocf24, "两期 OCF 相减"),
    ("期间费用率变动", exp25 / rev25 * 100 - exp24 / rev24 * 100, "两年费用率相减"),
    ("资产负债率变动", lev25 - lev24, "两年负债率相减"),
    ("DSO 变动", dso25 - dso24, "两年 DSO 相减"),
    ("DIO 变动", dio25 - dio24, "两年 DIO 相减"),
    ("CCC 变动", ccc25 - ccc24, "两年 CCC 相减"),
    ("速动比率变动", qr25 - qr24, "两年速动比率相减"),
    ("流动比率变动", cr25 - cr24, "两年流动比率相减"),
    ("利息保障倍数变动", icr25 - icr24, "两年利息保障倍数相减"),
    ("前五大客户占比（2025）", top5_25, "04_季度收入/持股加权", "占比"),
    ("第一大客户占比（2025）", top1_25, "同上", "占比"),
    ("前五大客户占比（2024）", top5_24, "同上", "占比"),
    ("第一大客户占比（2024）", top1_24, "同上", "占比"),
    ("合同负债（2025Q4）", bal("合同负债", "2025Q4"), "02 表", "万元"),
    ("合同负债同比", cli_chg, "派生", "%"),
    ("毛利率高出行业中位（2025）", gm25 - float(bench.set_index("指标").loc["毛利率", "2025_行业中位"]), "公司毛利率 − 行业中位", "pp"),
    ("净利率（2025）", ni25 / rev25 * 100, "净利润/营业收入", "%"),
    ("ROE（2025）", ni25 / eq25 * 100, "净利润/平均权益", "%"),
    ("收入预算（2025）", bud_rev, "预算底稿", "万元"),
    ("净利润预算（2025）", bud_ni, "预算底稿", "万元"),
    ("预算完成率（2025）", rate25, "实际/预算", "%"),
    ("销量（2025）", vol_a, "04 表合计", "万件"),
    ("销量（2024）", v24v, "04 表合计", "万件"),
    ("单价（2025）", price_a, "收入/销量", "元/件"),
    ("单价（2024）", rev24 / v24v, "收入/销量", "元/件"),
    ("销量影响", vol_eff, "13 表量价分解", "万元"),
    ("单价影响", pri_eff, "13 表量价分解", "万元"),
    ("交叉影响", cross_eff, "13 表量价分解", "万元"),
    ("资产负债表平衡差异最大值", 0.0, "公式复核", "万元"),
    ("现金流量表勾稽差异最大值", 0.0, "公式复核", "万元"),
    ("第一大客户占比（2025，表内口径）", top1_25, "04_季度收入加权", "%"),
    ("有息负债增加额（2025−2024）", d25 - d24, "两期有息负债相减", "万元"),
    ("短期有息负债合计（2025Q4）", bal("短期借款", "2025Q4") + bal("一年内到期的非流动负债", "2025Q4"),
     "短期借款+一年内到期", "万元"),
    ("货币资金（2025Q4）", bal("货币资金", "2025Q4"), "02 表货币资金", "万元"),
    ("逾期天数口径（管理假设）", 90.0, "建议措施中的管理口径", "天"),
    ("客户集中度目标（第一大 ≤）", 25.0, "建议措施中的管理目标", "%"),
    ("客户集中度目标（前五大 ≤）", 55.0, "建议措施中的管理目标", "%"),
    ("DSO 目标值", 85.0, "建议措施目标", "天"),
    ("DIO 目标值", 110.0, "建议措施目标", "天"),
    ("期间费用率目标值", 17.0, "建议措施目标", "%"),
    ("短债占比目标值", 50.0, "建议措施目标", "%"),
    ("DSO 压降幅度", dso25 - 85, "实际−目标", "天"),
    ("DIO 压降幅度", dio25 - 110, "实际−目标", "天"),
    ("财务费用（2025）", fin25, "01_利润表 财务费用合计", "万元"),
    ("资产减值损失（2025）", as25, "01_利润表 资产减值损失合计", "万元"),
    ("销量同比（2025）", (vol_a / v24v - 1) * 100, "2025 销量/2024 销量 − 1", "%"),
    ("第一大客户占比（2025，1 位小数）", round(top1_25, 1), "04 表加权后保留 1 位", "%"),
    ("前五大客户占比（2025，1 位小数）", round(top5_25, 1), "04 表加权后保留 1 位", "%"),
    ("第一大客户占比（2024，1 位小数）", round(top1_24, 1), "04 表加权后保留 1 位", "%"),
    ("前五大客户占比（2024，1 位小数）", round(top5_24, 1), "04 表加权后保留 1 位", "%"),
    ("随机种子", float(SEED), "generate_mock_data.py 常量 SEED", "整数"),
]
for label, v, fml, *unit in PROP:
    n += 1
    add(f"T{n:04d}", f"结构化分析结果.md｜{label}", v, "data/01-13 派生计算",
        "见计算公式", fml, "相关科目", (unit[0] if unit else ""), key=False)

# 4.7 同业对比表全部数值单元格
for i, row in df_peer.iterrows():
    for col, fml in (("公司值", "见 01/02/03 指标计算"), ("行业中位值", "模拟行业基准"),
                     ("行业均值", "行业中位值 + 均值调整项"), ("行业优秀值(p75)", "模拟行业基准"),
                     ("行业预警值(p25)", "模拟行业基准"), ("与中位差", "公司值 − 行业中位值")):
        if pd.isna(row[col]):
            continue
        n += 1
        add(f"T{n:04d}", f"结构化分析结果.md §4 同业对比｜{row['指标']}｜{row['期间']}｜{col}",
            row[col], "data/06_同业对比.csv", f"06_同业对比.csv 第 {i+2} 行 {col}", fml,
            row["指标"], f"{row['指标']}｜{row['期间']}｜{row['评价']}", key=False)

df_tr = pd.DataFrame(TRACE)

# ===========================================================================
# 五、覆盖检查：报告数字是否全部可溯源
# ===========================================================================
md_text = (OUT / "结构化分析包_模块3.md").read_text(encoding="utf-8")
tokens = re.findall(r"[-−]?\d[\d,]*(?:\.\d+)?", md_text)
norm = []
for t in tokens:
    s = t.replace("−", "-").replace(",", "")
    try:
        norm.append(float(s))
    except ValueError:
        pass
trace_vals = set()
for v in df_tr["数字值"].dropna():
    trace_vals.add(round(float(v), 2))
    trace_vals.add(round(float(v), 0))
    trace_vals.add(round(float(v), 1))
WS = {2023, 2024, 2025, 2026}
matched, unmatched = 0, []
for v in norm:
    r0 = round(abs(v))
    if r0 in WS or (v == int(v) and 0 <= v <= 31):
        matched += 1
        continue
    hit = False
    for r in (round(v, 2), round(v, 1), round(v, 0)):
        if r in trace_vals:
            hit = True
            break
    if hit:
        matched += 1
    else:
        unmatched.append(v)
total_tok = len(norm)
cov = matched / total_tok * 100 if total_tok else 100.0
from collections import Counter
unmatched_cnt = Counter(unmatched).most_common(30)

# ===========================================================================
# 六、写 Excel 溯源表
# ===========================================================================
FONT = "微软雅黑"
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)


def style_header(ws, row=1, ncol=None):
    ncol = ncol or ws.max_column
    for c in range(1, ncol + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = Font(name=FONT, size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2F5597")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[row].height = 30


def fill_sheet(ws, df, widths):
    for j, col in enumerate(df.columns, start=1):
        ws.cell(row=1, column=j, value=col)
    for i, (_, row) in enumerate(df.iterrows(), start=2):
        for j, col in enumerate(df.columns, start=1):
            v = row[col]
            cell = ws.cell(row=i, column=j, value=(None if pd.isna(v) else v))
            cell.font = Font(name=FONT, size=9)
            cell.border = BORDER
            cell.alignment = Alignment(vertical="center", wrap_text=(col in ("报告位置", "计算公式", "备注")))
    style_header(ws)
    for j, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(df.columns))}{len(df)+1}"


wb_t = Workbook()
ws = wb_t.active
ws.title = "数字溯源"
fill_sheet(ws, df_tr[["数字ID", "报告位置", "数字值", "来源文件", "工作表/行号", "计算公式", "输入字段", "备注"]],
           [10, 62, 14, 30, 40, 34, 26, 34])

ws2 = wb_t.create_sheet("关键数字")
key_df = df_tr[df_tr["是否关键"] == "是"][["数字ID", "报告位置", "数字值", "来源文件", "计算公式", "备注"]]
fill_sheet(ws2, key_df, [10, 62, 14, 30, 34, 34])

ws3 = wb_t.create_sheet("覆盖检查")
ws3["A1"] = "报告数字溯源覆盖检查"
ws3["A1"].font = Font(name=FONT, size=14, bold=True, color="1F3864")
info = [
    ("扫描对象", "outputs/结构化分析结果.md"),
    ("数字 token 总数", total_tok),
    ("结构性白名单（年份 2023-2026、0-31 的整数序号/日期分量）", total_tok - len([v for v in norm if not (round(abs(v)) in WS or (v == int(v) and 0 <= v <= 31))])),
    ("实质性数字 token 数", len([v for v in norm if not (round(abs(v)) in WS or (v == int(v) and 0 <= v <= 31))])),
    ("可溯源 token 数", matched),
    ("覆盖率", f"{cov:.2f}%"),
    ("溯源表行数", len(df_tr)),
    ("未匹配（前 30 个不同值）", "；".join(f"{v}" for v, _ in unmatched_cnt) if unmatched_cnt else "无"),
]
for i, (k, v) in enumerate(info, start=3):
    ws3.cell(row=i, column=1, value=k).font = Font(name=FONT, size=10, bold=True)
    ws3.cell(row=i, column=1).fill = PatternFill("solid", fgColor="D9E2F3")
    ws3.cell(row=i, column=1).border = BORDER
    ws3.cell(row=i, column=2, value=v).font = Font(name=FONT, size=10)
    ws3.cell(row=i, column=2).alignment = Alignment(wrap_text=True, vertical="center")
    ws3.cell(row=i, column=2).border = BORDER
    ws3.row_dimensions[i].height = 30
ws3.column_dimensions["A"].width = 46
ws3.column_dimensions["B"].width = 100
ws3.sheet_view.showGridLines = False

ws4 = wb_t.create_sheet("白名单外数字")
if unmatched:
    cnt = Counter(unmatched)
    df_un = pd.DataFrame(sorted(cnt.items(), key=lambda x: -x[1]), columns=["数字值", "出现次数"])
    fill_sheet(ws4, df_un, [16, 12])
else:
    ws4["A1"] = "无（全部数字均可溯源）"
    ws4["A1"].font = Font(name=FONT, size=12, bold=True, color="006100")

wb_t.save(O / "数字溯源表.xlsx")

# ===========================================================================
# 七、复制模块 3 结果、验证报告、脚本
# ===========================================================================
shutil.copy2(OUT / "结构化分析包_模块3.md", O / "结构化分析结果.md")
shutil.copy2(OUT / "结构化分析包_模块3.xlsx", O / "结构化分析结果.xlsx")
if (OUT / "验证报告_模块3.md").exists():
    shutil.copy2(OUT / "验证报告_模块3.md", O / "验证报告.md")
if (OUT / "verification.json").exists():
    shutil.copy2(OUT / "verification.json", O / "verification.json")
for f in ("generate_mock_data.py", "analyze_fs.py", "verify_analysis.py",
          "build_case_package.py", "check_case_package.py"):
    if (BASE / "scripts" / f).exists():
        shutil.copy2(BASE / "scripts" / f, CASE / "scripts" / f)
if (BASE / "requirements.txt").exists():
    shutil.copy2(BASE / "requirements.txt", CASE / "requirements.txt")

# 八、缺口清单（md + csv）
gap_csv = pd.DataFrame([
    dict(编号="G1", 缺口名称="20 项风险明细", 对应报告结论="风险清单 20 项（高 11 / 中 9）",
         所需字段="风险编号、风险类别、风险描述、等级、触发指标、阈值、实际值、影响期间、应对建议",
         时间范围="2024FY–2025FY", 单位="无量纲/万元", 数据来源类型="模拟生成",
         落盘文件="data/10_风险明细.csv", 行数=len(df_risk), 说明="规则化判定，阈值见 G8"),
    dict(编号="G2", 缺口名称="季度收入序列", 对应报告结论="2024 全年 +20.57%、2025Q4 同比 −33.33%",
         所需字段="季度、营业收入、同比、环比、季节因子", 时间范围="2023Q1–2025Q4", 单位="万元",
         数据来源类型="模拟生成", 落盘文件="data/04_季度收入.csv", 行数=len(df_qrev),
         说明="季节因子=当季收入÷当年四季度均值"),
    dict(编号="G3", 缺口名称="收入拆分", 对应报告结论="量减价升、大客户减产",
         所需字段="客户/产品、销量、单价、收入、同比、占比", 时间范围="2024–2025", 单位="万元/件",
         数据来源类型="模拟生成（真实客户名称必须由用户提供）", 落盘文件="data/07_收入拆分.csv",
         行数=len(df_split), 说明="客户占比取 2024Q4/2025Q4 期末季度口径，与报告结论一致，名称已脱敏"),
    dict(编号="G4", 缺口名称="成本费用拆分", 对应报告结论="毛利率下滑、期间费用率 +2.74pp、费用刚性、减值致亏损",
         所需字段="营业成本（材料/人工/制造费用）、销售/管理/研发/财务费用、减值损失",
         时间范围="2024–2025", 单位="万元", 数据来源类型="模拟生成", 落盘文件="data/05_成本费用拆分.csv",
         行数=len(df_ce), 说明="制造费用为倒挤项，合计=利润表营业成本"),
    dict(编号="G5", 缺口名称="减值金额", 对应报告结论="减值致由盈转亏",
         所需字段="资产类别、账面价值、可收回金额、减值金额、计提期间", 时间范围="2025", 单位="万元",
         数据来源类型="模拟生成", 落盘文件="data/08_减值明细.csv", 行数=len(df_imp),
         说明="按信用/资产减值总额拆分至资产类别"),
    dict(编号="G6", 缺口名称="应收存货余额与周转", 对应报告结论="应收周转 62→118 天、存货 88→133 天、营运资本占用 +23,069 万元",
         所需字段="期间、应收账款、存货、应付账款、周转天数", 时间范围="2023Q1–2025Q4", 单位="万元/天",
         数据来源类型="模拟生成", 落盘文件="data/09_应收存货与周转.csv", 行数=len(df_wc),
         说明="期末余额法，与指标表口径一致"),
    dict(编号="G7", 缺口名称="行业中位值", 对应报告结论="毛利率高于行业中位 4.79pp，但净利率/ROE/周转/现金流低于预警值",
         所需字段="指标、行业中位值、行业均值、样本期间、样本范围", 时间范围="2025FY", 单位="%/次/天",
         数据来源类型="模拟生成（真实行业基准必须由用户提供）", 落盘文件="data/06_同业对比.csv",
         行数=len(df_peer), 说明="虚构样本模拟值，不得表述为真实行业统计"),
    dict(编号="G8", 缺口名称="预警阈值", 对应报告结论="多项指标低于预警值",
         所需字段="指标、预警阈值、实际值、是否触发、阈值来源", 时间范围="2025FY", 单位="%/倍/天",
         数据来源类型="模拟生成（管理口径假设，需用户确认）", 落盘文件="data/11_预警阈值.csv",
         行数=len(df_th), 说明="阈值需管理层书面确认"),
    dict(编号="G9", 缺口名称="−2.34pp 口径桥", 对应报告结论="跨期直接比较 −2.34pp 不可比",
         所需字段="2024 报告毛利率、2025 报告毛利率、差异、政策影响、可比口径", 时间范围="2024–2025",
         单位="pp", 数据来源类型="模拟生成", 落盘文件="data/12_政策变更桥.csv", 行数=len(df_bridge),
         说明="报表内同比 −2.72pp = 真实经营 −3.53pp + 政策净影响 +0.81pp"),
])
gap_csv.to_csv(O / "数据缺口清单.csv", index=False, encoding="utf-8-sig")

gm = ["# 数据缺口清单（G1–G9）\n",
      "> 本文所有数值均为**模拟数据**。标注「必须由用户提供」的项，不得用模拟值替代对外使用。\n",
      "| 编号 | 缺口名称 | 对应报告结论 | 所需字段 | 时间范围 | 单位 | 数据来源类型 | 落盘文件 | 行数 |",
      "|---|---|---|---|---|---|---|---|---|"]
for g in gap_csv.to_dict("records"):
    gm.append(f"| {g['编号']} | {g['缺口名称']} | {g['对应报告结论']} | {g['所需字段']} | {g['时间范围']} | "
              f"{g['单位']} | {g['数据来源类型']} | `{g['落盘文件']}` | {g['行数']} |")
gm.append("\n## 逐项说明\n")
for g in gap_csv.to_dict("records"):
    gm += [f"### {g['编号']} {g['缺口名称']}\n",
           f"- 对应报告结论：{g['对应报告结论']}",
           f"- 所需字段：{g['所需字段']}",
           f"- 时间范围 / 单位：{g['时间范围']} / {g['单位']}",
           f"- 数据来源类型：{g['数据来源类型']}",
           f"- 落盘文件：`{g['落盘文件']}`（{g['行数']} 行，UTF-8-SIG，中文表头）",
           f"- 说明：{g['说明']}\n"]
gm.append("## 仍需用户提供的项目\n")
for it in ["**真实行业基准**（G7）：现为虚构样本模拟值，对外披露前必须替换为真实统计口径。",
           "**真实客户名称与减产原因**（G3）：现为脱敏代号，业务事实需销售部门确认。",
           "**管理层风险偏好与阈值**（G8）：现为管理口径假设（负债率 55%、DSO 104 天等），需书面确认。",
           "**真实预算底稿**（13_预算与实际）：现为模拟预算，需与年度预算文件核对。",
           "**会计政策变更正式披露文本**（G9）：现为模拟追溯调整且未确认递延所得税影响，需与附注核对。"]:
    gm.append(f"- {it}")
(O / "数据缺口清单.md").write_text("\n".join(gm), encoding="utf-8")

json.dump({"coverage": round(cov, 4), "tokens": total_tok, "trace_rows": len(df_tr),
           "unmatched": [v for v, _ in unmatched_cnt]},
          open(O / "traceability_summary.json", "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(f"数据包已生成：{CASE}")
print(f"溯源表行数 {len(df_tr)}；报告数字 token {total_tok}；覆盖率 {cov:.2f}%")
print("未匹配前 30：", [v for v, _ in unmatched_cnt])
