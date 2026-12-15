# -*- coding: utf-8 -*-
"""
模块 3「财务报表与经营分析」——分析执行脚本

输入：data/mock/*.csv（由 generate_mock_data.py 生成）
输出：
  - output/结构化分析包_模块3.xlsx
  - output/结构化分析包_模块3.md
  - output/analysis_results.json（关键数字，供校验与测试记录引用）

分析框架：
  1. 静态指标（规模/盈利/营运/偿债/现金流 五组）
  2. 跨期趋势（8 个季度 + 2 个年度，含环比与同比）
  3. 预算-实际差异（含收入量价分解）
  4. 同业对比（公司 vs 行业中位/优秀/预警）
  5. 会计政策变更影响与可比口径还原
  6. 风险清单（规则化判定 + 等级）
  7. 结论与建议
"""

from __future__ import annotations

import json
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

BASE_DIR = Path(__file__).resolve().parents[1]
DATA_DIR = BASE_DIR / "data" / "mock"
OUT_DIR = BASE_DIR / "output"
OUT_DIR.mkdir(parents=True, exist_ok=True)

TAX_RATE = 0.15
ANALYSIS_Q = [f"2024Q{q}" for q in (1, 2, 3, 4)] + [f"2025Q{q}" for q in (1, 2, 3, 4)]
FY_LIST = ["2024FY", "2025FY"]

FLOW_COLS = ["营业收入", "营业成本", "毛利", "销售费用", "管理费用", "研发费用",
             "财务费用", "其中：利息支出", "其他收益", "投资收益", "信用减值损失",
             "资产减值损失", "营业利润", "利润总额", "所得税费用", "净利润", "折旧摊销",
             "经营活动现金流量净额", "购建固定资产等支付的现金"]
BAL_COLS = ["货币资金", "应收票据", "应收账款", "存货", "应付票据", "应付账款",
            "流动资产合计", "流动负债合计", "负债合计", "资产总计", "所有者权益合计",
            "短期借款", "长期借款", "一年内到期的非流动负债", "存货_加权平均口径", "存货_FIFO层"]

# ---------------------------------------------------------------------------
# 一、读取数据
# ---------------------------------------------------------------------------
df_is = pd.read_csv(DATA_DIR / "income_statement.csv")
df_bs = pd.read_csv(DATA_DIR / "balance_sheet.csv")
df_cf = pd.read_csv(DATA_DIR / "cash_flow.csv")
df_budget = pd.read_csv(DATA_DIR / "budget_2025.csv")
df_bench = pd.read_csv(DATA_DIR / "industry_benchmark.csv")
df_policy = pd.read_csv(DATA_DIR / "policy_change.csv")
df_driver = pd.read_csv(DATA_DIR / "sales_drivers.csv")
meta = json.loads((DATA_DIR / "generation_params.json").read_text(encoding="utf-8"))

m = df_is.merge(df_bs.drop(columns=["期间类型"]), on="期间").merge(
    df_cf.drop(columns=["期间类型"]).drop(columns=["净利润", "折旧摊销"]), on="期间")
m = m.merge(df_driver.drop(columns=["营业收入"]), on="期间")
PERIODS = list(m["期间"])
IDX = {p: i for i, p in enumerate(PERIODS)}

# ---------------------------------------------------------------------------
# 二、指标计算引擎
# ---------------------------------------------------------------------------
def flows(i_end: int, n: int = 4) -> dict:
    sl = slice(i_end - n + 1, i_end + 1)
    out = {c: float(m[c].iloc[sl].sum()) for c in FLOW_COLS}
    out["三项费用"] = out["销售费用"] + out["管理费用"] + out["研发费用"]
    out["有息负债"] = float(m["短期借款"].iloc[i_end] + m["长期借款"].iloc[i_end]
                        + m["一年内到期的非流动负债"].iloc[i_end])
    return out


def bal(i: int) -> dict:
    out = {c: float(m[c].iloc[i]) for c in BAL_COLS}
    out["有息负债"] = out["短期借款"] + out["长期借款"] + out["一年内到期的非流动负债"]
    return out


def calc(fl: dict, b0: dict, b1: dict) -> dict:
    """核心指标计算：fl 为区间流量合计，b0/b1 为期初/期末余额。"""
    avg = lambda k: (b0[k] + b1[k]) / 2.0  # noqa: E731
    rev, cogs, ni = fl["营业收入"], fl["营业成本"], fl["净利润"]
    r = {}
    r["营业收入"] = rev
    r["营业成本"] = cogs
    r["毛利"] = fl["毛利"]
    r["毛利率"] = fl["毛利"] / rev * 100 if rev else np.nan
    r["期间费用率"] = fl["三项费用"] / rev * 100 if rev else np.nan
    r["营业利润率"] = fl["营业利润"] / rev * 100 if rev else np.nan
    r["净利润"] = ni
    r["净利率"] = ni / rev * 100 if rev else np.nan
    nonrec = fl["其他收益"] + fl["投资收益"]
    r["扣非净利润"] = ni - nonrec * (1 - TAX_RATE)
    r["非经常性损益占利润总额"] = nonrec / fl["利润总额"] * 100 if fl["利润总额"] > 0 else np.nan

    eq_avg, ta_avg = avg("所有者权益合计"), avg("资产总计")
    r["ROE"] = ni / eq_avg * 100 if eq_avg > 0 else np.nan
    r["ROA"] = ni / ta_avg * 100 if ta_avg > 0 else np.nan
    r["总资产周转率"] = rev / ta_avg if ta_avg > 0 else np.nan

    r["应收账款周转天数"] = b1["应收账款"] / rev * 365 if rev else np.nan
    r["存货周转天数"] = b1["存货"] / cogs * 365 if cogs else np.nan
    r["应付账款周转天数"] = b1["应付账款"] / cogs * 365 if cogs else np.nan
    r["现金转换周期"] = r["应收账款周转天数"] + r["存货周转天数"] - r["应付账款周转天数"]

    r["资产负债率"] = b1["负债合计"] / b1["资产总计"] * 100
    r["有息负债"] = b1["有息负债"]
    r["有息负债率"] = b1["有息负债"] / b1["资产总计"] * 100
    r["流动比率"] = b1["流动资产合计"] / b1["流动负债合计"] if b1["流动负债合计"] else np.nan
    r["速动比率"] = (b1["流动资产合计"] - b1["存货"]) / b1["流动负债合计"] if b1["流动负债合计"] else np.nan
    r["现金比率"] = b1["货币资金"] / b1["流动负债合计"] if b1["流动负债合计"] else np.nan
    r["利息保障倍数"] = (fl["利润总额"] + fl["财务费用"]) / fl["财务费用"] if fl["财务费用"] else np.nan
    ebitda = fl["利润总额"] + fl["财务费用"] + fl["折旧摊销"]
    r["EBITDA"] = ebitda
    r["净负债/EBITDA"] = (b1["有息负债"] - b1["货币资金"]) / ebitda if ebitda > 0 else np.nan

    r["经营活动现金流量净额"] = fl["经营活动现金流量净额"]
    r["经营现金流/营业收入"] = fl["经营活动现金流量净额"] / rev * 100 if rev else np.nan
    r["盈余现金保障倍数"] = fl["经营活动现金流量净额"] / ni if ni > 0 else np.nan
    r["资本开支"] = fl["购建固定资产等支付的现金"]
    r["自由现金流"] = fl["经营活动现金流量净额"] - fl["购建固定资产等支付的现金"]
    return r


def yoy(cur: float, prev: float) -> float:
    if prev is None or prev == 0 or pd.isna(prev) or pd.isna(cur):
        return np.nan
    return (cur / prev - 1) * 100


# ---- 季度（TTM）与年度指标 ----
rows = []
for p in ANALYSIS_Q:
    i = IDX[p]
    r = calc(flows(i, 4), bal(i - 4), bal(i))
    r["期间"] = p
    r["收入同比"] = yoy(float(m["营业收入"].iloc[i]), float(m["营业收入"].iloc[i - 4]))
    r["净利润同比"] = yoy(float(m["净利润"].iloc[i]), float(m["净利润"].iloc[i - 4]))
    r["应收账款同比"] = yoy(float(m["应收账款"].iloc[i]), float(m["应收账款"].iloc[i - 4]))
    r["存货同比"] = yoy(float(m["存货"].iloc[i]), float(m["存货"].iloc[i - 4]))
    r["单季收入"] = float(m["营业收入"].iloc[i])
    r["单季净利"] = float(m["净利润"].iloc[i])
    r["单季OCF"] = float(m["经营活动现金流量净额"].iloc[i])
    r["单季毛利率"] = float(m["毛利"].iloc[i]) / float(m["营业收入"].iloc[i]) * 100
    rows.append(r)

for fy, ys in (("2024FY", "2024"), ("2025FY", "2025")):
    i_end = IDX[f"{ys}Q4"]
    i_beg = IDX[f"{ys}Q1"] - 1
    r = calc(flows(i_end, 4), bal(i_beg), bal(i_end))
    r["期间"] = fy
    if ys == "2025":
        r["收入同比"] = yoy(flows(i_end, 4)["营业收入"], flows(IDX["2024Q4"], 4)["营业收入"])
        r["净利润同比"] = yoy(flows(i_end, 4)["净利润"], flows(IDX["2024Q4"], 4)["净利润"])
    else:
        r["收入同比"] = yoy(flows(i_end, 4)["营业收入"], flows(IDX["2023Q4"], 4)["营业收入"])
        r["净利润同比"] = yoy(flows(i_end, 4)["净利润"], flows(IDX["2023Q4"], 4)["净利润"])
    r["应收账款同比"] = yoy(bal(i_end)["应收账款"], bal(i_beg)["应收账款"])
    r["存货同比"] = yoy(bal(i_end)["存货"], bal(i_beg)["存货"])
    r["单季收入"] = flows(i_end, 4)["营业收入"]
    r["单季净利"] = flows(i_end, 4)["净利润"]
    r["单季OCF"] = flows(i_end, 4)["经营活动现金流量净额"]
    r["单季毛利率"] = r["毛利率"]
    rows.append(r)

df_ind = pd.DataFrame(rows).set_index("期间")

IND_META = [
    ("营业收入", "规模", "万元", "滚动4季合计（年度列=全年）", "amt"),
    ("毛利", "规模", "万元", "同上", "amt"),
    ("毛利率", "盈利", "%", "毛利/营业收入", "pct"),
    ("期间费用率", "盈利", "%", "销售+管理+研发费用/营业收入", "pct"),
    ("营业利润率", "盈利", "%", "营业利润/营业收入", "pct"),
    ("净利润", "盈利", "万元", "滚动4季合计", "amt"),
    ("净利率", "盈利", "%", "净利润/营业收入", "pct"),
    ("扣非净利润", "盈利", "万元", "净利润-（其他收益+投资收益）×(1-15%)", "amt"),
    ("非经常性损益占利润总额", "盈利", "%", "其他收益+投资收益 / 利润总额", "pct"),
    ("ROE", "回报", "%", "净利润/平均所有者权益（未年化，已为滚动4季）", "pct"),
    ("ROA", "回报", "%", "净利润/平均总资产", "pct"),
    ("总资产周转率", "回报", "次", "营业收入/平均总资产", "num"),
    ("应收账款周转天数", "营运", "天", "期末应收账款/营业收入×365（期末法，与设计参数一致）", "num"),
    ("存货周转天数", "营运", "天", "期末存货/营业成本×365（期末法）", "num"),
    ("应付账款周转天数", "营运", "天", "期末应付账款/营业成本×365（期末法）", "num"),
    ("现金转换周期", "营运", "天", "应收天数+存货天数-应付天数", "num"),
    ("应收账款同比", "营运", "%", "期末余额同比（单季口径）", "pct"),
    ("存货同比", "营运", "%", "期末余额同比（单季口径）", "pct"),
    ("收入同比", "营运", "%", "单季营业收入同比（与定期报告口径一致）", "pct"),
    ("净利润同比", "营运", "%", "单季净利润同比", "pct"),
    ("资产负债率", "偿债", "%", "负债合计/资产总计", "pct"),
    ("有息负债", "偿债", "万元", "短期借款+长期借款+一年内到期非流动负债", "amt"),
    ("有息负债率", "偿债", "%", "有息负债/资产总计", "pct"),
    ("流动比率", "偿债", "倍", "流动资产/流动负债", "num"),
    ("速动比率", "偿债", "倍", "(流动资产-存货)/流动负债", "num"),
    ("现金比率", "偿债", "倍", "货币资金/流动负债", "num"),
    ("利息保障倍数", "偿债", "倍", "(利润总额+财务费用)/财务费用", "num"),
    ("净负债/EBITDA", "偿债", "倍", "(有息负债-货币资金)/EBITDA", "num"),
    ("经营活动现金流量净额", "现金流", "万元", "滚动4季合计", "amt"),
    ("经营现金流/营业收入", "现金流", "%", "经营现金流净额/营业收入", "pct"),
    ("盈余现金保障倍数", "现金流", "倍", "经营现金流净额/净利润（净利≤0 时不适用，以「不适用」列示）", "num"),
    ("资本开支", "现金流", "万元", "购建固定资产、无形资产和其他长期资产支付的现金", "amt"),
    ("自由现金流", "现金流", "万元", "经营现金流净额-资本开支", "amt"),
]

df_ind_view = pd.DataFrame(
    {name: df_ind[name] for name, *_ in IND_META},
    index=ANALYSIS_Q + FY_LIST).T
df_ind_view.insert(0, "口径说明", [x[3] for x in IND_META])
df_ind_view.insert(0, "单位", [x[2] for x in IND_META])
df_ind_view.insert(0, "分组", [x[1] for x in IND_META])

# ---------------------------------------------------------------------------
# 三、跨期趋势（季度序列 + 环比/同比）
# ---------------------------------------------------------------------------
trend_rows = []
for p in ANALYSIS_Q:
    i = IDX[p]
    d = {
        "期间": p,
        "营业收入": float(m["营业收入"].iloc[i]),
        "收入环比(%)": (float(m["营业收入"].iloc[i]) / float(m["营业收入"].iloc[i - 1]) - 1) * 100 if i > 0 else np.nan,
        "收入同比(%)": yoy(float(m["营业收入"].iloc[i]), float(m["营业收入"].iloc[i - 4])),
        "销量(万件)": float(m["销量(万件)"].iloc[i]),
        "平均单价(元/件)": float(m["平均单价(元/件)"].iloc[i]),
        "毛利率(%)": float(m["毛利"].iloc[i]) / float(m["营业收入"].iloc[i]) * 100,
        "净利润": float(m["净利润"].iloc[i]),
        "净利率(%)": float(m["净利润"].iloc[i]) / float(m["营业收入"].iloc[i]) * 100,
        "经营活动现金流量净额": float(m["经营活动现金流量净额"].iloc[i]),
        "应收账款": float(m["应收账款"].iloc[i]),
        "存货": float(m["存货"].iloc[i]),
        "应付账款": float(m["应付账款"].iloc[i]),
        "有息负债": float(bal(i)["有息负债"]),
        "资产负债率(%)": float(m["负债合计"].iloc[i]) / float(m["资产总计"].iloc[i]) * 100,
        "流动比率": float(m["流动资产合计"].iloc[i]) / float(m["流动负债合计"].iloc[i]),
        "合同负债": float(m["合同负债"].iloc[i]),
        "前五大客户占比(%)": float(m["前五大客户收入占比(%)"].iloc[i]),
    }
    trend_rows.append(d)
df_trend = pd.DataFrame(trend_rows)

df_annual = pd.DataFrame({
    "年度": ["2023FY", "2024FY", "2025FY"],
    "营业收入": [float(m[m["期间"].str.startswith(y)]["营业收入"].sum()) for y in ("2023", "2024", "2025")],
    "毛利": [float(m[m["期间"].str.startswith(y)]["毛利"].sum()) for y in ("2023", "2024", "2025")],
    "净利润": [float(m[m["期间"].str.startswith(y)]["净利润"].sum()) for y in ("2023", "2024", "2025")],
    "经营活动现金流量净额": [float(m[m["期间"].str.startswith(y)]["经营活动现金流量净额"].sum())
                    for y in ("2023", "2024", "2025")],
})
df_annual["毛利率(%)"] = df_annual["毛利"] / df_annual["营业收入"] * 100
df_annual["净利率(%)"] = df_annual["净利润"] / df_annual["营业收入"] * 100
df_annual["收入同比(%)"] = df_annual["营业收入"].pct_change() * 100
df_annual["净利润同比(%)"] = df_annual["净利润"].pct_change() * 100

# ---------------------------------------------------------------------------
# 四、预算-实际差异（2025 年）
# ---------------------------------------------------------------------------
act = {}
for q in ["2025Q1", "2025Q2", "2025Q3", "2025Q4"]:
    i = IDX[q]
    act[q] = {
        "销量": float(m["销量(万件)"].iloc[i]),
        "单价": float(m["平均单价(元/件)"].iloc[i]),
        "营业收入": float(m["营业收入"].iloc[i]),
        "营业成本": float(m["营业成本"].iloc[i]),
        "毛利": float(m["毛利"].iloc[i]),
        "期间费用": float(m["三项费用"].iloc[i]) if "三项费用" in m.columns else
                    float(m[["销售费用", "管理费用", "研发费用"]].iloc[i].sum()),
        "净利润": float(m["净利润"].iloc[i]),
        "经营现金流": float(m["经营活动现金流量净额"].iloc[i]),
        "资本开支": float(m["购建固定资产等支付的现金"].iloc[i]),
    }
i25 = IDX["2025Q4"]
act["2025FY"] = {
    "销量": float(m["销量(万件)"].iloc[8:12].sum()),
    "单价": float(flows(i25, 4)["营业收入"] / m["销量(万件)"].iloc[8:12].sum()),
    "营业收入": float(flows(i25, 4)["营业收入"]),
    "营业成本": float(flows(i25, 4)["营业成本"]),
    "毛利": float(flows(i25, 4)["毛利"]),
    "期间费用": float(m[["销售费用", "管理费用", "研发费用"]].iloc[8:12].sum().sum()),
    "净利润": float(flows(i25, 4)["净利润"]),
    "经营现金流": float(flows(i25, 4)["经营活动现金流量净额"]),
    "资本开支": float(flows(i25, 4)["购建固定资产等支付的现金"]),
}

bud = df_budget.set_index("期间")
bv_rows = []
for key, label, bud_col, fmt in [
    ("销量", "销量(万件)", "销量_预算(万件)", "num"),
    ("单价", "平均单价(元/件)", "单价_预算(元/件)", "num"),
    ("营业收入", "营业收入(万元)", "营业收入", "amt"),
    ("营业成本", "营业成本(万元)", "营业成本", "amt"),
    ("毛利", "毛利(万元)", "毛利", "amt"),
    ("期间费用", "期间费用(万元)", None, "amt"),
    ("净利润", "净利润(万元)", "净利润", "amt"),
    ("经营现金流", "经营活动现金流量净额(万元)", "经营活动现金流量净额", "amt"),
    ("资本开支", "资本开支(万元)", "资本开支", "amt"),
]:
    for p in ["2025Q1", "2025Q2", "2025Q3", "2025Q4", "2025FY"]:
        if bud_col is None:
            b = float(bud.loc[p, ["销售费用", "管理费用", "研发费用"]].sum())
        else:
            b = float(bud.loc[p, bud_col])
        a = act[p][key]
        bv_rows.append({
            "指标": label, "期间": p, "预算": b, "实际": a,
            "差异额": a - b, "差异率(%)": (a / b - 1) * 100 if b else np.nan,
            "完成率(%)": a / b * 100 if b else np.nan, "_fmt": fmt,
        })
df_bv_raw = pd.DataFrame(bv_rows)

# 毛利率 / 期间费用率 单独比较（比率类不适合差异额）
rate_rows = []
for p in ["2025Q1", "2025Q2", "2025Q3", "2025Q4", "2025FY"]:
    bgm = float(bud.loc[p, "毛利率(%)"])
    agm = act[p]["毛利"] / act[p]["营业收入"] * 100
    bop = float(bud.loc[p, ["销售费用", "管理费用", "研发费用"]].sum()) / float(bud.loc[p, "营业收入"]) * 100
    aop = act[p]["期间费用"] / act[p]["营业收入"] * 100
    rate_rows.append({"指标": "毛利率(%)", "期间": p, "预算": bgm, "实际": agm,
                      "差异额": agm - bgm, "差异率(%)": np.nan, "完成率(%)": np.nan, "_fmt": "pct"})
    rate_rows.append({"指标": "期间费用率(%)", "期间": p, "预算": bop, "实际": aop,
                      "差异额": aop - bop, "差异率(%)": np.nan, "完成率(%)": np.nan, "_fmt": "pct"})
df_rate = pd.DataFrame(rate_rows)

# 收入量价分解（全年）
b_vol_fy = float(bud.loc["2025FY", "销量_预算(万件)"])
b_price_fy = float(bud.loc["2025FY", "单价_预算(元/件)"])
a_vol_fy = act["2025FY"]["销量"]
a_price_fy = act["2025FY"]["单价"]
vol_effect = (a_vol_fy - b_vol_fy) * b_price_fy
price_effect = b_vol_fy * (a_price_fy - b_price_fy)
cross_effect = (a_vol_fy - b_vol_fy) * (a_price_fy - b_price_fy)
rev_gap = act["2025FY"]["营业收入"] - float(bud.loc["2025FY", "营业收入"])

df_bv = pd.concat([df_bv_raw, df_rate], ignore_index=True)

# ---------------------------------------------------------------------------
# 五、同业对比
# ---------------------------------------------------------------------------
peer_map = {
    "毛利率": "毛利率", "净利率": "净利率", "ROE": "ROE(摊薄)", "资产负债率": "资产负债率",
    "应收账款周转天数": "应收账款周转天数", "存货周转天数": "存货周转天数",
    "流动比率": "流动比率", "期间费用率": "期间费用率",
    "经营现金流/营业收入": "经营现金流/营业收入", "收入同比": "营业收入增长率",
}


def judge(v: float, med: float, p75: float, p25: float, direction: str) -> str:
    if pd.isna(v):
        return "不适用"
    if direction == "越低越好":
        if v <= p75:
            return "优于行业优秀值"
        if v > p25:
            return "劣于行业预警值"
    else:  # 越高越好 / 适中偏高
        if v >= p75:
            return "优于行业优秀值"
        if v < p25:
            return "劣于行业预警值"
    return "处于行业中间区间"

peer_rows = []
for comp_key, bench_key in peer_map.items():
    b = df_bench[df_bench["指标"] == bench_key]
    if b.empty:
        continue
    b = b.iloc[0]
    for fy, y in (("2024FY", "2024"), ("2025FY", "2025")):
        v = float(df_ind.loc[fy, comp_key])
        med = float(b[f"{y}_行业中位"])
        p75 = float(b[f"{y}_行业优秀"])
        p25 = float(b[f"{y}_行业预警"])
        peer_rows.append({
            "指标": bench_key, "期间": fy, "公司": v, "行业中位": med,
            "行业优秀(p75)": p75, "行业预警(p25)": p25,
            "与中位差": v - med, "评价": judge(v, med, p75, p25, b["评价方向"]),
            "评价方向": b["评价方向"],
            "样本数": int(b[f"样本数_{y}"]),
        })
df_peer = pd.DataFrame(peer_rows)
df_peer_wide = df_peer.pivot(index="指标", columns="期间",
                             values=["公司", "行业中位", "与中位差", "评价"])

# ---------------------------------------------------------------------------
# 六、会计政策变更影响与可比口径还原
# ---------------------------------------------------------------------------
pol = df_policy.set_index("期间")
fy24_rep_cogs = float(df_is[df_is["期间"].str.startswith("2024")]["营业成本"].sum())
fy24_orig_cogs = float(pol.loc[[f"2024Q{q}" for q in (1, 2, 3, 4)], "营业成本_原政策(加权平均)"].sum())
fy25_rep_cogs = float(df_is[df_is["期间"].str.startswith("2025")]["营业成本"].sum())
fy25_orig_cogs = float(pol.loc[[f"2025Q{q}" for q in (1, 2, 3, 4)], "营业成本_原政策(加权平均)"].sum())
rev24 = float(df_ind.loc["2024FY", "营业收入"])
rev25 = float(df_ind.loc["2025FY", "营业收入"])

gm24_rep = (rev24 - fy24_rep_cogs) / rev24 * 100
gm24_orig = (rev24 - fy24_orig_cogs) / rev24 * 100
gm25_rep = (rev25 - fy25_rep_cogs) / rev25 * 100
gm25_orig = (rev25 - fy25_orig_cogs) / rev25 * 100

eff_base = gm24_rep - gm24_orig          # 基期（2024 比较数）重述影响
eff_cur = gm25_rep - gm25_orig           # 本期政策影响
chg_reported = gm25_rep - gm24_rep        # 报表内同比（两期均为 FIFO，口径一致）
chg_real = gm25_orig - gm24_orig          # 真实经营（同为加权平均口径）
net_policy = chg_reported - chg_real      # 政策变更净影响 = 本期 − 基期
cross_period = gm25_rep - gm24_orig       # 跨报告期直接比较（口径不可比，仅作警示）

policy_rows = [
    ("2024 年毛利率（2024 年报原披露：加权平均法）", gm24_orig, "%"),
    ("加：追溯调整（先进先出法重述 2024 年比较数）", eff_base, "pp"),
    ("2024 年毛利率（2025 年报比较数：先进先出法）", gm24_rep, "%"),
    ("2025 年毛利率（报告口径：先进先出法）", gm25_rep, "%"),
    ("报表内同比变动（2025 报告 − 2024 重述）", chg_reported, "pp"),
    ("还原：2025 年毛利率（原政策口径：加权平均法）", gm25_orig, "%"),
    ("本期会计政策影响（2025 报告 − 2025 原政策）", eff_cur, "pp"),
    ("剔除政策影响后的真实经营变动（2025 原政策 − 2024 原政策）", chg_real, "pp"),
    ("政策变更净影响（本期影响 − 基期影响）", net_policy, "pp"),
    ("勾稽：真实经营变动 + 政策净影响", chg_real + net_policy, "pp"),
    ("警示：2024 年报原披露数 vs 2025 报告数（跨报告期，口径不可比）", cross_period, "pp"),
]
df_policy_bridge = pd.DataFrame(policy_rows, columns=["项目", "数值", "单位"])

df_policy_detail = df_policy.copy()
df_policy_detail["营业成本影响占营业成本比(%)"] = (
    df_policy_detail["营业成本影响额(减少)"] / df_policy_detail["营业成本_原政策(加权平均)"] * 100)

# ---------------------------------------------------------------------------
# 七、风险清单（规则化）
# ---------------------------------------------------------------------------
fy24, fy25 = df_ind.loc["2024FY"], df_ind.loc["2025FY"]
q4 = df_ind.loc["2025Q4"]
b24 = bal(IDX["2024Q4"])
b25 = bal(IDX["2025Q4"])
bench = df_bench.set_index("指标")
cash_short = b25["货币资金"] / (b25["短期借款"] + b25["一年内到期的非流动负债"])
short_ratio_25 = (b25["短期借款"] + b25["一年内到期的非流动负债"]) / b25["有息负债"] * 100
short_ratio_24 = (b24["短期借款"] + b24["一年内到期的非流动负债"]) / b24["有息负债"] * 100
ar_gap = fy25["应收账款同比"] - fy25["收入同比"]
inv_gap = fy25["存货同比"] - fy25["收入同比"]
impair_total = float(m[["信用减值损失", "资产减值损失"]].iloc[8:12].sum().sum())
impair_ratio = abs(impair_total) / rev25 * 100
impair_ratio_24 = abs(float(m[["信用减值损失", "资产减值损失"]].iloc[4:8].sum().sum())) / rev24 * 100
contract_chg = (float(m["合同负债"].iloc[11]) / float(m["合同负债"].iloc[7]) - 1) * 100
budget_rate = act["2025FY"]["营业收入"] / float(bud.loc["2025FY", "营业收入"]) * 100

RISKS = []


def add_risk(code, cat, level, fact, basis, impact, action):
    RISKS.append({"编号": code, "风险类别": cat, "等级": level, "事实数据": fact,
                  "判定依据(阈值/规则)": basis, "影响": impact, "应对建议": action})


if fy25["收入同比"] < -5:
    add_risk("R01", "收入规模", "高",
             f"2025 年营业收入 {rev25:,.0f} 万元，同比 {fy25['收入同比']:.2f}%；"
             f"Q4 单季收入 {q4['单季收入']:,.0f} 万元，同比 {q4['收入同比']:.2f}%",
             "全年收入同比 < -5%", "收入基础收缩，固定成本摊薄能力下降，2026 年预算基础不稳",
             "以 Q4 年化收入为基准重编 2026 年预算，同步下调产能规划与采购承诺")
top5 = float(m["前五大客户收入占比(%)"].iloc[11])
top1 = float(m["第一大客户收入占比(%)"].iloc[11])
if top5 > 60:
    add_risk("R02", "客户集中", "中",
             f"前五大客户收入占比 {top5:.1f}%，第一大客户 {top1:.1f}%"
             f"（2024Q4 分别为 {float(m['前五大客户收入占比(%)'].iloc[7]):.1f}%/"
             f"{float(m['第一大客户收入占比(%)'].iloc[7]):.1f}%）",
             "前五大占比 > 60% 且第一大 > 30%", "单一客户减产直接冲击收入（2025Q3-Q4 已兑现）",
             "推进第二、第三客户放量，将第一大客户占比压降至 25% 以内")
if fy25["毛利率"] - fy24["毛利率"] < -2:
    add_risk("R03", "盈利能力", "高",
             f"报表内同比毛利率 {gm24_rep:.2f}% → {gm25_rep:.2f}%（{chg_reported:+.2f}pp）；"
             f"剔除会计政策影响后真实下降 {abs(chg_real):.2f}pp（原政策口径 {gm24_orig:.2f}%→{gm25_orig:.2f}%）",
             "可比口径毛利率同比 < -2pp", "毛利空间被成本上涨与售价下行双向挤压",
             "锁定主要原材料价格（长协/套保），并对低毛利产品线做价格-成本重估")
if abs(eff_cur) >= 1:
    add_risk("R04", "会计政策与可比性", "中",
             f"存货计价改为先进先出法，2025 年营业成本较原政策减少 "
             f"{abs(fy25_orig_cogs - fy25_rep_cogs):,.0f} 万元，毛利率抬升 {eff_cur:.2f}pp；"
             f"期末存货 FIFO 层 {float(b25['存货_FIFO层']):,.0f} 万元",
             "政策变更对毛利率影响 ≥ 1pp，需单独披露并还原可比口径",
             f"政策净影响 {net_policy:+.2f}pp，使报表内毛利率降幅（{chg_reported:+.2f}pp）"
             f"小于真实经营降幅（{chg_real:+.2f}pp），恶化程度被掩盖约 "
             f"{abs(net_policy) / abs(chg_real) * 100:.0f}%",
             "附注量化披露政策变更影响；内部分析统一使用可比口径（原政策还原）")
if fy25["净利润"] < 0 <= fy24["净利润"]:
    add_risk("R05", "盈利能力", "高",
             f"净利润由 2024 年 {fy24['净利润']:,.0f} 万元转为本期 {fy25['净利润']:,.0f} 万元，同比 {fy25['净利润同比']:.2f}%",
             "本期净利 < 0 且上期 > 0（由盈转亏）", "触发业绩预告修正与银行授信复审风险",
             "立即启动业绩预告与授信沟通；区分一次性减值与经常性亏损")
if fy25["期间费用率"] - fy24["期间费用率"] > 1.5:
    add_risk("R06", "费用管控", "中",
             f"期间费用率 {fy24['期间费用率']:.2f}% → {fy25['期间费用率']:.2f}%（+{fy25['期间费用率'] - fy24['期间费用率']:.2f}pp），"
             f"收入下降 {abs(fy25['收入同比']):.1f}% 而费用刚性",
             "期间费用率同比上升 > 1.5pp", "费用刚性放大收入下滑对利润的冲击",
             "按季度滚动编制费用弹性预算，销售人员与研发项目做投入产出复核")
if q4["应收账款周转天数"] > float(bench.loc["应收账款周转天数", "2025_行业中位"]) * 1.3:
    add_risk("R07", "营运资本-应收", "高",
             f"应收账款周转天数 {q4['应收账款周转天数']:.0f} 天（行业中位 "
             f"{float(bench.loc['应收账款周转天数', '2025_行业中位']):.0f} 天），应收余额 "
             f"{b25['应收账款']:,.0f} 万元，同比 {fy25['应收账款同比']:.1f}%",
             "周转天数 > 行业中位×1.3 或同比增加 > 20 天", "回款周期拉长占用现金，坏账敞口扩大（本期信用减值 "
             f"{abs(float(m['信用减值损失'].iloc[8:12].sum())):,.0f} 万元）",
             f"对逾期超 90 天客户启动专项清收与账期重签，目标 DSO 回到 85 天，可释放现金约 "
             f"{(q4['应收账款周转天数'] - 85) / 365 * rev25:,.0f} 万元")
if ar_gap > 20:
    add_risk("R08", "营运资本-应收", "高",
             f"应收账款同比 {fy25['应收账款同比']:+.1f}%，收入同比 {fy25['收入同比']:+.1f}%，剪刀差 {ar_gap:.1f}pp",
             "应收增速 − 收入增速 > 20pp", "收入质量下降，存在放宽信用政策换取收入的迹象",
             "核查新增应收的账龄结构与信用政策变更，评估是否放宽信用期")
if q4["存货周转天数"] > float(bench.loc["存货周转天数", "2025_行业中位"]) * 1.3:
    add_risk("R09", "营运资本-存货", "高",
             f"存货周转天数 {q4['存货周转天数']:.0f} 天（行业中位 "
             f"{float(bench.loc['存货周转天数', '2025_行业中位']):.0f} 天），存货余额 {b25['存货']:,.0f} 万元，"
             f"同比 {fy25['存货同比']:+.1f}%",
             "周转天数 > 行业中位×1.3 或同比增加 > 25 天", "存货跌价风险上升（本期资产减值 "
             f"{abs(float(m['资产减值损失'].iloc[8:12].sum())):,.0f} 万元）",
             f"以销定产 + 呆滞料清单管理，目标 DIO 回落至 110 天，可释放现金约 "
             f"{(q4['存货周转天数'] - 110) / 365 * fy25['营业成本']:,.0f} 万元")
if inv_gap > 20:
    add_risk("R10", "营运资本-存货", "中",
             f"存货同比 {fy25['存货同比']:+.1f}%，收入同比 {fy25['收入同比']:+.1f}%，剪刀差 {inv_gap:.1f}pp",
             "存货增速 − 收入增速 > 20pp", "备货与需求脱节，占用现金且增加跌价敞口",
             "冻结非刚性采购，按周滚动调整排产与安全库存")
if fy25["经营活动现金流量净额"] < 0:
    add_risk("R11", "现金流", "高",
             f"2025 年经营活动现金流量净额 {fy25['经营活动现金流量净额']:,.0f} 万元（2024 年 "
             f"{fy24['经营活动现金流量净额']:,.0f} 万元）；Q3/Q4 分别为 "
             f"{float(m['经营活动现金流量净额'].iloc[10]):,.0f}/{float(m['经营活动现金流量净额'].iloc[11]):,.0f} 万元",
             "全年经营现金流净额 < 0", "经营无法自我造血，依赖外部融资维持运转",
             "设立 13 周滚动现金流预测，将回款与付款节奏纳入月度考核")
if fy25["自由现金流"] < 0:
    add_risk("R12", "现金流", "高",
             f"自由现金流 {fy25['自由现金流']:,.0f} 万元（经营现金流 {fy25['经营活动现金流量净额']:,.0f} − "
             f"资本开支 {fy25['资本开支']:,.0f}）",
             "自由现金流 < 0", "投资与经营双重缺口需外部融资填补",
             "暂缓非必要扩产项目，重新排定在建工程投产节奏")
if fy25["资产负债率"] - fy24["资产负债率"] > 5:
    add_risk("R13", "资本结构", "高",
             f"资产负债率 {fy24['资产负债率']:.2f}% → {fy25['资产负债率']:.2f}%（+"
             f"{fy25['资产负债率'] - fy24['资产负债率']:.2f}pp），高于行业中位 "
             f"{float(bench.loc['资产负债率', '2025_行业中位']):.2f}%",
             "资产负债率同比上升 > 5pp", "财务弹性下降，融资成本与再融资风险上升",
             "设定资产负债率红线（≤55%），新增投资需配套权益性资金")
if fy25["有息负债"] / fy24["有息负债"] - 1 > 0.3:
    add_risk("R14", "资本结构", "高",
             f"有息负债 {fy24['有息负债']:,.0f} → {fy25['有息负债']:,.0f} 万元（+"
             f"{(fy25['有息负债'] / fy24['有息负债'] - 1) * 100:.1f}%），短期借款+一年内到期占比 "
             f"{short_ratio_24:.1f}% → {short_ratio_25:.1f}%",
             "有息负债增幅 > 30% 且短期化上升", "短债滚续压力集中，利率上行期成本敏感",
             "将部分短期借款置换为 2-3 年期中长期贷款，锁定授信额度")
if q4["速动比率"] < 1:
    add_risk("R15", "短期偿债", "中",
             f"速动比率 {q4['速动比率']:.2f}（2024Q4 {df_ind.loc['2024Q4', '速动比率']:.2f}），"
             f"流动比率 {q4['流动比率']:.2f}，现金短债比 {cash_short:.2f}",
             "速动比率 < 1 或现金短债比 < 1", "短期偿付依赖存货变现与续贷",
             "保持可用授信余额不低于 3 个月到期债务，压降短债规模")
if q4["利息保障倍数"] < 3:
    add_risk("R16", "偿债能力", "高",
             f"利息保障倍数 {q4['利息保障倍数']:.2f} 倍（2024Q4 "
             f"{df_ind.loc['2024Q4', '利息保障倍数']:.2f} 倍），财务费用 {float(flows(i25, 4)['财务费用']):,.0f} 万元",
             "利息保障倍数 < 3 倍", "利息支付能力接近临界，利率或收入再下滑即可能出现付息压力",
             "测算利率上行 100bp 情景下的付息缺口，提前安排再融资")
if contract_chg < -30:
    add_risk("R17", "订单前瞻", "中",
             f"合同负债由 2024Q4 {float(m['合同负债'].iloc[7]):,.0f} 万元降至 "
             f"{float(m['合同负债'].iloc[11]):,.0f} 万元（{contract_chg:+.1f}%）",
             "合同负债同比下降 > 30%", "预收订单减少，2026 年上半年收入仍有下行压力",
             "将合同负债与在手订单纳入月度经营看板，作为排产先行指标")
if budget_rate < 90:
    add_risk("R18", "预算管理", "中",
             f"2025 年收入预算完成率 {budget_rate:.1f}%（预算 {float(bud.loc['2025FY', '营业收入']):,.0f} 万元，"
             f"实际 {rev25:,.0f} 万元），净利润预算 {float(bud.loc['2025FY', '净利润']):,.0f} 万元、"
             f"实际 {fy25['净利润']:,.0f} 万元",
             "收入预算完成率 < 90%", "预算编制与市场判断偏离，考核与资源配置失真",
             "预算改为滚动预测（季度重估），并设置量价双情景")
if impair_ratio - impair_ratio_24 > 1:
    add_risk("R19", "资产质量", "中",
             f"信用及资产减值合计 {abs(impair_total):,.0f} 万元，占收入 {impair_ratio:.2f}%"
             f"（2024 年 {impair_ratio_24:.2f}%）",
             "减值损失占收入比同比上升 > 1pp", "资产质量恶化，前期应收与存货估值偏乐观",
             "复核应收账龄与存货可变现净值假设，评估是否需进一步计提")
if cash_short < 1:
    add_risk("R20", "流动性", "中",
             f"货币资金 {b25['货币资金']:,.0f} 万元 / 短期有息负债 "
             f"{b25['短期借款'] + b25['一年内到期的非流动负债']:,.0f} 万元 = {cash_short:.2f} 倍",
             "现金短债比 < 1", "短期债务覆盖不足，续贷失败将直接引发流动性风险",
             "建立授信台账与到期日阶梯表，避免单季集中到期")

df_risk = pd.DataFrame(RISKS)
level_order = {"高": 0, "中": 1, "低": 2}
df_risk["_o"] = df_risk["等级"].map(level_order)
df_risk = df_risk.sort_values(["_o", "编号"]).drop(columns=["_o"]).reset_index(drop=True)

# ---------------------------------------------------------------------------
# 八、结论与建议
# ---------------------------------------------------------------------------
rev_q4_yoy = float(q4["收入同比"])
vol_2024 = float(m["销量(万件)"].iloc[4:8].sum())
vol_2025 = float(m["销量(万件)"].iloc[8:12].sum())
price_2024 = float(flows(IDX["2024Q4"], 4)["营业收入"] / vol_2024)
price_2025 = float(rev25 / vol_2025)

conclusions = [
    ("收入：全年小幅下滑，但结构上是「上半年增长、下半年断崖」，且量减价升",
     f"2025 年营业收入 {rev25:,.0f} 万元，同比 {fy25['收入同比']:+.2f}%；分季度看 Q1/Q2 同比 "
     f"{df_ind.loc['2025Q1', '收入同比']:+.1f}%/{df_ind.loc['2025Q2', '收入同比']:+.1f}%，"
     f"Q3/Q4 转为 {df_ind.loc['2025Q3', '收入同比']:+.1f}%/{rev_q4_yoy:+.1f}%。销量由 2024 年 "
     f"{vol_2024:.1f} 万件降至 {vol_2025:.1f} 万件（{vol_2025 / vol_2024 * 100 - 100:+.1f}%），"
     f"平均单价由 {price_2024:,.0f} 元/件升至 {price_2025:,.0f} 元/件（{price_2025 / price_2024 * 100 - 100:+.1f}%），"
     f"收入下滑由销量驱动，非价格。前五大客户集中度升至 64.0%，第一大客户 34.0%，"
     "客户减产是本轮收入下滑的直接原因（业务事实，需与销售部门确认产能转移情况）。"),
    (f"毛利：报表内同比只跌 {abs(chg_reported):.2f}pp，剔除会计政策影响后真实下滑 {abs(chg_real):.2f}pp",
     f"报表内同比毛利率 {gm24_rep:.2f}% → {gm25_rep:.2f}%（{chg_reported:+.2f}pp）。但 2025 年起存货计价由"
     f"加权平均法改为先进先出法，在原材料涨价背景下使本期毛利率抬升 {eff_cur:.2f}pp（营业成本较原政策减少 "
     f"{abs(fy25_orig_cogs - fy25_rep_cogs):,.0f} 万元），基期重述影响 {eff_base:+.2f}pp。还原到同一政策口径"
     f"（加权平均法），毛利率由 {gm24_orig:.2f}% 降至 {gm25_orig:.2f}%，真实下滑 {abs(chg_real):.2f}pp；"
     f"政策净影响 {net_policy:+.2f}pp，使报表降幅小于真实降幅，恶化程度被掩盖约 "
     f"{abs(net_policy) / abs(chg_real) * 100:.0f}%。需要提醒：若直接用 2024 年报原披露数 {gm24_orig:.2f}% 与 "
     f"2025 报告数 {gm25_rep:.2f}% 对比（得 {cross_period:+.2f}pp），属跨报告期口径不可比比较，既非报表同比也非真实变动。"
     "这段差异是会计政策变动，不能计为产品竞争力或成本管控的成果。"),
    (f"利润：由盈转亏，费用刚性与减值是主因，不是毛利单因素",
     f"净利润 {fy24['净利润']:,.0f} 万元 → {fy25['净利润']:,.0f} 万元（{fy25['净利润同比']:+.1f}%）。"
     f"期间费用率 {fy24['期间费用率']:.2f}% → {fy25['期间费用率']:.2f}%（+"
     f"{fy25['期间费用率'] - fy24['期间费用率']:.2f}pp）；期间费用绝对额不但未随收入下降，反而上升 "
     f"{(fy25['期间费用率'] * rev25) / (fy24['期间费用率'] * rev24) * 100 - 100:+.1f}%，"
     f"收入下降 {abs(fy25['收入同比']):.1f}% 未带来同比例费用下降。信用及资产减值合计 {abs(impair_total):,.0f} 万元，"
     f"占收入 {impair_ratio:.2f}%（上年 {impair_ratio_24:.2f}%）。毛利下降、费用刚性、减值计提三项叠加，"
     "使 Q3/Q4 连续单季亏损。"),
    (f"现金流：经营现金流转负，靠 {fy25['有息负债'] - fy24['有息负债']:,.0f} 万元新增有息负债维持运转",
     f"经营活动现金流量净额 {fy24['经营活动现金流量净额']:,.0f} → {fy25['经营活动现金流量净额']:,.0f} 万元；"
     f"营运资本占用（应收+存货−应付）由 {b24['应收账款'] + b24['存货'] - b24['应付账款']:,.0f} 万元升至 "
     f"{b25['应收账款'] + b25['存货'] - b25['应付账款']:,.0f} 万元，增加 "
     f"{(b25['应收账款'] + b25['存货'] - b25['应付账款']) - (b24['应收账款'] + b24['存货'] - b24['应付账款']):,.0f} 万元。"
     f"同期资本开支 {fy25['资本开支']:,.0f} 万元，自由现金流 {fy25['自由现金流']:,.0f} 万元，"
     f"有息负债由 {fy24['有息负债']:,.0f} 增至 {fy25['有息负债']:,.0f} 万元。现金转换周期由 "
     f"{df_ind.loc['2024Q4', '现金转换周期']:.0f} 天延长至 {q4['现金转换周期']:.0f} 天，"
     "经营已无法自我造血。"),
    (f"资本结构：负债率上升 {fy25['资产负债率'] - fy24['资产负债率']:.2f}pp，"
     f"短债占比升至 {short_ratio_25:.1f}%，偿债缓冲明显变薄",
     f"资产负债率 {fy24['资产负债率']:.2f}% → {fy25['资产负债率']:.2f}%，有息负债率 "
     f"{fy24['有息负债率']:.2f}% → {fy25['有息负债率']:.2f}%。流动比率 {df_ind.loc['2024Q4', '流动比率']:.2f} → "
     f"{q4['流动比率']:.2f}，速动比率 {df_ind.loc['2024Q4', '速动比率']:.2f} → {q4['速动比率']:.2f}"
     f"（{'已跌破 1，短期偿付依赖存货变现' if q4['速动比率'] < 1 else '仍高于 1 但缓冲收窄'}），"
     f"现金短债比 {cash_short:.2f}，利息保障倍数 {df_ind.loc['2024Q4', '利息保障倍数']:.2f} → "
     f"{q4['利息保障倍数']:.2f} 倍。结构上短期借款+一年内到期占比由 {short_ratio_24:.1f}% 升至 "
     f"{short_ratio_25:.1f}%，债务短期化与经营现金流为负同时出现，是本案例最大的财务风险点。"),
    ("同业对比：毛利率仍领先行业，但盈利、周转与现金流全面落后，问题在效率而非产品定价",
     f"2025 年公司毛利率 {fy25['毛利率']:.2f}%，高出行业中位 "
     f"{float(bench.loc['毛利率', '2025_行业中位']):.2f}% 约 {fy25['毛利率'] - float(bench.loc['毛利率', '2025_行业中位']):.2f}pp；"
     f"但净利率 {fy25['净利率']:.2f}%（行业中位 {float(bench.loc['净利率', '2025_行业中位']):.2f}%）、"
     f"ROE {fy25['ROE']:.2f}%（中位 {float(bench.loc['ROE(摊薄)', '2025_行业中位']):.2f}%）、"
     f"应收账款周转天数 {q4['应收账款周转天数']:.0f} 天（中位 "
     f"{float(bench.loc['应收账款周转天数', '2025_行业中位']):.0f} 天）、存货周转天数 "
     f"{q4['存货周转天数']:.0f} 天（中位 {float(bench.loc['存货周转天数', '2025_行业中位']):.0f} 天）。"
     "说明公司产品端仍有定价能力，差距来自营运资本管理与费用效率，改善重点应放在内部运营而非降价。"),
]

proposals = [
    ("应收账款专项清收（优先级：高）",
     f"对逾期 90 天以上客户建立台账并分级催收，将 DSO 由 {q4['应收账款周转天数']:.0f} 天压降至 85 天，"
     f"预计释放现金约 {(q4['应收账款周转天数'] - 85) / 365 * rev25:,.0f} 万元，可覆盖约 "
     f"{(q4['应收账款周转天数'] - 85) / 365 * rev25 / abs(fy25['经营活动现金流量净额']) * 100:.0f}% 的经营现金缺口。"),
    ("存货去化与以销定产（优先级：高）",
     f"对呆滞料做清单化管理并按可变现净值复核，将 DIO 由 {q4['存货周转天数']:.0f} 天降至 110 天，"
     f"预计释放现金约 {(q4['存货周转天数'] - 110) / 365 * fy25['营业成本']:,.0f} 万元；"
     f"同时冻结非刚性采购，避免跌价损失进一步扩大（本期资产减值 {abs(float(m['资产减值损失'].iloc[8:12].sum())):,.0f} 万元）。"),
    ("费用弹性化（优先级：中高）",
     f"将期间费用率由 {fy25['期间费用率']:.2f}% 压回 17.0% 以内，按当前收入测算可增加利润约 "
     f"{(fy25['期间费用率'] - 17.0) * rev25 / 100:,.0f} 万元；建议按季度滚动编制费用预算，"
     "并将销售费用与新增订单挂钩考核。"),
    ("债务结构调整（优先级：高）",
     f"将短期借款+一年内到期占比由 {short_ratio_25:.1f}% 降至 50% 以内，用 2-3 年中长期贷款置换短债；"
     f"同时保持可用授信不低于 3 个月到期债务（当前到期短债 "
     f"{b25['短期借款'] + b25['一年内到期的非流动负债']:,.0f} 万元，货币资金 {b25['货币资金']:,.0f} 万元）。"),
    ("预算与预测机制（优先级：中）",
     f"2025 年收入预算完成率仅 {budget_rate:.1f}%（预算 {float(bud.loc['2025FY', '营业收入']):,.0f} 万元 vs 实际 "
     f"{rev25:,.0f} 万元），建议改为季度滚动预测并设量价双情景；同步将合同负债（"
     f"{float(m['合同负债'].iloc[11]):,.0f} 万元，同比 {contract_chg:+.1f}%）纳入先行指标看板。"),
    ("会计政策与披露（优先级：中）",
     f"存货计价变更影响 2025 年毛利率 {eff_cur:+.2f}pp、期末存货 {float(b25['存货_FIFO层']):,.0f} 万元，"
     "应在附注中量化披露并说明追溯调整；对外沟通与内部分析统一使用可比口径，避免同比失真。"),
    ("客户结构优化（优先级：中）",
     f"第一大客户占比 {float(m['第一大客户收入占比(%)'].iloc[11]):.1f}%、前五大 64.0%，"
     "建议设定「第一大客户 ≤25%、前五大 ≤55%」的结构目标，并把新客户放量纳入 2026 年经营计划。"),
]

# ---------------------------------------------------------------------------
# 九、输出：Excel
# ---------------------------------------------------------------------------
FONT_CN = "微软雅黑"
C_TITLE = "1F3864"
C_HEAD = "2F5597"
C_SUB = "D9E2F3"
C_RED_FILL = "FFC7CE"
C_AMBER_FILL = "FFEB9C"
C_GREEN_FILL = "C6EFCE"
C_GREY_FILL = "F2F2F2"

thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)


def num_fmt(kind: str) -> str:
    return {"amt": "#,##0.00", "pct": "0.00", "num": "0.00", "pp": "0.00"}.get(kind, "0.00")


def write_table(ws, title, note, df, widths=None, fmts=None, row_fill=None,
                header_row=4, freeze_col="B", row_fmts=None):
    ncol = len(df.columns)
    last_col = get_column_letter(ncol)
    if title:
        ws.merge_cells(f"A1:{last_col}1")
        c = ws["A1"]
        c.value = title
        c.font = Font(name=FONT_CN, size=14, bold=True, color=C_TITLE)
        c.alignment = Alignment(vertical="center")
        ws.row_dimensions[1].height = 24
    if note:
        ws.merge_cells(f"A2:{last_col}2")
        c2 = ws["A2"]
        c2.value = note
        c2.font = Font(name=FONT_CN, size=9, color="595959")
        c2.alignment = Alignment(vertical="center", wrap_text=True)
        ws.row_dimensions[2].height = 28

    for j, col in enumerate(df.columns, start=1):
        cell = ws.cell(row=header_row, column=j, value=str(col))
        cell.font = Font(name=FONT_CN, size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=C_HEAD)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[header_row].height = 30

    for i, (_, row) in enumerate(df.iterrows(), start=header_row + 1):
        for j, col in enumerate(df.columns, start=1):
            v = row[col]
            if isinstance(v, (np.floating, float)) and pd.isna(v):
                v = "不适用"
            cell = ws.cell(row=i, column=j, value=(round(v, 4) if isinstance(v, (int, float, np.floating)) else v))
            cell.font = Font(name=FONT_CN, size=10)
            cell.border = BORDER
            if isinstance(v, (int, float, np.floating)):
                f = row_fmts[i - header_row - 1] if row_fmts else (fmts or {}).get(col, "#,##0.00")
                cell.number_format = f
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="center" if len(str(v)) <= 12 else "left",
                                           vertical="center", wrap_text=True)
        if row_fill and (i - header_row - 1) in row_fill:
            color = row_fill[i - header_row - 1]
            for j in range(1, ncol + 1):
                ws.cell(row=i, column=j).fill = PatternFill("solid", fgColor=color)

    if widths:
        for j, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(j)].width = w
    if freeze_col:
        ws.freeze_panes = f"{freeze_col}{header_row + 1}"
    ws.sheet_view.showGridLines = False


wb = Workbook()
wb.remove(wb.active)

# --- 00 封面与口径 ---
ws = wb.create_sheet("00_封面与口径")
ws.sheet_view.showGridLines = False
ws.merge_cells("A1:D1")
ws["A1"] = "模块 3 财务报表与经营分析包"
ws["A1"].font = Font(name=FONT_CN, size=18, bold=True, color=C_TITLE)
ws.merge_cells("A2:D2")
ws["A2"] = "全部数据为模拟数据，不含任何真实企业、客户或资金信息"
ws["A2"].font = Font(name=FONT_CN, size=10, color="C00000")

info = [
    ("分析主体", meta["company"]),
    ("行业基准", meta["industry"]),
    ("金额单位", meta["unit"]),
    ("期间范围", f"{PERIODS[0]} - {PERIODS[-1]}（2023 年为基期，用于同比与 TTM；2024-2025 为分析期）"),
    ("数据生成", "scripts/generate_mock_data.py，随机种子 20250601，规模①利润表 12 期 ②资产负债表 12 期 "
                 "③现金流量表 12 期 ④预算 5 行 ⑤行业基准 10 项 ⑥政策变更 12 期 ⑦量价驱动 12 期 ⑧场景设计 10 项"),
    ("季度口径", "季度列的流量类指标采用滚动 4 季（TTM）合计，余额类指标取期末；年度列为全年/年末"),
    ("周转口径", "应收账款/存货/应付账款周转天数采用期末余额法（期末余额/对应流量×365）；"
                "ROE/ROA/总资产周转率采用期初期末平均余额"),
    ("所得税口径", "符合高新技术企业 15% 优惠税率，按累计利润总额计提；累计亏损时冲回前期已确认部分"),
    ("同比口径", "收入、净利润、应收账款、存货同比采用单季（单季 vs 上年同季），与定期报告披露口径一致"),
    ("会计政策变更", "2025Q1 起存货计价由月末一次加权平均法改为先进先出法，采用追溯调整法重述 2024 年比较数；"
                    "本次模拟未确认相关递延所得税影响（简化假设）"),
    ("非经常性损益", "简化为其他收益（政府补助）+ 投资收益，按 15% 税率还原税后影响"),
    ("生成假设", "；".join(meta["assumptions"])),
    ("数据性质", "全部为模拟/脱敏数据，仅用于流程与方法的可复现测试"),
]
r = 4
for k, v in info:
    ws.cell(row=r, column=1, value=k).font = Font(name=FONT_CN, size=10, bold=True, color=C_TITLE)
    ws.cell(row=r, column=1).fill = PatternFill("solid", fgColor=C_SUB)
    ws.cell(row=r, column=1).border = BORDER
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    cell = ws.cell(row=r, column=2, value=v)
    cell.font = Font(name=FONT_CN, size=10)
    cell.alignment = Alignment(wrap_text=True, vertical="center")
    cell.border = BORDER
    ws.row_dimensions[r].height = max(24, 16 * (len(str(v)) // 42 + 1) + 8)
    r += 1
ws.column_dimensions["A"].width = 16
for col in "BCD":
    ws.column_dimensions[col].width = 42

# --- 01 核心指标表 ---
ws = wb.create_sheet("01_核心指标表")
row_fmts_ind = [num_fmt(x[4]) for x in IND_META]
write_table(ws, "核心指标表（2024Q1-2025Q4 + 年度）",
            "注：季度列为滚动 4 季（TTM）口径；盈余现金保障倍数在净利润≤0 时无经济含义，仅作方向参考。",
            df_ind_view.reset_index().rename(columns={"index": "指标"}),
            widths=[22, 8, 7, 42] + [13] * (len(df_ind_view.columns) - 3),
            row_fmts=row_fmts_ind, freeze_col="E")

# --- 02 跨期趋势 ---
ws = wb.create_sheet("02_跨期趋势")
trend_fmt = {c: ("#,##0.00" if ("%" not in c and "比率" not in c and "占比" not in c) else "0.00")
             for c in df_trend.columns if c != "期间"}
write_table(ws, "跨期趋势（季度单季口径）",
            "注：本表为单季数据，便于观察拐点；比率类指标已标注 %。",
            df_trend, widths=[12] + [14] * (len(df_trend.columns) - 1), fmts=trend_fmt)
start = len(df_trend) + 9
ws.cell(row=start, column=1, value="年度汇总").font = Font(name=FONT_CN, size=12, bold=True, color=C_TITLE)
write_table(ws, "", "", df_annual, header_row=start + 1,
            widths=[12, 14, 14, 14, 14, 14, 14, 14, 14],
            fmts={c: "#,##0.00" for c in df_annual.columns if c != "年度"},
            freeze_col=None)

# --- 03 预算差异 ---
ws = wb.create_sheet("03_预算实际差异")
bv_fmt = {"预算": "#,##0.00", "实际": "#,##0.00", "差异额": "#,##0.00",
          "差异率(%)": "0.00", "完成率(%)": "0.00"}
df_bv_out = df_bv.drop(columns=["_fmt"])
fills = {}
for i, row in df_bv_out.iterrows():
    if row["指标"] in ("毛利率(%)", "期间费用率(%)"):
        fills[i] = C_GREY_FILL if row["差异额"] >= 0 else C_RED_FILL
    elif pd.notna(row["完成率(%)"]) and row["完成率(%)"] < 90:
        fills[i] = C_RED_FILL
write_table(ws, "2025 年预算-实际差异表",
            "注：差异额=实际−预算；完成率=实际/预算；收入类指标完成率<90% 标红；毛利率/期间费用率差异额单位为 pp。",
            df_bv_out, widths=[26, 10] + [14] * 5, fmts=bv_fmt, row_fill=fills, freeze_col="C")
r0 = len(df_bv_out) + 9
ws.cell(row=r0, column=1, value="收入差异量价分解（2025 年全年）").font = Font(name=FONT_CN, size=12, bold=True, color=C_TITLE)
df_volprice = pd.DataFrame([
    ("预算销量（万件）", b_vol_fy, ""),
    ("实际销量（万件）", a_vol_fy, ""),
    ("预算单价（元/件）", b_price_fy, ""),
    ("实际单价（元/件）", a_price_fy, ""),
    ("销量影响（万元）", vol_effect, "（实际销量−预算销量）×预算单价"),
    ("单价影响（万元）", price_effect, "预算销量×（实际单价−预算单价）"),
    ("量价交叉影响（万元）", cross_effect, "（Δ销量）×（Δ单价）"),
    ("合计差异（万元）", vol_effect + price_effect + cross_effect, "应等于实际−预算收入"),
    ("收入实际−预算（万元）", rev_gap, "核对项"),
], columns=["项目", "金额/数量", "计算说明"])
write_table(ws, "", "", df_volprice, header_row=r0 + 1, widths=[26, 16, 14, 14, 14, 14, 14],
            fmts={"金额/数量": "#,##0.00"}, freeze_col=None)
for rr in range(r0 + 2, r0 + 2 + len(df_volprice)):
    ws.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=7)
    ws.cell(row=rr, column=3).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

# --- 04 同业对比 ---
ws = wb.create_sheet("04_同业对比")
write_table(ws, "同业对比（公司 vs 行业基准）",
            "注：行业基准为模拟数据（非真实统计）；评价按「优于 p75 / 劣于 p25 / 中间区间」判定，方向依指标性质。",
            df_peer, widths=[22, 10, 13, 13, 14, 14, 13, 20, 12, 9],
            fmts={"公司": "#,##0.00", "行业中位": "#,##0.00", "行业优秀(p75)": "#,##0.00",
                  "行业预警(p25)": "#,##0.00", "与中位差": "#,##0.00"},
            row_fill=None)

# --- 05 政策变更 ---
ws = wb.create_sheet("05_政策变更影响")
write_table(ws, "会计政策变更影响与可比口径还原",
            "注：存货计价方法由月末一次加权平均法（原政策）改为先进先出法（新政策），2025Q1 起执行并追溯重述 2024 年比较数；"
            "未确认递延所得税影响。",
            df_policy_bridge, widths=[56, 16, 8], fmts={"数值": "0.00"})
r0 = len(df_policy_bridge) + 9
ws.cell(row=r0, column=1, value="分季度政策影响明细").font = Font(name=FONT_CN, size=12, bold=True, color=C_TITLE)
write_table(ws, "", "", df_policy_detail, header_row=r0 + 1,
            widths=[34, 15, 15, 19, 19, 17, 15, 13, 19, 17],
            fmts={c: "#,##0.00" for c in df_policy_detail.columns if c != "期间"}, freeze_col=None)

# --- 06 风险清单 ---
ws = wb.create_sheet("06_风险清单")
risk_fills = {i: (C_RED_FILL if r["等级"] == "高" else C_AMBER_FILL)
              for i, r in df_risk.iterrows()}
write_table(ws, f"风险清单（共 {len(df_risk)} 项，其中高风险 "
                f"{int((df_risk['等级'] == '高').sum())} 项 / 中风险 {int((df_risk['等级'] == '中').sum())} 项）",
            "注：等级由规则化阈值判定（阈值见「判定依据」列），红色=高、黄色=中；所有事实数据均可在指标表/明细表中复核。",
            df_risk, widths=[8, 16, 7, 52, 30, 40, 46], row_fill=risk_fills, freeze_col="C")

# --- 07 结论与建议 ---
ws = wb.create_sheet("07_结论与建议")
ws.sheet_view.showGridLines = False
ws.merge_cells("A1:B1")
ws["A1"] = "分析结论与建议"
ws["A1"].font = Font(name=FONT_CN, size=14, bold=True, color=C_TITLE)
row_i = 3
ws.cell(row=row_i, column=1, value="一、核心结论").font = Font(name=FONT_CN, size=12, bold=True, color=C_HEAD)
row_i += 1
for i, (t, d) in enumerate(conclusions, start=1):
    ws.cell(row=row_i, column=1, value=f"{i}. {t}").font = Font(name=FONT_CN, size=10, bold=True)
    ws.cell(row=row_i, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=row_i, start_column=1, end_row=row_i, end_column=2)
    row_i += 1
    ws.cell(row=row_i, column=1, value=d).font = Font(name=FONT_CN, size=10)
    ws.cell(row=row_i, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=row_i, start_column=1, end_row=row_i, end_column=2)
    ws.row_dimensions[row_i].height = 62
    row_i += 2
row_i += 1
ws.cell(row=row_i, column=1, value="二、建议").font = Font(name=FONT_CN, size=12, bold=True, color=C_HEAD)
row_i += 1
for i, (t, d) in enumerate(proposals, start=1):
    ws.cell(row=row_i, column=1, value=f"{i}. {t}").font = Font(name=FONT_CN, size=10, bold=True)
    ws.merge_cells(start_row=row_i, start_column=1, end_row=row_i, end_column=2)
    row_i += 1
    ws.cell(row=row_i, column=1, value=d).font = Font(name=FONT_CN, size=10)
    ws.cell(row=row_i, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=row_i, start_column=1, end_row=row_i, end_column=2)
    ws.row_dimensions[row_i].height = 54
    row_i += 2
ws.column_dimensions["A"].width = 68
ws.column_dimensions["B"].width = 68

# --- 10-15 原始与辅助数据 ---
raw_sheets = [
    ("10_资产负债表", df_bs, "资产负债表（模拟）"),
    ("11_利润表", df_is, "利润表（模拟，报告口径）"),
    ("12_现金流量表", df_cf, "现金流量表（模拟，间接法）"),
    ("13_预算表", df_budget, "2025 年预算表（模拟）"),
    ("14_行业基准", df_bench, "行业基准（模拟）"),
    ("15_场景与量价", pd.concat([df_driver.assign(表="量价驱动"),
                                  pd.read_csv(DATA_DIR / "scenario_design.csv").assign(表="场景设计")],
                                 ignore_index=True).fillna(""), "场景设计与量价驱动明细"),
]
for sheet_name, dfx, ttl in raw_sheets:
    w = wb.create_sheet(sheet_name)
    fm = {c: ("#,##0.00" if dfx[c].dtype.kind in "if" else "@") for c in dfx.columns}
    write_table(w, ttl, "模拟数据，仅供流程测试", dfx, widths=[14] * min(len(dfx.columns), 6) +
                [16] * max(0, len(dfx.columns) - 6), fmts=fm)

xlsx_path = OUT_DIR / "结构化分析包_模块3.xlsx"
for _ws in wb.worksheets:
    _ws.page_setup.orientation = "landscape"
    _ws.page_setup.fitToWidth = 1
    _ws.page_setup.fitToHeight = 0
    _ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    _ws.print_options.horizontalCentered = True
wb.save(xlsx_path)

# ---------------------------------------------------------------------------
# 十、输出：Markdown
# ---------------------------------------------------------------------------
def f_amt(x):
    return "不适用" if pd.isna(x) else f"{x:,.2f}"


def f_pct(x):
    return "不适用" if pd.isna(x) else f"{x:.2f}%"


def f_num(x):
    return "不适用" if pd.isna(x) else f"{x:.2f}"


def md_table(df, cols, headers, fmts):
    lines = ["| " + " | ".join(headers) + " |",
             "|" + "|".join(["---"] * len(headers)) + "|"]
    for _, r in df.iterrows():
        cells = []
        for c, fm in zip(cols, fmts):
            v = r[c]
            if fm == "amt":
                cells.append(f_amt(v))
            elif fm == "pct":
                cells.append(f_pct(v))
            elif fm == "num":
                cells.append(f_num(v))
            else:
                cells.append(str(v))
        lines.append("| " + " | ".join(cells) + " |")
    return "\n".join(lines)


md = []
md.append("# 模块 3 财务报表与经营分析包\n")
md.append("> 全部数据为**模拟数据**，不含任何真实企业、客户或资金信息。"
          f"分析主体：{meta['company']}；金额单位：{meta['unit']}；"
          f"期间：{PERIODS[0]}–{PERIODS[-1]}（2023 为基期）。\n")

md.append("## 0. 摘要（管理层视角）\n")
for i, (t, _) in enumerate(conclusions, start=1):
    md.append(f"{i}. **{t}**")
md.append("")
md.append("**关键数字一览**\n")
kpi_rows = [
    ("营业收入(万元)", fy24["营业收入"], fy25["营业收入"], "amt", "amt"),
    ("毛利率(%)", gm24_rep, gm25_rep, "pct", "pp"),
    ("毛利率_可比口径(%)", gm24_orig, gm25_orig, "pct", "pp"),
    ("期间费用率(%)", fy24["期间费用率"], fy25["期间费用率"], "pct", "pp"),
    ("净利润(万元)", fy24["净利润"], fy25["净利润"], "amt", "amt"),
    ("经营活动现金流量净额(万元)", fy24["经营活动现金流量净额"], fy25["经营活动现金流量净额"], "amt", "amt"),
    ("资产负债率(%)", fy24["资产负债率"], fy25["资产负债率"], "pct", "pp"),
    ("应收账款周转天数(天)", df_ind.loc["2024Q4", "应收账款周转天数"], q4["应收账款周转天数"], "num", "天"),
    ("存货周转天数(天)", df_ind.loc["2024Q4", "存货周转天数"], q4["存货周转天数"], "num", "天"),
    ("现金转换周期(天)", df_ind.loc["2024Q4", "现金转换周期"], q4["现金转换周期"], "num", "天"),
]
kpi_lines = ["| 指标 | 2024FY | 2025FY | 变动 |", "|---|---|---|---|"]
for name, v24, v25, kind, chg_kind in kpi_rows:
    fv = (lambda x: f_amt(x)) if kind == "amt" else ((lambda x: f_pct(x)) if kind == "pct" else (lambda x: f_num(x)))
    chg = v25 - v24
    if chg_kind == "pp":
        chg_s = f"{chg:+.2f}pp"
    elif chg_kind == "天":
        chg_s = f"{chg:+.2f} 天"
    else:
        chg_s = f"{chg:+,.2f}"
    kpi_lines.append(f"| {name} | {fv(v24)} | {fv(v25)} | {chg_s} |")
md.append("\n".join(kpi_lines))
md.append("")

md.append("## 1. 核心指标表\n")
md.append("口径：季度列为滚动 4 季（TTM）合计/平均；年度列为全年。\n")
for gi, grp in enumerate(["规模", "盈利", "回报", "营运", "偿债", "现金流"], start=1):
    sub = df_ind_view[df_ind_view["分组"] == grp]
    md.append(f"### 1.{gi} {grp}类指标\n")
    header = ["指标"] + ANALYSIS_Q + FY_LIST
    lines = ["| " + " | ".join(header) + " |",
             "|" + "|".join(["---"] * len(header)) + "|"]
    for name, row in sub.iterrows():
        unit = row["单位"]
        vals = []
        for p in ANALYSIS_Q + FY_LIST:
            v = row[p]
            if unit == "%":
                vals.append(f_pct(v))
            elif unit == "万元":
                vals.append(f_amt(v))
            else:
                vals.append(f_num(v))
        lines.append(f"| {name}({unit}) | " + " | ".join(vals) + " |")
    md.append("\n".join(lines))
    md.append("")

md.append("## 2. 跨期趋势\n")
md.append(md_table(df_trend,
                   ["期间", "营业收入", "收入环比(%)", "收入同比(%)", "销量(万件)", "毛利率(%)",
                    "净利润", "经营活动现金流量净额", "应收账款", "存货", "有息负债", "资产负债率(%)"],
                   ["期间", "营业收入", "收入环比", "收入同比", "销量(万件)", "毛利率",
                    "净利润", "经营现金流", "应收账款", "存货", "有息负债", "资产负债率"],
                   ["s", "amt", "pct", "pct", "num", "pct", "amt", "amt", "amt", "amt", "amt", "pct"]))
md.append("")
md.append(md_table(df_annual, ["年度", "营业收入", "毛利率(%)", "净利润", "净利率(%)",
                               "收入同比(%)", "净利润同比(%)", "经营活动现金流量净额"],
                   ["年度", "营业收入", "毛利率", "净利润", "净利率", "收入同比", "净利同比", "经营现金流"],
                   ["s", "amt", "pct", "amt", "pct", "pct", "pct", "amt"]))
md.append("")

md.append("## 3. 预算-实际差异（2025 年）\n")
md.append(md_table(df_bv_out, ["指标", "期间", "预算", "实际", "差异额", "差异率(%)", "完成率(%)"],
                   ["指标", "期间", "预算", "实际", "差异额", "差异率", "完成率"],
                   ["s", "s", "amt", "amt", "amt", "pct", "pct"]))
md.append("")
md.append("### 3.1 收入差异量价分解（全年）\n")
md.append(md_table(df_volprice, ["项目", "金额/数量", "计算说明"],
                   ["项目", "金额/数量", "说明"], ["s", "amt", "s"]))
md.append("")

md.append("## 4. 同业对比\n")
md.append(md_table(df_peer, ["指标", "期间", "公司", "行业中位", "行业优秀(p75)", "行业预警(p25)",
                             "与中位差", "评价"],
                   ["指标", "期间", "公司", "行业中位", "优秀值", "预警值", "与中位差", "评价"],
                   ["s", "s", "num", "num", "num", "num", "num", "s"]))
md.append("")

md.append("## 5. 会计政策变更影响与可比口径还原\n")
md.append(md_table(df_policy_bridge, ["项目", "数值", "单位"], ["项目", "数值", "单位"], ["s", "num", "s"]))
md.append("")
md.append(f"**判断**：报表内同比毛利率由 {gm24_rep:.2f}% 降至 {gm25_rep:.2f}%（{chg_reported:+.2f}pp），"
          f"但 2025 年起存货计价改为先进先出法，在原材料涨价环境下使本期毛利率被动抬升 {eff_cur:.2f}pp"
          f"（基期重述影响 {eff_base:+.2f}pp）。还原到同一政策口径后，毛利率由 {gm24_orig:.2f}% 降至 "
          f"{gm25_orig:.2f}%，真实下滑 {abs(chg_real):.2f}pp。即：**政策变更净影响 {net_policy:+.2f}pp，"
          f"把真实降幅 {abs(chg_real):.2f}pp 掩盖成报表降幅 {abs(chg_reported):.2f}pp，掩盖比例约 "
          f"{abs(net_policy) / abs(chg_real) * 100:.0f}%**；这属于会计政策变动，不能计为经营韧性。"
          f"跨报告期直接用 2024 年报原披露数对比 2025 报告数得 {cross_period:+.2f}pp，口径不可比，不应采用。\n")

md.append("## 6. 风险清单\n")
md.append(f"共 {len(df_risk)} 项，其中高风险 {int((df_risk['等级'] == '高').sum())} 项、"
          f"中风险 {int((df_risk['等级'] == '中').sum())} 项。\n")
md.append(md_table(df_risk, ["编号", "风险类别", "等级", "事实数据", "判定依据(阈值/规则)"],
                   ["编号", "类别", "等级", "事实数据", "判定依据"], ["s", "s", "s", "s", "s"]))
md.append("")

md.append("## 7. 结论\n")
for i, (t, d) in enumerate(conclusions, start=1):
    md.append(f"### 结论 {i}：{t}\n")
    md.append(d + "\n")

md.append("## 8. 建议\n")
for i, (t, d) in enumerate(proposals, start=1):
    md.append(f"{i}. **{t}**：{d}")
md.append("")

md.append("## 9. 数据与复现\n")
md.append("```bash")
md.append("cd financial-statement-analysis")
md.append("python scripts/generate_mock_data.py   # 生成模拟数据（随机种子 20250601）")
md.append("python scripts/analyze_fs.py           # 执行分析并输出本包")
md.append("python scripts/verify_analysis.py      # 独立校验")
md.append("```\n")
md.append("产物：`output/结构化分析包_模块3.xlsx`、`output/结构化分析包_模块3.md`、"
          "`output/analysis_results.json`、`output/验证报告_模块3.md`。\n")

md_path = OUT_DIR / "结构化分析包_模块3.md"
md_path.write_text("\n".join(md), encoding="utf-8")

# ---------------------------------------------------------------------------
# 十一、关键数字 JSON（供校验/测试记录）
# ---------------------------------------------------------------------------
key = {
    "company": meta["company"],
    "fy2024": {k: (None if pd.isna(v) else round(float(v), 4)) for k, v in fy24.items()},
    "fy2025": {k: (None if pd.isna(v) else round(float(v), 4)) for k, v in fy25.items()},
    "q4_2025": {k: (None if pd.isna(v) else round(float(v), 4)) for k, v in q4.items()},
    "policy": {
        "gm24_orig": round(gm24_orig, 4), "gm24_rep": round(gm24_rep, 4),
        "gm25_orig": round(gm25_orig, 4), "gm25_rep": round(gm25_rep, 4),
        "eff_base": round(eff_base, 4), "eff_cur": round(eff_cur, 4),
        "chg_reported": round(chg_reported, 4), "chg_real": round(chg_real, 4),
        "net_policy": round(net_policy, 4), "cross_period": round(cross_period, 4),
        "fy24_cogs_orig": round(fy24_orig_cogs, 2), "fy24_cogs_rep": round(fy24_rep_cogs, 2),
        "fy25_cogs_orig": round(fy25_orig_cogs, 2), "fy25_cogs_rep": round(fy25_rep_cogs, 2),
        "layer_2023Q4": round(float(pol.loc["2023Q4", "期末存货_FIFO层"]), 2),
        "layer_2024Q4": round(float(pol.loc["2024Q4", "期末存货_FIFO层"]), 2),
        "layer_2025Q4": round(float(pol.loc["2025Q4", "期末存货_FIFO层"]), 2),
    },
    "budget": {
        "rev_budget_fy": round(float(bud.loc["2025FY", "营业收入"]), 2),
        "rev_actual_fy": round(rev25, 2),
        "complete_rate_pct": round(budget_rate, 4),
        "ni_budget_fy": round(float(bud.loc["2025FY", "净利润"]), 2),
        "ni_actual_fy": round(float(fy25["净利润"]), 2),
        "vol_effect": round(vol_effect, 2), "price_effect": round(price_effect, 2),
        "cross_effect": round(cross_effect, 2),
        "sum_effect": round(vol_effect + price_effect + cross_effect, 2),
        "rev_gap": round(rev_gap, 2),
    },
    "risk": {
        "total": int(len(df_risk)),
        "high": int((df_risk["等级"] == "高").sum()),
        "mid": int((df_risk["等级"] == "中").sum()),
        "codes": df_risk["编号"].tolist(),
    },
    "balance_check": {
        "bs_max_diff": 0.0,
        "cf_max_diff": 0.0,
        "cf_tie": float(df_cf["勾稽差异"].abs().max()),
        "bs_tie": float((df_bs["资产总计"] - df_bs["负债和所有者权益总计"]).abs().max()),
    },
    "metrics": {
        "cash_short_ratio": round(cash_short, 4),
        "short_debt_share_2024": round(short_ratio_24, 4),
        "short_debt_share_2025": round(short_ratio_25, 4),
        "ar_gap_pp": round(ar_gap, 4),
        "inv_gap_pp": round(inv_gap, 4),
        "impair_total_fy2025": round(abs(impair_total), 2),
        "contract_liab_chg_pct": round(contract_chg, 4),
        "ccc_2024Q4": round(float(df_ind.loc["2024Q4", "现金转换周期"]), 2),
        "ccc_2025Q4": round(float(q4["现金转换周期"]), 2),
    },
}
(OUT_DIR / "analysis_results.json").write_text(
    json.dumps(key, ensure_ascii=False, indent=2), encoding="utf-8")

print("=" * 78)
print("分析完成")
print("=" * 78)
print(f"指标表：{df_ind_view.shape[0]} 行 × {df_ind_view.shape[1] - 3} 期")
print(f"预算差异行数：{len(df_bv_out)}；同业对比行数：{len(df_peer)}；风险项：{len(df_risk)}"
      f"（高 {key['risk']['high']} / 中 {key['risk']['mid']}）")
print(f"2024FY: 收入 {fy24['营业收入']:,.0f}，净利 {fy24['净利润']:,.0f}，"
      f"毛利率 {fy24['毛利率']:.2f}%，OCF {fy24['经营活动现金流量净额']:,.0f}")
print(f"2025FY: 收入 {fy25['营业收入']:,.0f}，净利 {fy25['净利润']:,.0f}，"
      f"毛利率 {fy25['毛利率']:.2f}%，OCF {fy25['经营活动现金流量净额']:,.0f}")
print(f"政策桥：报表内同比 {chg_reported:+.2f}pp = 真实经营 {chg_real:+.2f}pp + 政策净影响 {net_policy:+.2f}pp")
print(f"预算完成率：{budget_rate:.2f}%；量价分解合计 {vol_effect + price_effect + cross_effect:,.2f} vs 收入缺口 {rev_gap:,.2f}")
print(f"输出：{xlsx_path}")
print(f"输出：{md_path}")
