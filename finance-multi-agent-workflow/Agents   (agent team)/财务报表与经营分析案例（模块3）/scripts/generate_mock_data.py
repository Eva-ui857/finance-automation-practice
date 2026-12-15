# -*- coding: utf-8 -*-
"""
模块 3「财务报表与经营分析」——模拟数据生成脚本

设计要点
--------
1. 数据全部为虚构模拟，不涉及任何真实企业、客户或银行数据。
2. 三大报表通过会计恒等式联动生成，而不是各自独立填写：
   - 资产负债表：货币资金为倒挤项（plug），保证 资产 = 负债 + 所有者权益；
   - 现金流量表：由资产负债表逐期变动 + 利润表数据按间接法推导，
     因此「期末现金」必须同时等于资产负债表货币资金与现金流勾稽结果；
   - 未分配利润、固定资产、在建工程、借款均按滚动（roll-forward）方式结转。
3. 场景由经营参数驱动，覆盖：收入增长/下滑、毛利率变化、应收账款异常、
   存货异常、经营现金流为负、资产负债率上升、以及存货计价方法的会计政策变更。
4. 随机种子固定，保证可复现；噪声仅作用于小额科目（其他收益、减值损失）。

金额单位：万元。期间：2023Q1-2025Q4（2023 年为基期，用于同比与 TTM 计算）。
"""

from __future__ import annotations

import json
from pathlib import Path

import numpy as np
import pandas as pd

SEED = 20250601
COMPANY = "华东精密部件股份有限公司（虚构主体）"
INDUSTRY = "汽车零部件（申万二级，模拟基准）"
UNIT = "万元"

BASE_DIR = Path(__file__).resolve().parents[1]
DATA_DIR = BASE_DIR / "data" / "mock"
DATA_DIR.mkdir(parents=True, exist_ok=True)

PERIODS = [f"{y}Q{q}" for y in (2023, 2024, 2025) for q in (1, 2, 3, 4)]

# ---------------------------------------------------------------------------
# 一、经营参数（驱动全部三张报表）
# ---------------------------------------------------------------------------

# 销量（万件）与平均单价（元/件）：收入 = 销量 × 单价 / 10000（亿元）→ 万元
VOLUME = np.array([8.6, 8.8, 9.0, 9.2,   9.2, 9.9, 10.4, 11.2,   10.6, 10.5, 8.7, 7.3])
PRICE = np.array([2907, 2932, 2944, 2957,   3098, 3081, 3096, 3107,   3113, 3124, 3126, 3178])

# 毛利率（原政策：月末一次加权平均），单位 %
GM_ORIG = np.array([26.8, 26.9, 27.1, 27.2,   27.5, 27.9, 28.2, 28.4,
                    25.6, 25.2, 23.9, 22.6])
# 会计政策变更（先进先出 FIFO）对毛利率的影响，单位 pp（正数=提高毛利率）
FIFO_EFFECT_PP = np.array([0.10, 0.10, 0.15, 0.20,   0.20, 0.30, 0.40, 0.60,
                           1.00, 1.10, 1.30, 1.50])

# 三项期间费用率（%）：销售 / 管理 / 研发
SELL_RATE = np.array([7.4, 7.5, 7.6, 7.6,   7.6, 7.7, 7.8, 7.8,   8.2, 8.4, 8.9, 9.4])
ADMIN_RATE = np.array([4.2, 4.3, 4.4, 4.4,   4.5, 4.5, 4.6, 4.6,   4.8, 5.0, 5.9, 6.6])
RD_RATE = np.array([3.9, 3.9, 4.0, 4.0,   4.2, 4.2, 4.1, 4.1,   4.5, 4.6, 5.4, 6.0])
TAX_SURCHARGE_RATE = 0.011  # 税金及附加 / 营业收入

# 营运效率（天数，基于 TTM 收入/成本与平均余额）
DSO = np.array([56, 56, 57, 57,   58, 60, 61, 62,   68, 74, 95, 118])   # 应收账款
DIO = np.array([82, 82, 83, 84,   84, 86, 87, 88,   96, 104, 118, 133])  # 存货
DPO = np.array([66, 67, 67, 68,   68, 69, 70, 70,   72, 74, 78, 85])     # 应付账款

# 其他损益（万元）
OTHER_INCOME = np.array([120, 100, 150, 300,   120, 100, 150, 300,
                         100, 80, 60, 40])            # 其他收益（政府补助，计入经营）
CREDIT_IMPAIR = np.array([-60, -65, -70, -80,   -80, -90, -100, -140,
                          -250, -450, -900, -1600])    # 信用减值损失（负数）
ASSET_IMPAIR = np.array([-40, -40, -45, -50,   -50, -50, -60, -80,
                         -150, -200, -450, -700])      # 资产减值损失（负数）
INVEST_INCOME = np.zeros(12)                            # 投资收益，简化为 0

# 资产负债表科目（万元）
NOTES_REC = np.array([3500, 3600, 3700, 3800,   3800, 3900, 4000, 3800,
                      4200, 4600, 5000, 5200])   # 应收票据
NOTES_PAY = np.array([3000, 3050, 3100, 3200,   3200, 3300, 3350, 3200,
                      3600, 4000, 4700, 5500])   # 应付票据
CONTRACT_LIAB = np.array([1300, 1350, 1400, 1200,   1200, 1250, 1300, 1200,
                          1000, 850, 700, 600])     # 合同负债
PAYROLL = np.array([1400, 1420, 1450, 1400,   1400, 1450, 1480, 1400,
                    1300, 1150, 950, 900])          # 应付职工薪酬
TAX_PAYABLE = np.array([1000, 1020, 1050, 1000,   1000, 1050, 1080, 1000,
                        950, 900, 850, 800])         # 应交税费
OTHER_PAYABLE = np.full(12, 2200.0)                   # 其他应付款
OTHER_CURRENT_ASSET = np.full(12, 2000.0)             # 其他流动资产

SHORT_LOAN = np.array([11000, 11200, 11500, 12500,   12500, 12400, 12400, 12500,
                       15500, 21500, 30000, 42000])   # 短期借款
LONG_LOAN = np.array([26000, 26000, 25500, 24500,   24500, 24500, 24500, 24500,
                      22000, 20500, 18500, 16000])   # 长期借款
CURRENT_PORTION = np.array([3000, 3000, 3100, 3500,   3500, 3600, 3600, 3500,
                            3800, 4200, 4800, 5500])  # 一年内到期的非流动负债

CAPEX_FA = np.array([900, 1000, 1000, 1200,   1200, 1300, 1400, 1600,
                     1000, 800, 500, 300])            # 固定资产资本开支
CAPEX_CIP = np.array([1000, 1000, 1000, 1000,   900, 900, 900, 900,
                      1100, 1100, 1000, 900])         # 在建工程投入
CIP_TRANSFER = np.array([800, 800, 800, 800,   900, 900, 900, 900,
                         900, 900, 900, 900])        # 在建工程转固

DIVIDEND = np.zeros(12)
DIVIDEND[7] = 3150.0   # 2024Q4 宣告并支付 2024 年度现金股利

# 期初余额（2022Q4 期末，仅用于滚动起点）
OPENING = {
    "固定资产": 50500.0,
    "在建工程": 7500.0,
    "无形资产": 5800.0,
    "实收资本": 30000.0,
    "资本公积": 12500.0,
    "盈余公积": 5900.0,
    "未分配利润": 17150.0,
}
FA_DEP_RATE = 0.0245      # 固定资产季度折旧率（按季初净值）
INTANG_AMORT = 130.0      # 无形资产季度摊销额
INT_RATE_Q = 0.0115       # 有息负债季度利率
INT_FEE = 25.0            # 季度手续费
TAX_RATE = 0.15           # 高新技术企业所得税优惠税率
OPENING_INV_LAYER = 20.0  # 2022Q4 期末存货 FIFO 层（万元）
TAX_FOR_POLICY = 0.0      # 政策变更递延所得税影响（简化：不确认，见口径说明）

rng = np.random.default_rng(SEED)
noise = rng.normal(1.0, 0.015, size=12)   # 仅作用于其他收益与减值损失

# ---------------------------------------------------------------------------
# 二、逐期计算
# ---------------------------------------------------------------------------
periods = PERIODS
n = len(periods)

revenue = np.round(VOLUME * PRICE, 2)
gm_rep = GM_ORIG + FIFO_EFFECT_PP
cogs_orig = np.round(revenue * (1 - GM_ORIG / 100), 2)
cogs_rep = np.round(revenue * (1 - gm_rep / 100), 2)
gross_profit = np.round(revenue - cogs_rep, 2)

tax_surcharge = np.round(revenue * TAX_SURCHARGE_RATE, 2)
sell_exp = np.round(revenue * SELL_RATE / 100, 2)
admin_exp = np.round(revenue * ADMIN_RATE / 100, 2)
rd_exp = np.round(revenue * RD_RATE / 100, 2)
other_inc = np.round(OTHER_INCOME * noise, 2)
invest_inc = INVEST_INCOME.copy()
credit_impair = np.round(CREDIT_IMPAIR * noise, 2)
asset_impair = np.round(ASSET_IMPAIR * noise, 2)
div_pay = DIVIDEND.copy()


def ttm_sum(arr: np.ndarray, i: int) -> float | None:
    if i < 3:
        return None
    return float(np.sum(arr[i - 3:i + 1]))


# ---------------------------------------------------------------------------
# 期初快照（2022Q4 期末）：使 2023Q1 的每一项变动都是真实变动，避免首期
# 变动被人为置零导致现金流勾稽漂移。
# ---------------------------------------------------------------------------
OPEN_REV = 24500.0          # 2022Q4 营业收入
OPEN_GM = 26.5              # 2022Q4 毛利率（%）
OPEN_COGS = round(OPEN_REV * (1 - OPEN_GM / 100), 2)
OPEN_AR = round(OPEN_REV * 56 / 90, 2)
OPEN_INV = round(OPEN_COGS * 82 / 90, 2)
OPEN_AP = round(OPEN_COGS * 66 / 90, 2)

prev = {
    "cash": 0.0,                       # 稍后由平衡式倒挤
    "notes_rec": 3400.0,
    "ar": OPEN_AR,
    "inv": round(OPEN_INV + OPENING_INV_LAYER, 2),
    "other_current": 2000.0,
    "fa": OPENING["固定资产"],
    "cip": OPENING["在建工程"],
    "intang": OPENING["无形资产"],
    "notes_pay": 2950.0,
    "ap": OPEN_AP,
    "contract": 1280.0,
    "payroll": 1380.0,
    "tax_pay": 980.0,
    "other_pay": 2200.0,
    "short": 11000.0,
    "long": 26000.0,
    "cur_portion": 3000.0,
    "undist": OPENING["未分配利润"],
    "surplus": OPENING["盈余公积"],
}
_prev_equity = OPENING["实收资本"] + OPENING["资本公积"] + prev["surplus"] + prev["undist"]
_prev_liab = sum(prev[k] for k in ("notes_pay", "ap", "contract", "payroll",
                                   "tax_pay", "other_pay", "short", "long", "cur_portion"))
_prev_assets = sum(prev[k] for k in ("notes_rec", "ar", "inv", "other_current",
                                     "fa", "cip", "intang"))
prev["cash"] = round(_prev_liab + _prev_equity - _prev_assets, 2)
prev_interest_debt = float(prev["short"] + prev["long"] + prev["cur_portion"])

rows_is, rows_bs, rows_cf = [], [], []
layer = OPENING_INV_LAYER

for i, p in enumerate(periods):
    # ---- 财务费用（利息）：按期初有息负债计息 ----
    interest = round(prev_interest_debt * INT_RATE_Q + INT_FEE, 2)
    finance_exp = interest

    # ---- 所得税：按累计利润总额×15% 计提；累计亏损时冲回前期已确认部分 ----
    op_profit = gross_profit[i] - tax_surcharge[i] - sell_exp[i] - admin_exp[i] - rd_exp[i] \
        - finance_exp + other_inc[i] + invest_inc[i] + credit_impair[i] + asset_impair[i]
    op_profit = round(float(op_profit), 2)
    ebt = op_profit
    # 累计口径（按会计年度重置，年末汇算）
    yr = p[:4]
    prior = [r for r in rows_is if r["期间"].startswith(yr)]
    cum_prior = sum(r["利润总额"] for r in prior)
    cum_now = cum_prior + ebt
    cum_tax_prior = sum(r["所得税费用"] for r in prior)
    cum_tax_now = max(0.0, round(cum_now * TAX_RATE, 2))
    income_tax = round(cum_tax_now - cum_tax_prior, 2)
    net_profit = round(ebt - income_tax, 2)

    # ---- 营运资本科目：按 TTM 收入/成本与周转天数倒算 ----
    rev_ttm = ttm_sum(revenue, i)
    cogs_ttm_rep = ttm_sum(cogs_rep, i)
    inv_layer_now = float(layer + max(0.0, cogs_orig[i] - cogs_rep[i]))
    if rev_ttm is None:
        ar = round(revenue[i] * DSO[i] / 90, 2)
        inv = round(cogs_rep[i] * DIO[i] / 90, 2)
        ap = round(cogs_rep[i] * DPO[i] / 90, 2)
    else:
        ar = round(rev_ttm * DSO[i] / 365, 2)
        inv = round(cogs_ttm_rep * DIO[i] / 365, 2)
        ap = round(cogs_ttm_rep * DPO[i] / 365, 2)
    inv = round(inv + 0.0, 2)

    # ---- 固定资产 / 在建工程滚动 ----
    dep = round(prev["fa"] * FA_DEP_RATE, 2)
    fa_new = round(prev["fa"] + CAPEX_FA[i] + CIP_TRANSFER[i] - dep, 2)
    cip_new = round(prev["cip"] + CAPEX_CIP[i] - CIP_TRANSFER[i], 2)
    amort = INTANG_AMORT
    intang_new = round(prev["intang"] - amort, 2)

    # ---- 权益滚动 ----
    surplus_add = 0.0
    if p.endswith("Q4") and net_profit > 0:
        surplus_add = round(net_profit * 0.10, 2)
    undist_new = round(prev["undist"] + net_profit - div_pay[i] - surplus_add, 2)
    surplus_new = round(prev["surplus"] + surplus_add, 2)

    # ---- 资产负债表其余科目 ----
    paid_in = OPENING["实收资本"]
    cap_reserve = OPENING["资本公积"]
    total_equity = round(paid_in + cap_reserve + surplus_new + undist_new, 2)

    interest_debt = float(SHORT_LOAN[i] + LONG_LOAN[i] + CURRENT_PORTION[i])
    total_liab = round(float(SHORT_LOAN[i] + NOTES_PAY[i] + ap + CONTRACT_LIAB[i]
                             + PAYROLL[i] + TAX_PAYABLE[i] + OTHER_PAYABLE[i]
                             + CURRENT_PORTION[i] + LONG_LOAN[i]), 2)

    non_cash_asset = round(float(NOTES_REC[i] + ar + inv + OTHER_CURRENT_ASSET[i]
                                 + fa_new + cip_new + intang_new), 2)
    cash = round(total_liab + total_equity - non_cash_asset, 2)
    total_asset = round(non_cash_asset + cash, 2)

    # ---- 现金流量表（间接法） ----
    d_ar_notes = round(float(NOTES_REC[i]) + ar - (prev["notes_rec"] + prev["ar"]), 2)
    d_inv = round(inv - prev["inv"], 2)
    d_ap_notes = round(float(NOTES_PAY[i]) + ap - (prev["notes_pay"] + prev["ap"]), 2)
    d_contract = round(float(CONTRACT_LIAB[i]) - prev["contract"], 2)
    d_payroll = round(float(PAYROLL[i]) - prev["payroll"], 2)
    d_tax_pay = round(float(TAX_PAYABLE[i]) - prev["tax_pay"], 2)

    da = round(dep + amort, 2)
    ocf = round(net_profit + da + interest - d_ar_notes - d_inv + d_ap_notes
                + d_contract + d_payroll + d_tax_pay, 2)
    capex_total = round(float(CAPEX_FA[i] + CAPEX_CIP[i]), 2)
    icf = round(-capex_total, 2)
    d_debt = round(interest_debt - prev_interest_debt, 2)
    fcf = round(d_debt - interest - div_pay[i], 2)
    net_cash_change = round(ocf + icf + fcf, 2)
    cash_cf = round(prev["cash"] + net_cash_change, 2)

    # ---- 记录 ----
    rows_is.append({
        "期间": p,
        "期间类型": "基期" if p.startswith("2023") else "分析期",
        "营业收入": revenue[i],
        "营业成本": cogs_rep[i],
        "税金及附加": tax_surcharge[i],
        "毛利": gross_profit[i],
        "销售费用": sell_exp[i],
        "管理费用": admin_exp[i],
        "研发费用": rd_exp[i],
        "财务费用": finance_exp,
        "其中：利息支出": interest,
        "其他收益": other_inc[i],
        "投资收益": invest_inc[i],
        "信用减值损失": credit_impair[i],
        "资产减值损失": asset_impair[i],
        "营业利润": op_profit,
        "利润总额": ebt,
        "所得税费用": income_tax,
        "净利润": net_profit,
        "归属母公司净利润": net_profit,
        "折旧摊销": da,
    })

    rows_bs.append({
        "期间": p,
        "期间类型": "基期" if p.startswith("2023") else "分析期",
        "货币资金": cash,
        "应收票据": float(NOTES_REC[i]),
        "应收账款": ar,
        "存货": inv,
        "其他流动资产": float(OTHER_CURRENT_ASSET[i]),
        "流动资产合计": round(cash + float(NOTES_REC[i]) + ar + inv + OTHER_CURRENT_ASSET[i], 2),
        "固定资产": fa_new,
        "在建工程": cip_new,
        "无形资产": intang_new,
        "非流动资产合计": round(fa_new + cip_new + intang_new, 2),
        "资产总计": total_asset,
        "短期借款": float(SHORT_LOAN[i]),
        "应付票据": float(NOTES_PAY[i]),
        "应付账款": ap,
        "合同负债": float(CONTRACT_LIAB[i]),
        "应付职工薪酬": float(PAYROLL[i]),
        "应交税费": float(TAX_PAYABLE[i]),
        "其他应付款": float(OTHER_PAYABLE[i]),
        "一年内到期的非流动负债": float(CURRENT_PORTION[i]),
        "流动负债合计": round(float(SHORT_LOAN[i] + NOTES_PAY[i] + ap + CONTRACT_LIAB[i]
                                    + PAYROLL[i] + TAX_PAYABLE[i] + OTHER_PAYABLE[i]
                                    + CURRENT_PORTION[i]), 2),
        "长期借款": float(LONG_LOAN[i]),
        "负债合计": total_liab,
        "实收资本": paid_in,
        "资本公积": cap_reserve,
        "盈余公积": surplus_new,
        "未分配利润": undist_new,
        "所有者权益合计": total_equity,
        "负债和所有者权益总计": round(total_liab + total_equity, 2),
        "存货_加权平均口径": round(inv - inv_layer_now, 2),
        "存货_FIFO层": round(inv_layer_now, 2),
    })

    rows_cf.append({
        "期间": p,
        "期间类型": "基期" if p.startswith("2023") else "分析期",
        "净利润": net_profit,
        "折旧摊销": da,
        "利息支出": interest,
        "应收票据及应收账款变动": -d_ar_notes,
        "存货变动": -d_inv,
        "应付票据及应付账款变动": d_ap_notes,
        "合同负债变动": d_contract,
        "应付职工薪酬变动": d_payroll,
        "应交税费变动": d_tax_pay,
        "经营活动现金流量净额": ocf,
        "购建固定资产等支付的现金": capex_total,
        "投资活动现金流量净额": icf,
        "取得借款收到的现金（净）": d_debt,
        "分配股利支付的现金": div_pay[i],
        "支付利息的现金": interest,
        "筹资活动现金流量净额": fcf,
        "现金及现金等价物净增加额": net_cash_change,
        "期初现金及现金等价物余额": prev["cash"],
        "期末现金及现金等价物余额": cash_cf,
        "期末现金_资产负债表货币资金": cash,
        "勾稽差异": round(cash_cf - cash, 4),
    })

    # ---- 状态推进 ----
    layer = inv_layer_now
    prev_interest_debt = interest_debt
    prev.update({
        "cash": cash_cf,
        "notes_rec": float(NOTES_REC[i]),
        "ar": ar,
        "inv": inv,
        "fa": fa_new,
        "cip": cip_new,
        "intang": intang_new,
        "notes_pay": float(NOTES_PAY[i]),
        "ap": ap,
        "contract": float(CONTRACT_LIAB[i]),
        "payroll": float(PAYROLL[i]),
        "tax_pay": float(TAX_PAYABLE[i]),
        "undist": undist_new,
        "surplus": surplus_new,
    })

df_is = pd.DataFrame(rows_is)
df_bs = pd.DataFrame(rows_bs)
df_cf = pd.DataFrame(rows_cf)

# ---------------------------------------------------------------------------
# 三、预算表（2025 年，年初乐观规划）
# ---------------------------------------------------------------------------
BUDGET_VOLUME = np.array([10.8, 11.1, 11.4, 11.6])
BUDGET_PRICE = np.array([3120.0, 3120.0, 3120.0, 3120.0])
BUDGET_GM = np.array([27.8, 27.9, 28.1, 28.2])
BUDGET_SELL = np.array([7.6, 7.6, 7.7, 7.7])
BUDGET_ADMIN = np.array([4.4, 4.4, 4.4, 4.4])
BUDGET_RD = np.array([4.0, 4.0, 4.0, 4.0])
BUDGET_FIN = np.array([470.0, 470.0, 470.0, 470.0])
BUDGET_OTHER_INC = np.array([100.0, 100.0, 100.0, 100.0])
BUDGET_IMPAIR = np.array([-60.0, -60.0, -60.0, -60.0])
BUDGET_OCF = np.array([1200.0, 1800.0, 2600.0, 2900.0])
BUDGET_CAPEX = np.array([2000.0, 2200.0, 2400.0, 2400.0])

budget_rows = []
cum_ebt, cum_tax = 0.0, 0.0
for k in range(4):
    rev_b = round(BUDGET_VOLUME[k] * BUDGET_PRICE[k], 2)
    cogs_b = round(rev_b * (1 - BUDGET_GM[k] / 100), 2)
    gp_b = round(rev_b - cogs_b, 2)
    ts_b = round(rev_b * TAX_SURCHARGE_RATE, 2)
    s_b = round(rev_b * BUDGET_SELL[k] / 100, 2)
    a_b = round(rev_b * BUDGET_ADMIN[k] / 100, 2)
    r_b = round(rev_b * BUDGET_RD[k] / 100, 2)
    ebt_b = round(gp_b - ts_b - s_b - a_b - r_b - BUDGET_FIN[k] + BUDGET_OTHER_INC[k] + BUDGET_IMPAIR[k], 2)
    cum_ebt += ebt_b
    cum_tax = max(cum_tax, round(cum_ebt * TAX_RATE, 2))
    tax_b = round(cum_tax - sum(x["所得税费用"] for x in budget_rows), 2)
    ni_b = round(ebt_b - tax_b, 2)
    budget_rows.append({
        "期间": f"2025Q{k+1}",
        "销量_预算(万件)": BUDGET_VOLUME[k],
        "单价_预算(元/件)": BUDGET_PRICE[k],
        "营业收入": rev_b,
        "营业成本": cogs_b,
        "毛利": gp_b,
        "毛利率(%)": BUDGET_GM[k],
        "销售费用": s_b,
        "管理费用": a_b,
        "研发费用": r_b,
        "财务费用": BUDGET_FIN[k],
        "其他收益": BUDGET_OTHER_INC[k],
        "减值损失合计": BUDGET_IMPAIR[k],
        "利润总额": ebt_b,
        "所得税费用": tax_b,
        "净利润": ni_b,
        "经营活动现金流量净额": BUDGET_OCF[k],
        "资本开支": BUDGET_CAPEX[k],
    })

df_budget = pd.DataFrame(budget_rows)
fy = {"期间": "2025FY"}
for col in df_budget.columns:
    if col == "期间":
        continue
    fy[col] = round(float(df_budget[col].sum()), 2) if "率" not in col and "单价" not in col else round(float(df_budget[col].mean()), 2)
fy["毛利率(%)"] = round(fy["毛利"] / fy["营业收入"] * 100, 2)
fy["单价_预算(元/件)"] = round(fy["营业收入"] / fy["销量_预算(万件)"], 2)
df_budget = pd.concat([df_budget, pd.DataFrame([fy])], ignore_index=True)

# ---------------------------------------------------------------------------
# 四、行业基准（模拟）
# ---------------------------------------------------------------------------
bench_rows = [
    # 指标, 单位, 2024中位, 2024优秀(p75), 2024预警(p25), 2025中位, 2025优秀, 2025预警, 样本数2024, 样本数2025, 方向
    ("毛利率", "%", 21.4, 26.8, 16.9, 20.9, 26.2, 16.3, 128, 131, "越高越好"),
    ("净利率", "%", 6.1, 8.9, 3.8, 5.5, 8.2, 3.2, 128, 131, "越高越好"),
    ("ROE(摊薄)", "%", 9.2, 13.5, 5.6, 8.0, 12.1, 4.6, 128, 131, "越高越好"),
    ("资产负债率", "%", 48.6, 38.5, 60.2, 49.1, 39.0, 61.5, 128, 131, "越低越好"),
    ("应收账款周转天数", "天", 76.0, 58.0, 96.0, 80.0, 62.0, 101.0, 128, 131, "越低越好"),
    ("存货周转天数", "天", 94.0, 74.0, 118.0, 97.0, 77.0, 122.0, 128, 131, "越低越好"),
    ("流动比率", "倍", 1.36, 1.85, 1.05, 1.33, 1.80, 1.02, 128, 131, "适中偏高"),
    ("期间费用率", "%", 13.9, 10.7, 17.6, 14.1, 10.9, 18.0, 128, 131, "越低越好"),
    ("经营现金流/营业收入", "%", 7.6, 11.2, 3.1, 7.0, 10.5, 2.4, 128, 131, "越高越好"),
    ("营业收入增长率", "%", 8.4, 16.5, -0.5, 6.2, 14.8, -2.8, 128, 131, "越高越好"),
]
df_bench = pd.DataFrame(bench_rows, columns=[
    "指标", "单位", "2024_行业中位", "2024_行业优秀", "2024_行业预警",
    "2025_行业中位", "2025_行业优秀", "2025_行业预警",
    "样本数_2024", "样本数_2025", "评价方向"])
df_bench["数据来源"] = "模拟行业基准（非真实统计）"

# ---------------------------------------------------------------------------
# 五、会计政策变更影响表
# ---------------------------------------------------------------------------
pol_rows = []
for i, p in enumerate(periods):
    eff = round(float(cogs_orig[i] - cogs_rep[i]), 2)
    pol_rows.append({
        "期间": p,
        "营业收入": revenue[i],
        "营业成本_原政策(加权平均)": cogs_orig[i],
        "营业成本_报告口径(FIFO)": cogs_rep[i],
        "营业成本影响额(减少)": eff,
        "毛利率_原政策(%)": round(GM_ORIG[i], 2),
        "毛利率_报告口径(%)": round(gm_rep[i], 2),
        "毛利率影响(pp)": round(FIFO_EFFECT_PP[i], 2),
        "期末存货_加权平均口径": round(float(df_bs.loc[i, "存货_加权平均口径"]), 2),
        "期末存货_FIFO层": round(float(df_bs.loc[i, "存货_FIFO层"]), 2),
    })
df_policy = pd.DataFrame(pol_rows)

# ---------------------------------------------------------------------------
# 六、销售驱动明细（量价与客户集中度）
# ---------------------------------------------------------------------------
CUSTOMER_A_SHARE = np.array([26.0, 26.5, 27.0, 27.5,   28.0, 28.5, 29.0, 30.0,
                             31.0, 32.0, 33.0, 34.0])
TOP5_SHARE = np.array([52.0, 52.5, 53.0, 53.5,   54.0, 54.5, 55.0, 56.0,
                       58.0, 60.0, 62.0, 64.0])
df_driver = pd.DataFrame({
    "期间": periods,
    "销量(万件)": VOLUME,
    "平均单价(元/件)": PRICE,
    "营业收入": revenue,
    "第一大客户收入占比(%)": CUSTOMER_A_SHARE,
    "前五大客户收入占比(%)": TOP5_SHARE,
})

# ---------------------------------------------------------------------------
# 七、场景设计清单（供测试核对）
# ---------------------------------------------------------------------------
df_scenario = pd.DataFrame([
    ("S1", "收入高增长", "2024 年销量与单价同步提升，收入同比 +20.6%", "2024Q1-2024Q4",
     "营业收入同比", "> +15%"),
    ("S2", "收入下滑", "2025 年下半年大客户减产，销量由 10.5 万件降至 7.3 万件", "2025Q3-2025Q4",
     "营业收入同比", "< -15%"),
    ("S3", "毛利率变化", "原材料涨价 + 价格竞争，加权平均口径毛利率由 28.02% 降至 24.49%", "2025FY",
     "毛利率(原政策口径)同比变动", "< -2pp"),
    ("S4", "应收账款异常", "应收账款周转天数由 62 天升至 118 天，AR 增速远超收入增速", "2025Q3-2025Q4",
     "应收账款周转天数", "> 100 天"),
    ("S5", "存货异常", "备货失误叠加需求下滑，存货周转天数由 88 天升至 133 天", "2025Q3-2025Q4",
     "存货周转天数", "> 120 天"),
    ("S6", "经营现金流为负", "营运资本占用 + 亏损，2025 年经营活动现金流净额为负", "2025FY",
     "经营活动现金流量净额", "< 0"),
    ("S7", "负债率上升", "短债滚续补现金流缺口，资产负债率由 43.8% 升至 55.8%", "2024Q4-2025Q4",
     "资产负债率", "上升 > 10pp"),
    ("S8", "会计政策变更", "2025 年起存货计价由月末一次加权平均改为先进先出，追溯调整 2024 年比较数", "2025FY",
     "毛利率政策影响(pp)", "> 1pp，且可比口径还原后可分离"),
    ("S9", "预算大幅偏离", "2025 年预算收入 14.01 亿，实际 11.62 亿，完成率约 83%", "2025FY",
     "预算完成率", "< 90%"),
    ("S10", "由盈转亏", "2025 年净利润由 1.01 亿转为小幅亏损", "2025FY",
     "净利润", "< 0 且上年 > 0"),
], columns=["场景编号", "场景名称", "设计说明", "影响期间", "预期检出指标", "预期方向/阈值"])

# ---------------------------------------------------------------------------
# 八、落盘
# ---------------------------------------------------------------------------
df_is.to_csv(DATA_DIR / "income_statement.csv", index=False, encoding="utf-8-sig")
df_bs.to_csv(DATA_DIR / "balance_sheet.csv", index=False, encoding="utf-8-sig")
df_cf.to_csv(DATA_DIR / "cash_flow.csv", index=False, encoding="utf-8-sig")
df_budget.to_csv(DATA_DIR / "budget_2025.csv", index=False, encoding="utf-8-sig")
df_bench.to_csv(DATA_DIR / "industry_benchmark.csv", index=False, encoding="utf-8-sig")
df_policy.to_csv(DATA_DIR / "policy_change.csv", index=False, encoding="utf-8-sig")
df_driver.to_csv(DATA_DIR / "sales_drivers.csv", index=False, encoding="utf-8-sig")
df_scenario.to_csv(DATA_DIR / "scenario_design.csv", index=False, encoding="utf-8-sig")

meta = {
    "company": COMPANY,
    "industry": INDUSTRY,
    "unit": UNIT,
    "periods": periods,
    "random_seed": SEED,
    "noise": "其他收益、信用减值损失、资产减值损失 施加 N(1.0, 1.5%) 乘数噪声",
    "tax_rate": TAX_RATE,
    "policy_change": {
        "内容": "存货计价方法由月末一次加权平均法变更为先进先出法",
        "生效期间": "2025Q1",
        "会计处理": "追溯调整法，重述 2024 年比较报表",
        "递延所得税": "未确认（简化假设）",
    },
    "assumptions": [
        "货币资金为倒挤项，保证资产=负债+所有者权益",
        "所得税按累计利润总额×15% 计提，累计亏损时冲回前期已确认部分",
        "应收账款/存货/应付账款按 TTM 收入或成本×周转天数/365 倒算（2023 年前三季度按当季年化）",
        "应收/应付票据作为经营性项目计入营运资本变动",
        "减值损失不单独加回经营现金流（应收与存货按净额建模，减值已体现于净额变动）",
        "利息支出计入筹资活动现金流出，同时在间接法中加回",
        "现金股利于宣告当期支付，不产生应付股利",
        "无长期待摊费用、递延所得税资产/负债、投资收益",
    ],
    "row_counts": {
        "income_statement": int(len(df_is)),
        "balance_sheet": int(len(df_bs)),
        "cash_flow": int(len(df_cf)),
        "budget_2025": int(len(df_budget)),
        "industry_benchmark": int(len(df_bench)),
        "policy_change": int(len(df_policy)),
        "sales_drivers": int(len(df_driver)),
        "scenario_design": int(len(df_scenario)),
    },
}
(DATA_DIR / "generation_params.json").write_text(
    json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")

# ---------------------------------------------------------------------------
# 九、生成期自检
# ---------------------------------------------------------------------------
print("=" * 78)
print("模拟数据生成完成")
print("=" * 78)
print(f"公司：{COMPANY}")
print(f"期间：{periods[0]} - {periods[-1]}（共 {n} 期，2023 为基期）")
print(f"随机种子：{SEED}")
for k, v in meta["row_counts"].items():
    print(f"  - {k:24s} 行数 {v}")

check_bs = (df_bs["资产总计"] - df_bs["负债和所有者权益总计"]).abs().max()
check_cf = df_cf["勾稽差异"].abs().max()
print("-" * 78)
print(f"[自检1] 资产负债表平衡最大差异：{check_bs:.4f} 万元")
print(f"[自检2] 现金流量表勾稽最大差异：{check_cf:.4f} 万元")

ann = df_is[df_is["期间"].str.startswith("2024")].sum(numeric_only=True)
ann2 = df_is[df_is["期间"].str.startswith("2025")].sum(numeric_only=True)
print(f"[自检3] 2024 收入 {ann['营业收入']:,.0f}，净利 {ann['净利润']:,.0f}；"
      f"2025 收入 {ann2['营业收入']:,.0f}，净利 {ann2['净利润']:,.0f}")
print(f"        收入同比 {(ann2['营业收入']/ann['营业收入']-1)*100:+.2f}%，"
      f"净利同比 {(ann2['净利润']/ann['净利润']-1)*100:+.2f}%")
ocf25 = df_cf[df_cf["期间"].str.startswith("2025")]["经营活动现金流量净额"].sum()
print(f"[自检4] 2025 经营活动现金流量净额合计：{ocf25:,.0f} 万元")
lr = df_bs[df_bs["期间"] == "2025Q4"].iloc[0]
lr24 = df_bs[df_bs["期间"] == "2024Q4"].iloc[0]
print(f"[自检5] 资产负债率 2024Q4 {lr24['负债合计']/lr24['资产总计']*100:.2f}% → "
      f"2025Q4 {lr['负债合计']/lr['资产总计']*100:.2f}%")
print(f"[自检6] 2025Q4 应收账款周转天数设计值 {DSO[-1]} 天，存货 {DIO[-1]} 天")
print("=" * 78)
