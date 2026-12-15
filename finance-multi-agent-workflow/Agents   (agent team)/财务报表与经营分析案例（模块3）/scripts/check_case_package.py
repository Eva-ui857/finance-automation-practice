# -*- coding: utf-8 -*-
"""数据包一致性检查：验证 data/01-13 之间的勾稽与报告数字一致性。"""
from __future__ import annotations

import json
from pathlib import Path

import pandas as pd

CASE = Path(__file__).resolve().parents[1] / "examples" / "模块3模拟案例"
D, O = CASE / "data", CASE / "outputs"
TOL = 0.02
R = []


def chk(code, item, exp, act, tol=TOL, note=""):
    try:
        ok = abs(float(exp) - float(act)) <= tol
    except (TypeError, ValueError):
        ok = exp == act
    R.append({"编号": code, "核对项": item, "预期": exp, "实际": act,
              "结论": "通过" if ok else "不通过", "说明": note})


is_ = pd.read_csv(D / "01_利润表.csv")
bs = pd.read_csv(D / "02_资产负债表.csv")
cf = pd.read_csv(D / "03_现金流量表.csv")
q = pd.read_csv(D / "04_季度收入.csv")
ce = pd.read_csv(D / "05_成本费用拆分.csv")
peer = pd.read_csv(D / "06_同业对比.csv")
sp = pd.read_csv(D / "07_收入拆分.csv")
imp = pd.read_csv(D / "08_减值明细.csv")
wc = pd.read_csv(D / "09_应收存货与周转.csv")
rk = pd.read_csv(D / "10_风险明细.csv")
bud = pd.read_csv(D / "13_预算与实际.csv")
br = pd.read_csv(D / "12_政策变更桥.csv")
tr = json.loads((O / "traceability_summary.json").read_text(encoding="utf-8"))

chk("C1", "三表期间一致且为 12 期", True,
    bool(list(is_["期间"]) == list(bs["期间"]) == list(cf["期间"]) and len(is_) == 12))
chk("C2", "资产=负债+所有者权益（12 期最大差异）", 0.0,
    round(float((bs["资产总计"] - bs["负债和所有者权益总计"]).abs().max()), 4))
chk("C3", "现金流勾稽（期初+经营+投资+筹资−期末，最大差异）", 0.0,
    round(float((cf["期初现金及现金等价物余额"] + cf["经营活动现金流量净额"]
                 + cf["投资活动现金流量净额"] + cf["筹资活动现金流量净额"]
                 - cf["期末现金及现金等价物余额"]).abs().max()), 4))
chk("C4", "期末现金 = 资产负债表现金（最大差异）", 0.0,
    round(float((cf["期末现金及现金等价物余额"] - bs["货币资金"]).abs().max()), 4))
und = bs["未分配利润"].shift(1) + is_["净利润"]
div = pd.Series(0.0, index=bs.index)
div.iloc[7] = 3150.0
sur = pd.Series([round(ni * 0.10, 2) if p.endswith("Q4") and ni > 0 else 0.0
                 for p, ni in zip(is_["期间"], is_["净利润"])])
chk("C5", "未分配利润滚动（期初+净利−分红−提取盈余公积）", 0.0,
    round(float((bs["未分配利润"].iloc[1:] - (und - div - sur).iloc[1:]).abs().max()), 4))

for y in ("2024FY", "2025FY"):
    chk(f"C6-{y[:4]}", f"07 收入拆分合计（按客户维度）= 01 营业收入（{y}）",
        round(float(is_[is_["期间"].str.startswith(y[:4])]["营业收入"].sum()), 2),
        round(float(sp[(sp["期间"] == y) & (sp["拆分维度"] == "按客户")]["收入(万元)"].sum()), 2))
chk("C7", "07 各维度占比合计与 100% 的最大偏差", 0.0,
    round(float(sp.groupby(["拆分维度", "期间"])["占比(%)"].sum().sub(100).abs().max()), 4))
chk("C8", "05 材料+人工+制造费用 = 营业成本（最大差异）", 0.0,
    round(float((ce["直接材料"] + ce["直接人工"] + ce["制造费用"] - ce["营业成本合计"]).abs().max()), 4))
chk("C9", "08 减值合计 = 01 2025 年减值损失合计",
    round(abs(float(is_[is_["期间"].str.startswith("2025")][["信用减值损失", "资产减值损失"]].sum().sum())), 2),
    round(float(imp[imp["期间"] == "2025FY"]["减值金额(万元)"].iloc[0]), 2))
w25 = wc[wc["期间"] == "2025Q4"].iloc[0]
chk("C10", "09 营运资本占用（2025Q4）= 应收+存货−应付",
    round(float(w25["应收账款"] + w25["存货"] - w25["应付账款"]), 2),
    round(float(w25["营运资本占用(应收+存货-应付)"]), 2))
chk("C11", "09 应收账款周转天数（2025Q4）= 期末应收/收入×365",
    round(float(w25["应收账款"] / is_[is_["期间"].str.startswith("2025")]["营业收入"].sum() * 365), 2),
    round(float(w25["应收账款周转天数"]), 2))
vw = bud[bud["指标"] == "量价分解-合计(万元)"]["差异额"].iloc[0]
gap = bud[bud["指标"] == "收入实际−预算(万元)"]["差异额"].iloc[0]
chk("C12", "13 量价分解合计 = 收入实际−预算", round(float(gap), 2), round(float(vw), 2))
sub = bud[bud["指标"] == "营业收入(万元)"]
chk("C13", "13 完成率 = 实际/预算（各期最大偏差）", 0.0,
    round(float((sub["实际"] / sub["预算"] * 100 - sub["完成率(%)"]).abs().max()), 4))
chk("C14", "10 风险明细 20 项（高 11 / 中 9）", "20/11/9",
    f"{len(rk)}/{int((rk['等级'] == '高').sum())}/{int((rk['等级'] == '中').sum())}")
rep = float(br[br["项目"].str.contains("报表内同比")]["数值"].iloc[0])
real = float(br[br["项目"].str.contains("真实经营变动")]["数值"].iloc[0])
net = float(br[br["项目"].str.contains("政策变更净影响")]["数值"].iloc[0])
chk("C15", "12 政策桥：报表内同比 = 真实变动 + 政策净影响", round(rep, 4), round(real + net, 4), tol=0.005,
    note=f"{real:+.2f} + {net:+.2f} = {real + net:+.2f}pp")
g25 = peer[(peer["指标"] == "毛利率") & (peer["期间"] == "2025FY")]["公司值"].iloc[0]
gm25 = (1 - is_[is_["期间"].str.startswith("2025")]["营业成本"].sum()
        / is_[is_["期间"].str.startswith("2025")]["营业收入"].sum()) * 100
chk("C16", "06 同业对比公司毛利率（2025）= 01 表复算值", round(gm25, 4), round(float(g25), 4))
chk("C17", "04 季度收入合计（2025）= 01 营业收入",
    round(float(is_[is_["期间"].str.startswith("2025")]["营业收入"].sum()), 2),
    round(float(q[q["季度"].str.startswith("2025")]["营业收入"].sum()), 2))
chk("C18", "报告数字溯源覆盖率 = 100%", 100.0, tr["coverage"])
chk("C19", "白名单外数字个数 = 0", 0, len(tr["unmatched"]))

df = pd.DataFrame(R)
passed = int((df["结论"] == "通过").sum())
lines = ["# 数据包一致性检查（模块 3 模拟案例）\n",
         f"- 核对项 {len(df)} 项，通过 {passed} 项，未通过 {len(df) - passed} 项",
         f"- 总体结论：{'全部通过' if passed == len(df) else '存在未通过项'}\n",
         "| 编号 | 核对项 | 预期 | 实际 | 结论 | 说明 |", "|---|---|---|---|---|---|"]
for r in R:
    lines.append(f"| {r['编号']} | {r['核对项']} | {r['预期']} | {r['实际']} | {r['结论']} | {r['说明']} |")
(O / "数据包一致性检查.md").write_text("\n".join(lines), encoding="utf-8")
print(f"{passed}/{len(df)} 通过")
for r in R:
    if r["结论"] != "通过":
        print("不通过:", r)
