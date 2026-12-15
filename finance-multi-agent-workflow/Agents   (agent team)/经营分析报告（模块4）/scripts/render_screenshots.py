#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成模块 4 报告脱敏截图（4 张）。

用法：
    python scripts/render_screenshots.py

依赖：本机 chromium/google-chrome；中文字体 Noto Sans CJK。
输出：screenshots/01_报告首页.png 至 04_口径与溯源.png
"""

from __future__ import annotations

import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "screenshots"
OUT.mkdir(exist_ok=True)

CSS = """
@page { size: 1600px 1100px; margin: 0; }
* { box-sizing: border-box; }
body {
  margin: 0; width: 1600px; height: 1100px; background: #f4f6fa;
  font-family: "Noto Sans CJK SC", "Noto Sans SC", "Microsoft YaHei", sans-serif;
  color: #16202e;
}
.page { position: relative; width: 1600px; height: 1100px; padding: 64px 72px 92px; background:
  radial-gradient(circle at 92% 6%, rgba(31,94,168,.10), transparent 40%),
  linear-gradient(135deg, #ffffff 0%, #f7f9fc 62%, #eef3f9 100%);
}
.top { display: flex; justify-content: space-between; align-items: center; }
.brand { font-size: 18px; letter-spacing: .12em; color: #5b6b80; }
.badge { background: #b42318; color: #fff; padding: 9px 16px; border-radius: 999px; font-size: 16px; font-weight: 700; }
h1 { margin: 54px 0 14px; font-size: 64px; line-height: 1.16; letter-spacing: -.02em; color: #0f2744; }
h1 .accent { color: #1f5ea8; }
.sub { font-size: 27px; color: #3d4f66; margin-bottom: 10px; }
.meta { font-size: 18px; color: #6b7c91; }
.rule { width: 100%; height: 2px; background: linear-gradient(90deg,#1f5ea8,#9fc0e4,transparent); margin: 30px 0 34px; }
.kpis { display: grid; grid-template-columns: repeat(3, 1fr); gap: 20px; }
.kpi { background: #fff; border: 1px solid #dce5f0; border-radius: 16px; padding: 24px 26px; box-shadow: 0 6px 20px rgba(24,45,72,.06); }
.kpi .label { font-size: 17px; color: #64758b; margin-bottom: 10px; }
.kpi .value { font-size: 38px; font-weight: 800; color: #102a4c; letter-spacing: -.02em; }
.kpi .note { font-size: 15px; color: #7a8a9e; margin-top: 8px; }
.kpi.red .value { color: #b42318; }
.kpi.blue .value { color: #1f5ea8; }
h2 { font-size: 42px; margin: 8px 0 8px; color: #0f2744; letter-spacing: -.01em; }
.lead { font-size: 19px; color: #5b6b80; margin-bottom: 26px; }
table { width: 100%; border-collapse: collapse; background: #fff; border: 1px solid #dce5f0; border-radius: 14px; overflow: hidden; }
th { background: #eaf1f9; color: #24405f; font-size: 17px; text-align: left; padding: 13px 14px; border-bottom: 1px solid #d8e3ef; }
td { font-size: 17px; padding: 12px 14px; border-bottom: 1px solid #edf2f7; color: #22364c; vertical-align: top; }
tr:last-child td { border-bottom: 0; }
td.num { font-variant-numeric: tabular-nums; font-weight: 700; }
.red { color: #b42318; font-weight: 700; }
.green { color: #137a4b; font-weight: 700; }
.tag { display: inline-block; font-size: 13px; padding: 3px 8px; border-radius: 6px; background: #eef3f9; color: #45617f; font-weight: 700; }
.tag.fact { background: #e7f2ff; color: #1f5ea8; }
.tag.infer { background: #fff4df; color: #9a5b00; }
.tag.risk { background: #fdecea; color: #b42318; }
.concl { display: grid; gap: 12px; }
.crow { display: grid; grid-template-columns: 54px 1fr 150px; gap: 16px; background: #fff; border: 1px solid #dce5f0; border-radius: 12px; padding: 16px 18px; }
.cno { font-size: 26px; font-weight: 800; color: #9fb3c9; }
.ctitle { font-size: 21px; font-weight: 800; color: #102a4c; margin-bottom: 5px; }
.cdesc { font-size: 16px; color: #51647a; line-height: 1.55; }
.two { display: grid; grid-template-columns: 1.25fr .75fr; gap: 26px; }
.card { background: #fff; border: 1px solid #dce5f0; border-radius: 14px; padding: 22px 24px; box-shadow: 0 6px 20px rgba(24,45,72,.05); }
.card h3 { margin: 0 0 12px; font-size: 21px; color: #102a4c; }
.card p, .card li { font-size: 16px; color: #4c5f75; line-height: 1.65; }
.card ul { margin: 8px 0 0 18px; padding: 0; }
.footer { position: absolute; left: 72px; right: 72px; bottom: 28px; display: flex; justify-content: space-between; font-size: 14px; color: #7a8a9e; border-top: 1px solid #dbe5f0; padding-top: 10px; }
.watermark { position: absolute; right: 56px; top: 240px; font-size: 74px; font-weight: 900; color: rgba(180,35,24,.055); transform: rotate(-18deg); letter-spacing: .06em; pointer-events: none; }
.small { font-size: 14px; color: #7a8a9e; line-height: 1.6; }
"""


def html(body: str) -> str:
    return f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><style>{CSS}</style></head>
<body><div class="page">{body}<div class="watermark">模拟数据 · 非真实企业</div>
<div class="footer"><span>模块 4 案例｜数据源：模块 3 模拟案例（只读）｜所有数字可追溯至 T 编号</span><span>模拟数据，非真实企业</span></div></div></body></html>"""


pages = {
    "01_报告首页.html": html("""
<div class="top"><div class="brand">FINANCE AUTOMATION · 经营分析案例</div><div class="badge">100% 模拟数据 · 非真实企业</div></div>
<h1>2025 年度<br><span class="accent">经营分析报告</span></h1>
<div class="sub">华东精密部件股份有限公司（虚构主体）</div>
<div class="meta">2025FY｜金额单位：万元｜2023 为基期｜报告版本 v2</div>
<div class="rule"></div>
<div class="kpis">
  <div class="kpi"><div class="label">营业收入</div><div class="value">116,195.40</div><div class="note">同比 <span class="red">-7.78%</span>；Q4 单季 23,199.40（-33.33%）</div></div>
  <div class="kpi blue"><div class="label">毛利率</div><div class="value">25.69%</div><div class="note">报表 -2.72pp；可比口径真实 -3.53pp</div></div>
  <div class="kpi red"><div class="label">净利润</div><div class="value">-340.31</div><div class="note">2024 年 10,000.49；同比 -103.40%</div></div>
  <div class="kpi red"><div class="label">经营现金流</div><div class="value">-15,506.83</div><div class="note">2024 年 11,587.89；自由现金流 -22,206.83</div></div>
  <div class="kpi"><div class="label">资产负债率</div><div class="value">54.02%</div><div class="note">同比 +8.52pp；短债占比 74.80%</div></div>
  <div class="kpi"><div class="label">收入预算完成率</div><div class="value">82.94%</div><div class="note">预算 140,088.00；实际 116,195.40</div></div>
</div>
<div class="small" style="margin-top:26px">本报告仅用于流程验证与教学演示；客户名为客户甲—戊（脱敏），行业基准为模拟值。所有财务数字附 T 编号，可在数字溯源表中检索。</div>
"""),
    "02_核心结论.html": html("""
<div class="top"><div class="brand">模块 4｜核心结论</div><div class="badge">模拟数据 · 非真实企业</div></div>
<h2>七条结论：收入断崖、毛利被政策“美化”、现金承压</h2>
<div class="lead">每条结论均对应报告章节与 T 编号；【事实】可直接复算，【推断】需业务确认，【风险】为前瞻判断。</div>
<div class="concl">
  <div class="crow"><div class="cno">01</div><div><div class="ctitle">收入全年 -7.78%，Q3/Q4 断崖，量减价升 <span class="tag fact">事实</span></div><div class="cdesc">116,195.40 万元；Q1/Q2 +15.78%/+7.54%，Q3/Q4 -15.54%/-33.33%；销量 37.1 万件（2024 40.7），均价 3,131.95 元/件。</div></div><div class="tag">T0010 / T0183–T0188</div></div>
  <div class="crow"><div class="cno">02</div><div><div class="ctitle">报表毛利率 -2.72pp，真实经营 -3.53pp <span class="tag fact">事实</span></div><div class="cdesc">28.41%→25.69%；政策净影响 +0.81pp（本期 +1.20、基期 +0.39）；还原原政策 28.02%→24.49%。</div></div><div class="tag">T0492 / T0493 / T0494</div></div>
  <div class="crow"><div class="cno">03</div><div><div class="ctitle">净利润由盈转亏，费用刚性与减值放大 <span class="tag fact">事实</span></div><div class="cdesc">10,000.49→-340.31 万元；期间费用率 16.43%→19.17%；减值 648.99→4,727.81 万元（占收入 0.52%→4.07%）。</div></div><div class="tag">T0059 / T0060 / T0813</div></div>
  <div class="crow"><div class="cno">04</div><div><div class="ctitle">经营现金流转负，靠新增有息负债维持 <span class="tag fact">事实</span></div><div class="cdesc">11,587.89→-15,506.83 万元；营运资本占用 +23,068.53 万元；有息负债 40,500→63,500 万元。</div></div><div class="tag">T0287 / T0288 / T0797</div></div>
  <div class="crow"><div class="cno">05</div><div><div class="ctitle">负债率 +8.52pp，短债占比 74.80% <span class="tag risk">风险</span></div><div class="cdesc">现金短债比 0.57；利息保障倍数 6.99→0.84；净负债/EBITDA 0.63→4.60。</div></div><div class="tag">T0208 / T0801 / T0805</div></div>
  <div class="crow"><div class="cno">06</div><div><div class="ctitle">毛利领先模拟行业，但效率全面落后 <span class="tag infer">推断</span></div><div class="cdesc">毛利率高于中位 4.79pp；净利率 -5.79pp、ROE -8.43pp、DSO +38 天、DIO +36 天；问题在效率而非定价。</div></div><div class="tag">T0878 / T0890 / T0926</div></div>
  <div class="crow"><div class="cno">07</div><div><div class="ctitle">预算完成 82.94%，销量缺口是主因 <span class="tag infer">推断</span></div><div class="cdesc">销量影响 -24,336.00 万元、单价影响 +536.62 万元、交叉 -93.22 万元；净利润完成率 -2.97%。</div></div><div class="tag">T0572 / T0753–T0756</div></div>
</div>
"""),
    "03_指标表.html": html("""
<div class="top"><div class="brand">模块 4｜指标情况（节选）</div><div class="badge">模拟数据 · 非真实企业</div></div>
<h2>核心指标：盈利、现金流与周转同步恶化</h2>
<div class="lead">金额单位万元；比率保留 2 位小数；2024FY vs 2025FY。数据来自 data/module3_data/01–09 表。</div>
<table>
<tr><th style="width:24%">指标</th><th style="width:15%">2024FY</th><th style="width:15%">2025FY</th><th style="width:18%">变动</th><th>读法 / 溯源</th></tr>
<tr><td>营业收入</td><td class="num">126,000.30</td><td class="num">116,195.40</td><td class="red">-7.78%</td><td>Q4 单季 -33.33%；T0009/T0010/T0188</td></tr>
<tr><td>毛利率（报表）</td><td class="num">28.41%</td><td class="num">25.69%</td><td class="red">-2.72pp</td><td>可比口径真实 -3.53pp；T0029/T0030/T0494</td></tr>
<tr><td>期间费用率</td><td class="num">16.43%</td><td class="num">19.17%</td><td class="red">+2.74pp</td><td>费用绝对额 20,702.56→22,276.46；T0039/T0040/T0771</td></tr>
<tr><td>净利润</td><td class="num">10,000.49</td><td class="num">-340.31</td><td class="red">-103.40%</td><td>Q3/Q4 单季亏损 -678.12/-2,341.23；T0059/T0060/T0452</td></tr>
<tr><td>净利率</td><td class="num">7.94%</td><td class="num">-0.29%</td><td class="red">由正转负</td><td>T0069/T0070</td></tr>
<tr><td>ROE（摊薄）</td><td class="num">13.06%</td><td class="num">-0.43%</td><td class="red">由正转负</td><td>T0097/T0098</td></tr>
<tr><td>经营活动现金流</td><td class="num">11,587.89</td><td class="num">-15,506.83</td><td class="red">由正转负</td><td>自由现金流 -22,206.83；T0287/T0288/T0326</td></tr>
<tr><td>资产负债率</td><td class="num">45.50%</td><td class="num">54.02%</td><td class="red">+8.52pp</td><td>短债占比 74.80%；T0207/T0208/T0801</td></tr>
<tr><td>应收账款周转天数</td><td class="num">62</td><td class="num">118</td><td class="red">+56 天</td><td>模拟行业中位 80 天；T0127/T0128/T0922</td></tr>
<tr><td>存货周转天数</td><td class="num">88</td><td class="num">133</td><td class="red">+45 天</td><td>现金转换周期 80→166 天；T0137/T0138/T0158</td></tr>
</table>
<div class="small" style="margin-top:22px">注：上表为报告 2.3/2.4/2.5 的节选；完整指标、公式与来源见 calculations/报告指标口径与数据字典.md。所有数字均可在 data/module3_data/ 原表复核。</div>
"""),
    "04_口径与溯源.html": html("""
<div class="top"><div class="brand">模块 4｜口径与溯源</div><div class="badge">模拟数据 · 非真实企业</div></div>
<h2>先冻结口径，再读数字</h2>
<div class="lead">政策桥把“报表同比”拆成“真实经营 + 政策净影响”；客户占比固定 Q4 期末口径。</div>
<div class="two">
  <div class="card">
    <h3>政策桥：-2.72pp = -3.53pp + 0.81pp</h3>
    <table style="box-shadow:none">
      <tr><th>项目</th><th>数值</th><th>T 编号</th></tr>
      <tr><td>2024 原政策毛利率</td><td class="num">28.02%</td><td>T0485</td></tr>
      <tr><td>追溯调整（重述）</td><td class="num">+0.39pp</td><td>T0486</td></tr>
      <tr><td>2024 重述毛利率</td><td class="num">28.41%</td><td>T0487</td></tr>
      <tr><td>2025 报告毛利率</td><td class="num">25.69%</td><td>T0488</td></tr>
      <tr><td>报表内同比</td><td class="num red">-2.72pp</td><td>T0494</td></tr>
      <tr><td>2025 原政策毛利率</td><td class="num">24.49%</td><td>T0490</td></tr>
      <tr><td>真实经营变动</td><td class="num red">-3.53pp</td><td>T0492</td></tr>
      <tr><td>政策净影响</td><td class="num green">+0.81pp</td><td>T0493</td></tr>
    </table>
    <p class="small" style="margin-top:12px">不使用：2024 原披露 28.02% vs 2025 报告 25.69% = -2.34pp，跨报告期口径不可比，仅作警示。</p>
  </div>
  <div class="card">
    <h3>客户占比：只用 Q4 期末口径</h3>
    <p><b>2025Q4 期末单季：</b>第一大 <span class="red">34.0%</span>、前五大 <span class="red">64.0%</span>；2024Q4 为 30.0%/56.0%。</p>
    <p class="small">全文不混用全年加权口径。客户名为客户甲—戊（脱敏）。</p>
    <h3 style="margin-top:22px">T 编号怎么用</h3>
    <ul>
      <li>报告每个数字后附 `Txxxx`；在 <b>数字溯源表.xlsx / 数字溯源</b> 检索。</li>
      <li>示例：T0492 = 真实经营变动 -3.5341；T0493 = 政策净影响 0.8125。</li>
      <li>2023FY 的 T0465–T0468 备注字段错位，报告未直接引用。</li>
      <li>派生指标（ROA、周转率等）来源需同时看 01/02 表。</li>
    </ul>
    <p class="small" style="margin-top:12px">复核脚本：scripts/verify_report.py；输出 outputs/核对结果.json。</p>
  </div>
</div>
"""),
}

CHROME_CANDIDATES = ["/opt/google/chrome/chrome", "/usr/local/bin/chromium", "google-chrome"]


def find_chrome() -> str | None:
    for c in CHROME_CANDIDATES:
        p = shutil.which(c) if not c.startswith("/") else (c if Path(c).exists() else None)
        if p:
            return p
    return None


def main() -> int:
    chrome = find_chrome()
    if not chrome:
        print("未找到 chromium/google-chrome，无法截图", file=sys.stderr)
        return 2
    tmp = ROOT / ".render_tmp"
    tmp.mkdir(exist_ok=True)
    for name, content in pages.items():
        hp = tmp / name
        hp.write_text(content, encoding="utf-8")
        png = OUT / (name.replace(".html", ".png"))
        cmd = [chrome, "--headless=new", "--no-sandbox", "--disable-gpu", "--hide-scrollbars",
               "--force-device-scale-factor=1", "--window-size=1600,1100",
               f"--screenshot={png}", hp.as_uri()]
        r = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        if r.returncode != 0 or not png.exists():
            print(f"截图失败：{name}\n{r.stderr[-800:]}", file=sys.stderr)
            return 3
        print(f"OK {png.name} {png.stat().st_size} bytes")
    shutil.rmtree(tmp, ignore_errors=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
