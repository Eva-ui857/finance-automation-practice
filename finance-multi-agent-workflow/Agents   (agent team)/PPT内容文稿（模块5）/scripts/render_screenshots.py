#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成模块 5 PPT 内容文稿脱敏截图（4 张）。

用法：
    python scripts/render_screenshots.py

依赖：本机 chromium/google-chrome；中文字体 Noto Sans CJK。
输出：screenshots/01_PPT结构总览.png 至 04_页面数据映射.png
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
* { box-sizing: border-box; }
body { margin: 0; width: 1600px; height: 1100px; background: #eef2f7;
  font-family: "Noto Sans CJK SC","Noto Sans SC","Microsoft YaHei",sans-serif; color: #16202e; }
.page { position: relative; width: 1600px; height: 1100px; padding: 58px 68px 88px;
  background: radial-gradient(circle at 90% 4%, rgba(31,94,168,.10), transparent 42%), linear-gradient(135deg,#fff 0%,#f8fafc 60%,#edf3fa 100%); }
.top { display: flex; justify-content: space-between; align-items: center; }
.brand { font-size: 18px; letter-spacing: .12em; color: #5b6b80; }
.badge { background: #b42318; color: #fff; padding: 9px 16px; border-radius: 999px; font-size: 16px; font-weight: 700; }
h1 { margin: 46px 0 10px; font-size: 56px; line-height: 1.16; color: #0f2744; letter-spacing: -.02em; }
h1 .accent { color: #1f5ea8; }
.sub { font-size: 24px; color: #3d4f66; }
.lead { font-size: 18px; color: #65778d; margin: 14px 0 26px; }
h2 { font-size: 40px; margin: 6px 0 6px; color: #0f2744; }
.rule { height: 2px; background: linear-gradient(90deg,#1f5ea8,#9fc0e4,transparent); margin: 24px 0 28px; }
table { width: 100%; border-collapse: collapse; background: #fff; border: 1px solid #dce5f0; }
th { background: #eaf1f9; color: #24405f; font-size: 16px; text-align: left; padding: 11px 12px; border-bottom: 1px solid #d8e3ef; }
td { font-size: 16px; padding: 9px 12px; border-bottom: 1px solid #edf2f7; color: #22364c; vertical-align: top; }
tr:last-child td { border-bottom: 0; }
.num { font-variant-numeric: tabular-nums; font-weight: 800; }
.red { color: #b42318; font-weight: 800; }
.blue { color: #1f5ea8; font-weight: 800; }
.tag { display: inline-block; font-size: 13px; padding: 3px 8px; border-radius: 6px; background: #eef3f9; color: #45617f; font-weight: 700; }
.grid { display: grid; grid-template-columns: repeat(3,1fr); gap: 16px; }
.card { background:#fff; border:1px solid #dce5f0; border-radius: 14px; padding: 18px 20px; box-shadow: 0 6px 18px rgba(24,45,72,.05); }
.card .k { font-size: 15px; color:#6b7c91; }
.card .v { font-size: 34px; font-weight: 900; color:#102a4c; margin:6px 0 4px; }
.card .n { font-size: 14px; color:#7a8a9e; line-height:1.5; }
.card.red .v { color:#b42318; }
.card.blue .v { color:#1f5ea8; }
.footer { position:absolute; left:68px; right:68px; bottom:26px; display:flex; justify-content:space-between; font-size:14px; color:#7a8a9e; border-top:1px solid #dbe5f0; padding-top:10px; }
.watermark { position:absolute; right:54px; top:230px; font-size:76px; font-weight:900; color:rgba(180,35,24,.055); transform:rotate(-18deg); letter-spacing:.06em; pointer-events:none; }
.small { font-size:14px; color:#7a8a9e; line-height:1.6; }
.chart { background:#fff; border:1px solid #dce5f0; border-radius:14px; padding:18px 22px; }
.bars { display:flex; align-items:flex-end; gap:34px; height:250px; padding:10px 10px 0; border-bottom:2px solid #dbe5f0; }
.bar { flex:1; display:flex; flex-direction:column; justify-content:flex-end; align-items:center; }
.bar .rect { width:100%; background:linear-gradient(180deg,#4d8fce,#1f5ea8); border-radius:8px 8px 0 0; }
.bar .lab { font-size:14px; color:#5b6b80; margin-top:8px; }
.bar .val { font-size:14px; font-weight:800; color:#102a4c; margin-bottom:6px; }
.yoy { display:flex; gap:34px; padding:10px 10px 0; }
.yoy div { flex:1; text-align:center; font-size:14px; color:#5b6b80; }
.two { display:grid; grid-template-columns: 1.05fr .95fr; gap:24px; }
.list { margin:0; padding-left:20px; }
.list li { font-size:16px; color:#4c5f75; line-height:1.7; margin-bottom:6px; }
"""

def html(body: str) -> str:
    return f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><style>{CSS}</style></head>
<body><div class="page">{body}<div class="watermark">模拟数据 · 非真实企业</div>
<div class="footer"><span>模块 5 案例｜PPT 内容文稿｜数据源：模块 3 模拟案例 + 模块 4 报告</span><span>模拟数据，非真实企业</span></div></div></body></html>"""

pages = {
"01_PPT结构总览.html": html("""
<div class="top"><div class="brand">MODULE 5 · PPT 内容文稿</div><div class="badge">模拟数据 · 非真实企业</div></div>
<h1>12 页结构：<span class="accent">从结论到行动</span></h1>
<div class="sub">封面 1 页 + 正文 11 页｜每页四要素：标题 / 核心要点 / 图表建议 / 汇报备注</div>
<div class="rule"></div>
<table>
<tr><th style="width:7%">页</th><th style="width:20%">主题</th><th style="width:28%">核心内容</th><th style="width:25%">图表建议（类型）</th><th>主要数据源</th></tr>
<tr><td class="num">1</td><td>封面</td><td>主题 + 模拟数据声明</td><td>封面主视觉（无图表）</td><td>—</td></tr>
<tr><td class="num">2</td><td>执行摘要</td><td>6 个 KPI + 红黄绿信号</td><td>KPI 卡片</td><td>01/02/03/13 表</td></tr>
<tr><td class="num">3</td><td>收入趋势</td><td>全年 -7.78%；Q4 -33.33%</td><td>柱 + 同比折线</td><td>04 表</td></tr>
<tr><td class="num">4</td><td>收入结构</td><td>客户 34.0%/64.0%；产品 46/38/16</td><td>堆叠柱 + 条形</td><td>07 表</td></tr>
<tr><td class="num">5</td><td>毛利与政策桥</td><td>-2.72 = -3.53 + 0.81</td><td>瀑布图</td><td>12/01 表</td></tr>
<tr><td class="num">6</td><td>成本费用与减值</td><td>费用率 19.17%；减值 4,727.81</td><td>双轴组合图</td><td>05/08/01 表</td></tr>
<tr><td class="num">7</td><td>利润与预算</td><td>净利润 -340.31；完成 82.94%</td><td>瀑布图</td><td>13/01 表</td></tr>
<tr><td class="num">8</td><td>现金流与营运资本</td><td>OCF -15,506.83；CCC 166 天</td><td>柱 + 折线</td><td>03/09 表</td></tr>
<tr><td class="num">9</td><td>资本结构与偿债</td><td>负债率 54.02%；短债 74.80%</td><td>双轴组合图</td><td>02/11 表</td></tr>
<tr><td class="num">10</td><td>同业对比</td><td>毛利 +4.79pp；净利 -5.79pp</td><td>雷达图 / 斜坡图</td><td>06 表</td></tr>
<tr><td class="num">11</td><td>风险清单</td><td>20 项：高 11 / 中 9</td><td>风险矩阵 / 热力图</td><td>10/11 表</td></tr>
<tr><td class="num">12</td><td>建议与行动</td><td>先现金、后利润、再结构</td><td>三阶段路线图</td><td>09/02/13/07 表 + 报告 §5</td></tr>
</table>
<div class="small" style="margin-top:16px">每页图表建议均落到 data/module3_data/ 具体文件与字段；详见 calculations/页面数据映射与图表数据清单.md。</div>
"""),
"02_执行摘要页.html": html("""
<div class="top"><div class="brand">第 2 页｜执行摘要</div><div class="badge">模拟数据 · 非真实企业</div></div>
<h2>一页看懂 2025：收入、毛利、利润、现金、负债、预算</h2>
<div class="lead">来源：data/module3_data/01–03、13 表；所有数字附 T 编号，可在数字溯源表检索。</div>
<div class="grid">
  <div class="card"><div class="k">营业收入</div><div class="v">116,195.40</div><div class="n">同比 <span class="red">-7.78%</span>；Q4 单季 <span class="red">-33.33%</span>｜T0010/T0188</div></div>
  <div class="card blue"><div class="k">毛利率（报表）</div><div class="v">25.69%</div><div class="n">-2.72pp；可比口径真实 <span class="red">-3.53pp</span>｜T0030/T0492</div></div>
  <div class="card red"><div class="k">净利润</div><div class="v">-340.31</div><div class="n">2024 年 10,000.49；同比 -103.40%｜T0060/T0198</div></div>
  <div class="card red"><div class="k">经营现金流</div><div class="v">-15,506.83</div><div class="n">自由现金流 -22,206.83｜T0288/T0326</div></div>
  <div class="card"><div class="k">资产负债率</div><div class="v">54.02%</div><div class="n">+8.52pp；短债占比 74.80%｜T0208/T0801</div></div>
  <div class="card"><div class="k">收入预算完成率</div><div class="v">82.94%</div><div class="n">预算 140,088.00；实际 116,195.40｜T0572</div></div>
</div>
<div class="two" style="margin-top:24px">
  <div class="card"><div class="k" style="font-size:18px;color:#102a4c;font-weight:800;margin-bottom:8px">讲这三句话</div>
    <ul class="list">
      <li>收入不是价格问题，是销量问题：Q4 单价 3,178 元/件为全年最高，收入却 -33.33%。</li>
      <li>毛利率被会计政策“美化”：报表 -2.72pp，真实经营 -3.53pp。</li>
      <li>现金比利润更危险：经营现金流 -15,506.83 万元，靠新增有息负债 23,000 万元维持。</li>
    </ul>
  </div>
  <div class="card"><div class="k" style="font-size:18px;color:#102a4c;font-weight:800;margin-bottom:8px">汇报提醒</div>
    <div class="small">不要用全年 -7.78% 掩盖 Q4 -33.33%；不要把政策影响当成经营改善；客户占比为 2025Q4 期末口径（34.0%/64.0%）。</div>
  </div>
</div>
"""),
"03_收入页结构.html": html("""
<div class="top"><div class="brand">第 3 页｜收入趋势</div><div class="badge">模拟数据 · 非真实企业</div></div>
<h2>收入：全年下滑，Q3/Q4 断崖</h2>
<div class="lead">图表建议：组合图（柱：季度营业收入；线：同比）｜数据源：data/module3_data/04_季度收入.csv：季度、营业收入、同比(%)、销量(万件)、平均单价(元/件)</div>
<div class="chart">
  <div class="bars">
    <div class="bar"><div class="val">32,997.80</div><div class="rect" style="height:220px"></div><div class="lab">2025Q1</div></div>
    <div class="bar"><div class="val">32,802.00</div><div class="rect" style="height:219px"></div><div class="lab">2025Q2</div></div>
    <div class="bar"><div class="val">27,196.20</div><div class="rect" style="height:181px"></div><div class="lab">2025Q3</div></div>
    <div class="bar"><div class="val">23,199.40</div><div class="rect" style="height:155px;background:linear-gradient(180deg,#e07a70,#b42318)"></div><div class="lab">2025Q4</div></div>
  </div>
  <div class="yoy"><div class="blue">+15.78%</div><div class="blue">+7.54%</div><div class="red">-15.54%</div><div class="red">-33.33%</div></div>
</div>
<div class="two" style="margin-top:20px">
  <div class="card"><div class="k" style="font-size:17px;color:#102a4c;font-weight:800;margin-bottom:8px">核心要点</div>
    <ul class="list">
      <li>2025FY 收入 116,195.40 万元，同比 -7.78%（T0010/T0188）。</li>
      <li>Q1/Q2 同比 +15.78%/+7.54%；Q3/Q4 -15.54%/-33.33%（T0183–T0186）。</li>
      <li>销量 37.1 万件（2024 40.7）；均价 3,131.95 元/件，高于预算 3,120.00（T0837/T0838/T0544）。</li>
      <li>结论：收入下滑由销量驱动，不是价格驱动。</li>
    </ul>
  </div>
  <div class="card"><div class="k" style="font-size:17px;color:#102a4c;font-weight:800;margin-bottom:8px">汇报备注</div>
    <div class="small">先讲全年 -7.78%，再讲 Q4 -33.33%；不要用全年数掩盖 Q4 断崖。若被问“为什么不降价换量”，回答：毛利率已降至 25.69%，降价会进一步压缩毛利，且数据包不支持“降价能换回销量”的假设。</div>
  </div>
</div>
"""),
"04_页面数据映射.html": html("""
<div class="top"><div class="brand">页面数据映射</div><div class="badge">模拟数据 · 非真实企业</div></div>
<h2>每页图表建议都有“文件 + 字段”</h2>
<div class="lead">节选：page → 图表类型 → data 文件 → 字段 → T 编号。完整 12 页见 calculations/页面数据映射.csv。</div>
<table>
<tr><th style="width:6%">页</th><th style="width:18%">主题</th><th style="width:18%">图表类型</th><th style="width:24%">数据文件</th><th style="width:24%">字段</th><th>T 编号</th></tr>
<tr><td class="num">2</td><td>执行摘要</td><td>KPI 卡片</td><td>01/02/03/13 表</td><td>营业收入、净利润、负债合计、经营现金流、完成率(%)</td><td>T0010/T0060/T0208/T0572</td></tr>
<tr><td class="num">3</td><td>收入趋势</td><td>柱 + 同比折线</td><td>04_季度收入.csv</td><td>季度、营业收入、同比(%)、销量(万件)、平均单价(元/件)</td><td>T0183–T0188</td></tr>
<tr><td class="num">4</td><td>收入结构</td><td>堆叠柱 + 条形</td><td>07_收入拆分.csv</td><td>拆分维度、期间、项目、收入(万元)、同比(%)、占比(%)</td><td>T0826/T0825/T0828</td></tr>
<tr><td class="num">5</td><td>毛利与政策桥</td><td>瀑布图</td><td>12_政策变更桥.csv</td><td>项目、数值、单位</td><td>T0492/T0493/T0494</td></tr>
<tr><td class="num">6</td><td>成本费用与减值</td><td>双轴组合图</td><td>05_成本费用拆分.csv；08_减值明细.csv</td><td>期间费用率(%)、减值损失合计；资产类别、减值金额(万元)</td><td>T0040/T0813/T0860</td></tr>
<tr><td class="num">7</td><td>利润与预算</td><td>瀑布图</td><td>13_预算与实际.csv</td><td>预算、实际、差异额、差异率(%)、完成率(%)</td><td>T0570/T0572/T0753–T0756</td></tr>
<tr><td class="num">8</td><td>现金流与营运资本</td><td>柱 + CCC 折线</td><td>03_现金流量表.csv；09_应收存货与周转.csv</td><td>经营活动现金流量净额；营运资本占用(应收+存货-应付)、现金转换周期</td><td>T0288/T0797/T0158</td></tr>
<tr><td class="num">9</td><td>资本结构与偿债</td><td>双轴组合图</td><td>02_资产负债表.csv；11_预警阈值.csv</td><td>短期借款、一年内到期的非流动负债、长期借款、货币资金；预警阈值、实际值</td><td>T0217/T0218/T0805</td></tr>
<tr><td class="num">10</td><td>同业对比</td><td>雷达图 / 斜坡图</td><td>06_同业对比.csv</td><td>指标、公司值、行业中位值、与中位差、评价</td><td>T0878/T0890/T0902</td></tr>
<tr><td class="num">11</td><td>风险清单</td><td>风险矩阵 / 热力图</td><td>10_风险明细.csv；11_预警阈值.csv</td><td>风险编号、等级、触发指标、阈值、实际值；是否触发</td><td>T0778/T0779/T0780</td></tr>
<tr><td class="num">12</td><td>建议与行动</td><td>三阶段路线图</td><td>09/02/13/07 表 + 报告 §5</td><td>周转天数、短期借款、完成率(%)、占比(%)</td><td>T0128/T0138/T0801/T0826</td></tr>
</table>
<div class="small" style="margin-top:14px">注：目标值（85 天、110 天、17.0%、50%、25%、55%）来自模块 4 报告 §5，图中需标“目标/测算”，不得与历史实际值混画。</div>
"""),
}

CHROME_CANDIDATES = ["/opt/google/chrome/chrome", "/usr/local/bin/chromium", "/usr/local/bin/google-chrome", "google-chrome"]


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
        png = OUT / name.replace(".html", ".png")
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
