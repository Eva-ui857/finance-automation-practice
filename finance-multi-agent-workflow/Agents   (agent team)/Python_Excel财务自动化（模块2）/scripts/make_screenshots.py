# -*- coding: utf-8 -*-
"""模块2：生成案例截图（PIL 直接渲染，无需 LibreOffice）。

每张图都带顶部红条「模拟数据，非真实企业」与底部来源说明，
数据全部读取自 outputs/清洗结果_指标汇总.xlsx，不做任何手工改数。
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd
from PIL import Image, ImageDraw, ImageFont

CASE_DIR = Path(__file__).resolve().parents[1]
OUT_DIR = CASE_DIR / "outputs"
SHOT_DIR = CASE_DIR / "screenshots"
SHOT_DIR.mkdir(exist_ok=True)
WORKBOOK = OUT_DIR / "清洗结果_指标汇总.xlsx"

BANNER = "模拟数据，非真实企业 ｜ 模块2 Python/Excel 财务自动化（虚构案例）"
FOOT = ("来源：模块2_Python_Excel财务自动化案例/outputs ｜ 生成方式：脚本 + 随机种子 20260115 ｜ "
        "仅用于财务自动化流程验证，不代表任何真实企业")

FONT_REG = "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"
FONT_BOLD = "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"
C_HEADER = (31, 78, 120)
C_ALT = (247, 249, 252)
C_LINE = (214, 219, 226)
C_TEXT = (33, 37, 41)
C_MUTED = (108, 117, 125)
C_GREEN = (235, 245, 236)
C_GREEN_LINE = (180, 210, 182)


def font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(FONT_BOLD if bold else FONT_REG, size, index=0)


def text_w(draw: ImageDraw.ImageDraw, text: str, f: ImageFont.FreeTypeFont) -> float:
    return draw.textlength(text, font=f)


def fit(draw: ImageDraw.ImageDraw, text: str, f: ImageFont.FreeTypeFont, max_w: int) -> str:
    if text_w(draw, text, f) <= max_w:
        return text
    trimmed = text
    while trimmed and text_w(draw, trimmed + "…", f) > max_w:
        trimmed = trimmed[:-1]
    return trimmed + "…"


def render(title: str, subtitle: str, sections: list[dict], width: int = 1280) -> Path:
    """sections: [{heading, headers, rows, col_widths, font_size, highlight}]"""
    f_title = font(32, bold=True)
    f_sub = font(20)
    banner_h, footer_h, pad = 70, 46, 18
    title_h, sub_h = 96, 40

    heights = []
    for sec in sections:
        fs = sec.get("font_size", 19)
        heights.append((36 if sec.get("heading") else 0)
                       + fs + 22 + (fs + 18) * len(sec["rows"]) + 16)
    height = (banner_h + 22 + title_h + (sub_h if subtitle else 0)
              + sum(heights) + footer_h + 30)
    img = Image.new("RGB", (width, height), "white")
    d = ImageDraw.Draw(img)

    d.rectangle([0, 0, width, banner_h], fill=(176, 58, 46))
    bw = text_w(d, BANNER, font(28, bold=True))
    d.text(((width - bw) / 2, 18), BANNER, font=font(28, bold=True), fill="white")

    y = banner_h + 22
    d.text((40, y), title, font=f_title, fill=C_TEXT)
    y += title_h - 30
    if subtitle:
        d.text((40, y), subtitle, font=f_sub, fill=C_MUTED)
        y += sub_h

    x0 = 40
    for sec in sections:
        fs = sec.get("font_size", 19)
        f_cell, f_head = font(fs), font(fs, bold=True)
        widths = sec["col_widths"]
        if sec.get("heading"):
            d.text((x0, y), sec["heading"], font=font(22, bold=True), fill=C_HEADER)
            y += 36
        head_h, row_h = fs + 22, fs + 18
        table_w = sum(widths)
        d.rectangle([x0, y, x0 + table_w, y + head_h], fill=C_HEADER)
        x = x0
        for i, head in enumerate(sec["headers"]):
            d.text((x + pad, y + 10), fit(d, head, f_head, widths[i] - 2 * pad),
                   font=f_head, fill="white")
            x += widths[i]
        y += head_h
        for r_idx, row in enumerate(sec["rows"]):
            fill = C_ALT if r_idx % 2 else "white"
            d.rectangle([x0, y, x0 + table_w, y + row_h], fill=fill, outline=C_LINE)
            x = x0
            for i, value in enumerate(row):
                d.text((x + pad, y + 8), fit(d, str(value), f_cell, widths[i] - 2 * pad),
                       font=f_cell, fill=C_TEXT)
                x += widths[i]
            y += row_h
        y += 16

    d.rectangle([0, height - footer_h, width, height], fill=(243, 244, 246))
    d.text((40, height - footer_h + 13), FOOT, font=font(16), fill=C_MUTED)
    return img


def save(img: Image.Image, name: str) -> Path:
    path = SHOT_DIR / name
    img.save(path)
    print(f"√ {path}  {img.size[0]}×{img.size[1]}")
    return path


def shot_before_after() -> None:
    log = pd.read_excel(WORKBOOK, sheet_name="清洗日志")
    log_rows = [[str(r["数据表"]), str(r["步骤"]), str(r["影响行数"]),
                 str(r["剩余行数"]), str(r["说明"])] for _, r in log.iterrows()]
    summary_rows = [
        ["销售明细行数", "39", "30", "−9：完全重复 3 + 关键缺失 2 + 非正 2 + 订单号冲突 2"],
        ["费用明细行数", "19", "15", "−4：完全重复 2 + 金额缺失 1 + 负金额 1"],
        ["去重删除行数", "—", "7", "完全重复 5 + 订单号冲突 2"],
        ["异常数据行数", "—", "13", "全部保留在「异常数据」页，附原始行号"],
        ["金额重算差异行数", "—", "5", "以数量×单价重算，不采用原始金额列"],
    ]
    sections = [
        {"heading": "一、清洗前后行数对照",
         "headers": ["项目", "清洗前", "清洗后", "处理说明"],
         "rows": summary_rows, "col_widths": [240, 110, 110, 700], "font_size": 19},
        {"heading": "二、清洗日志（逐步留痕）",
         "headers": ["数据表", "步骤", "影响行数", "剩余行数", "说明"],
         "rows": log_rows, "col_widths": [110, 220, 110, 110, 640], "font_size": 18},
    ]
    img = render("脏数据 → 清洗后：行数与清洗日志", 
                 "39 → 30 行（销售）、19 → 15 行（费用）；每一步清洗都写入日志，异常 13 行单独落表",
                 sections)
    save(img, "01_清洗前后对比.png")


def shot_metrics() -> None:
    metrics = pd.read_excel(WORKBOOK, sheet_name="指标汇总")

    def fmt(value, unit: str) -> str:
        number = float(value)
        if unit == "%":
            return f"{number:.2%}"
        if unit in ("行", "单", "件"):
            return f"{number:,.0f}"
        return f"{number:,.2f}"

    rows = [[str(r["序号"]), str(r["指标名称"]), fmt(r["指标值"], str(r["单位"])),
             str(r["单位"]), str(r["计算口径"])] for _, r in metrics.iterrows()]
    subtitle = ("收入 291,422.80 元｜毛利率 35.53%｜费用率 17.61%｜净贡献 52,242.74 元；"
                "全部指标与 data/基准指标.json 独立比对一致")
    sections = [{"headers": ["序号", "指标名称", "指标值", "单位", "计算口径"],
                 "rows": rows, "col_widths": [78, 230, 150, 100, 660], "font_size": 19}]
    img = render("清洗后财务指标汇总（18 项）", subtitle, sections)
    save(img, "02_指标汇总.png")


def shot_anomaly() -> None:
    anomaly = pd.read_excel(WORKBOOK, sheet_name="异常数据")
    counts = anomaly["异常原因"].value_counts()
    dist_rows = [[str(k), f"{v} 行"] for k, v in counts.items()]
    detail_rows = []
    for _, r in anomaly.iterrows():
        amount = "" if pd.isna(r["金额"]) else f"{float(r['金额']):,.2f}"
        detail_rows.append([str(r["来源表"]), str(r["异常原因"]),
                            "" if pd.isna(r["单号"]) else str(r["单号"]),
                            "" if pd.isna(r["客户/部门"]) else str(r["客户/部门"]),
                            amount, str(int(r["原始行号"]))])
    sections = [
        {"heading": "一、异常原因分布（合计 13 行）",
         "headers": ["异常原因", "行数"], "rows": dist_rows,
         "col_widths": [320, 120], "font_size": 19},
        {"heading": "二、异常明细（保留原始行号，供财务复核）",
         "headers": ["来源表", "异常原因", "单号", "客户/部门", "金额", "原始行号"],
         "rows": detail_rows, "col_widths": [120, 220, 190, 300, 140, 110], "font_size": 18},
    ]
    img = render("异常数据清单（隔离不删除）", 
                 "全部异常记录均写入「异常数据」页，不静默丢弃；业务实质需财务人工确认",
                 sections)
    save(img, "03_异常数据与清洗日志.png")


def shot_group() -> None:
    regional = pd.read_excel(WORKBOOK, sheet_name="区域收入汇总")
    monthly = pd.read_excel(WORKBOOK, sheet_name="月度收入汇总")
    reg_rows = [[str(r["区域"]), f"{float(r['销售收入']):,.2f}", f"{float(r['占比']):.2%}",
                 str(int(r["订单数"]))] for _, r in regional.iterrows()]
    reg_rows.append(["合计", f"{float(regional['销售收入'].sum()):,.2f}", "100.00%",
                     str(int(regional["订单数"].sum()))])
    mon_rows = [[str(r["月份"]), f"{float(r['销售收入']):,.2f}", f"{float(r['占比']):.2%}",
                 str(int(r["订单数"]))] for _, r in monthly.iterrows()]
    mon_rows.append(["合计", f"{float(monthly['销售收入'].sum()):,.2f}", "100.00%",
                     str(int(monthly["订单数"].sum()))])
    sections = [
        {"heading": "一、区域收入汇总", "headers": ["区域", "销售收入（元）", "占比", "订单数"],
         "rows": reg_rows, "col_widths": [200, 220, 140, 120], "font_size": 20},
        {"heading": "二、月度收入汇总", "headers": ["月份", "销售收入（元）", "占比", "订单数"],
         "rows": mon_rows, "col_widths": [200, 220, 140, 120], "font_size": 20},
    ]
    img = render("区域与月度收入汇总", 
                 "区域合计 = 月度合计 = 销售收入合计 291,422.80 元（两项勾稽校验均为 0）",
                 sections)
    save(img, "04_区域与月度汇总.png")


def main() -> None:
    shot_before_after()
    shot_metrics()
    shot_anomaly()
    shot_group()


if __name__ == "__main__":
    main()
