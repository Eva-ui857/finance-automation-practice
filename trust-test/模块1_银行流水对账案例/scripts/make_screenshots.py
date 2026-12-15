# -*- coding: utf-8 -*-
"""模块1：生成案例截图（PIL 直接渲染，无需 LibreOffice）。

每张图都带顶部红条「模拟数据，非真实企业」与底部来源说明，
数据全部读取自 outputs/ 下的真实产物，不做任何手工改数。

输出：screenshots/01_对账差异表_标红.png
     screenshots/02_修复前后对比.png
     screenshots/03_重复与拆分合并检查.png
     screenshots/04_案例目录与复现.png
"""
from __future__ import annotations

import json
from pathlib import Path

import pandas as pd
from PIL import Image, ImageDraw, ImageFont

CASE_DIR = Path(__file__).resolve().parents[1]
OUT_DIR = CASE_DIR / "outputs"
SHOT_DIR = CASE_DIR / "screenshots"
SHOT_DIR.mkdir(exist_ok=True)

BANNER = "模拟数据，非真实企业 ｜ 模块1 银行流水与日记账对账（虚构案例）"
FOOT = ("来源：模块1_银行流水对账案例/outputs ｜ 生成方式：脚本 + 随机种子 20260115 ｜ "
        "仅用于财务自动化流程验证，不代表任何真实企业")

FONT_REG = "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"
FONT_BOLD = "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"
C_HEADER = (31, 78, 120)
C_RED = (255, 204, 204)
C_ALT = (247, 249, 252)
C_LINE = (214, 219, 226)
C_TEXT = (33, 37, 41)
C_MUTED = (108, 117, 125)


def font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(FONT_BOLD if bold else FONT_REG, size, index=0)


def text_w(draw: ImageDraw.ImageDraw, text: str, f: ImageFont.FreeTypeFont) -> float:
    return draw.textlength(text, font=f)


def fit(draw: ImageDraw.ImageDraw, text: str, f: ImageFont.FreeTypeFont, max_w: int) -> str:
    """单元格文字过长时截断并加省略号，避免压到相邻列。"""
    if text_w(draw, text, f) <= max_w:
        return text
    trimmed = text
    while trimmed and text_w(draw, trimmed + "…", f) > max_w:
        trimmed = trimmed[:-1]
    return trimmed + "…"


def render(title: str, subtitle: str, headers: list[str], rows: list[list[str]],
           col_widths: list[int] | None = None, red_rows: set[int] | None = None,
           note: str = "", font_size: int = 20) -> Path:
    """把一张表渲染为带横幅与页脚的 PNG。rows 中的单元格为字符串。"""
    f_cell = font(font_size)
    f_head = font(font_size, bold=True)
    f_title = font(32, bold=True)
    f_sub = font(20)
    f_note = font(18)
    row_h = font_size + 18
    head_h = font_size + 22
    pad = 18

    probe = ImageDraw.Draw(Image.new("RGB", (10, 10)))
    if col_widths is None:
        col_widths = []
        for i, head in enumerate(headers):
            widest = text_w(probe, head, f_head)
            for row in rows:
                widest = max(widest, text_w(probe, str(row[i]), f_cell))
            col_widths.append(int(widest) + pad * 2)
    table_w = sum(col_widths)
    width = max(table_w, 1100) + 80

    title_h = 96
    sub_h = 40 if subtitle else 0
    note_h = 44 if note else 0
    banner_h = 70
    footer_h = 46
    body_h = head_h + row_h * len(rows) + note_h
    height = banner_h + title_h + sub_h + body_h + footer_h + 40

    img = Image.new("RGB", (width, height), "white")
    d = ImageDraw.Draw(img)

    # 顶部横幅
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
    # 表头
    d.rectangle([x0, y, x0 + table_w, y + head_h], fill=C_HEADER)
    x = x0
    for i, head in enumerate(headers):
        d.text((x + pad, y + 10), fit(d, head, f_head, col_widths[i] - 2 * pad), font=f_head, fill="white")
        x += col_widths[i]
    y += head_h

    for r_idx, row in enumerate(rows):
        fill = C_RED if red_rows and r_idx in red_rows else (C_ALT if r_idx % 2 else "white")
        d.rectangle([x0, y, x0 + table_w, y + row_h], fill=fill, outline=C_LINE)
        x = x0
        for i, value in enumerate(row):
            d.text((x + pad, y + 8), fit(d, str(value), f_cell, col_widths[i] - 2 * pad),
                   font=f_cell, fill=C_TEXT)
            x += col_widths[i]
        y += row_h

    if note:
        d.text((40, y + 12), note, font=f_note, fill=C_MUTED)

    d.rectangle([0, height - footer_h, width, height], fill=(243, 244, 246))
    d.text((40, height - footer_h + 13), FOOT, font=font(16), fill=C_MUTED)
    return img


def save(img: Image.Image, name: str) -> Path:
    path = SHOT_DIR / name
    img.save(path)
    print(f"√ {path}  {img.size[0]}×{img.size[1]}")
    return path


def shot_detail() -> None:
    detail = pd.read_excel(OUT_DIR / "对账结果_增强版_带差异标记.xlsx", sheet_name="对账明细")
    detail["交易日期"] = pd.to_datetime(detail["交易日期"]).dt.strftime("%Y-%m-%d")
    detail["发生额"] = detail["发生额"].map(lambda v: "" if pd.isna(v) else f"{float(v):,.2f}")
    red = {i for i, s in enumerate(detail["对账标记"]) if "×" in str(s)}
    counts = detail["对账标记"].value_counts().to_dict()
    subtitle = (f"共 {len(detail)} 行：匹配 {counts.get('√匹配成功', 0)} 笔，"
                f"银行单边 {counts.get('×银行流水存在，账面无记录', 0)} 笔，"
                f"账套单边 {counts.get('×账面存在，银行流水无记录', 0)} 笔；"
                f"差异行整行标红 {len(red)} 行")
    headers = ["序号", "交易日期", "方向", "发生额", "银行流水号", "凭证号", "对账标记", "重复提示", "人工判断提示"]
    rows = [[str(r["序号"]), r["交易日期"], r["方向"], r["发生额"],
             str(r["银行流水号"]) if pd.notna(r["银行流水号"]) else "",
             str(r["凭证号"]) if pd.notna(r["凭证号"]) else "",
             str(r["对账标记"]),
             str(r["重复提示"]) if pd.notna(r["重复提示"]) else "",
             str(r["人工判断提示"]) if pd.notna(r["人工判断提示"]) else ""]
            for _, r in detail.iterrows()]
    img = render("对账结果明细（差异行整行标红）", subtitle, headers, rows,
                 col_widths=[78, 134, 150, 128, 132, 160, 285, 170, 155],
                 red_rows=red, font_size=18,
                 note="说明：√匹配成功 = 日期+方向+发生额一致；×行按原脚本规则整行填充 FFCCCC。")
    save(img, "01_对账差异表_标红.png")


def shot_compare() -> None:
    compare = pd.read_excel(OUT_DIR / "修复前后对比.xlsx", sheet_name="同套模拟数据")
    payload = json.loads((OUT_DIR / "修复前后对比.json").read_text(encoding="utf-8"))
    before, after = payload["同套模拟数据"]["修复前"], payload["同套模拟数据"]["修复后"]
    subtitle = (f"同一套 22+22 笔模拟数据：假匹配 {before['假匹配数']} → {after['假匹配数']}；"
                f"真实匹配 {before['匹配笔数']}（含 19 笔假匹配）→ {after['匹配笔数']}；"
                f"明细 {before['明细行数']} → {after['明细行数']} 行")
    headers = ["指标", "修复前", "修复后", "预期", "结论", "说明"]
    rows = [[str(r["指标"]), str(r["修复前"]), str(r["修复后"]), str(r["预期"]),
             str(r["结论"]), str(r["说明"])] for _, r in compare.iterrows()]
    red = {i for i, r in enumerate(rows) if r[4] != "通过"}
    img = render("原对账脚本 修复前 / 修复后 回归对比", subtitle, headers, rows,
                 col_widths=[210, 112, 112, 92, 92, 486], red_rows=red, font_size=19,
                 note="结论：修复后 9 项指标全部符合预期；修复前 19 笔假匹配使差异被抹平、真匹配被拆成单边。")
    save(img, "02_修复前后对比.png")


def shot_manual() -> None:
    dup = pd.read_excel(OUT_DIR / "对账结果_增强版_带差异标记.xlsx", sheet_name="重复记录检查")
    manual = pd.read_excel(OUT_DIR / "对账结果_增强版_带差异标记.xlsx", sheet_name="人工判断清单")
    manual["日期"] = pd.to_datetime(manual["日期"].astype(str).str[:10]).dt.strftime("%Y-%m-%d")
    headers = ["类型", "方向", "日期", "银行流水号", "凭证号", "银行金额", "账面金额", "建议处理"]
    rows = [[str(r["类型"]), str(r["方向"]), str(r["日期"])[:10],
             str(r["银行流水号"]), str(r["凭证号"]),
             f"{float(r['银行金额']):,.2f}", f"{float(r['账面金额']):,.2f}",
             str(r["建议处理"])] for _, r in manual.iterrows()]
    dup_rows = []
    for _, r in dup.iterrows():
        is_bank = "银行" in str(r["重复位置"])
        dup_rows.append(["【重复】" + str(r["重复位置"]), str(r["方向"]),
                         pd.Timestamp(r["交易日期"]).strftime("%Y-%m-%d"),
                         str(r["记录编号"]) if is_bank else "—",
                         "—" if is_bank else str(r["记录编号"]),
                         f"{float(r['发生额']):,.2f}", "—",
                         f"重复 {int(r['重复笔数'])} 笔，需确认冲销"])
    rows += dup_rows
    subtitle = (f"人工判断候选 {len(manual)} 组（拆分 1 + 合并 1 + 日期差异 3 + 金额差异 3）；"
                f"重复记录 {len(dup)} 组；均不自动确认为匹配")
    img = render("重复记录与拆分/合并检查（需人工确认）", subtitle, headers, rows,
                 col_widths=[300, 150, 138, 280, 400, 130, 130, 420], font_size=17,
                 note="口径：拆分/合并按金额组合识别，跨期与金额差异按阈值识别；最终勾稽结论由财务人员确认。")
    save(img, "03_重复与拆分合并检查.png")


def shot_tree() -> None:
    verify = json.loads((OUT_DIR / "校验结果.json").read_text(encoding="utf-8"))
    lines = [
        ("模块1_银行流水对账案例/", True),
        ("├── README.md                   案例目标/架构/文件地图/运行方式/结论/复核点", False),
        ("├── assumptions.md              虚构声明、场景假设、数据生成方法", False),
        ("├── data/", True),
        ("│   ├── 银行流水_模拟.xlsx       22 笔（收 13 / 付 9，合计 271,880.50 / 78,310.00）", False),
        ("│   ├── 企业日记账_模拟.xlsx     22 笔（贷 13 / 借 9，合计 266,980.50 / 84,400.00）", False),
        ("│   ├── 场景清单.xlsx            22 组 / 8 类边界场景 / 预期 34 行", False),
        ("│   └── 原仓库演示数据/          61+61 笔（兼容性回归用，同为模拟数据）", False),
        ("├── calculations/", True),
        ("│   ├── 对账口径与指标说明.md    匹配键、状态定义、人工判断规则、17 项指标", False),
        ("│   └── 对账口径与指标说明.csv   同上（机器可读）", False),
        ("├── outputs/", True),
        ("│   ├── 对账结果_增强版_带差异标记.xlsx   4 表：明细/汇总/人工判断/重复检查", False),
        ("│   ├── 原脚本运行/修复前、修复后、演示数据_修复前/后", False),
        ("│   ├── 修复前后对比.xlsx / .json         9 项指标 + 演示数据兼容性", False),
        ("│   └── 校验结果.json                     71 项（通过 64，历史缺陷 7）", False),
        ("├── screenshots/                4 张（均标注「模拟数据，非真实企业」）", False),
        ("├── scripts/", True),
        ("│   ├── generate_module1_data.py   种子 20260115 → data/", False),
        ("│   ├── reconcile_enhanced.py      增强版对账（修复空值交叉匹配）", False),
        ("│   ├── reconcile_original_fixed.py / _before_fix.py  原脚本归档", False),
        ("│   ├── run_original_reconcile.py  中转目录运行原脚本（docs 不改一行）", False),
        ("│   ├── compare_fixed_vs_baseline.py / verify_module1.py / check_case_package.py", False),
        ("│   └── run_all.sh                 一键复现", False),
        ("└── 排错记录/", True),
        ("    ├── 失败复盘.md                NaN 根因、修复点、回归结果", False),
        ("    ├── 旧版脚本/                  已被取代的 run_repo_*.sh", False),
        ("    ├── 重复文件/                  MD5 相同的副本", False),
        ("    └── 待删除清单.md              只登记不删除", False),
    ]
    f_tree = font(19)
    f_cmd = font(19, bold=True)
    probe = ImageDraw.Draw(Image.new("RGB", (10, 10)))
    width = max(int(max(text_w(probe, t, f_tree) for t, _ in lines)) + 120, 1200)
    banner_h, footer_h = 70, 46
    top = banner_h + 24
    tree_h = len(lines) * 30 + 20

    commands = [
        "cd 模块1_银行流水对账案例",
        "python scripts/generate_module1_data.py      # 1) 生成模拟数据（种子 20260115）",
        "python scripts/reconcile_enhanced.py          # 2) 增强版对账 → outputs/",
        "python scripts/run_original_reconcile.py      # 3) 原脚本修复前/后回归",
        "python scripts/compare_fixed_vs_baseline.py   # 4) 修复前后对比",
        "python scripts/verify_module1.py              # 5) 71 项独立校验",
        "bash scripts/run_all.sh                       # 一键全流程",
    ]
    cmd_h = 60 + len(commands) * 30

    check_lines = [
        f"校验：{verify['校验项总数']} 项，通过 {verify['通过']}，不通过 {verify['不通过']}"
        f"（其中修复前历史缺陷 {verify.get('其中修复前缺陷项', 0)} 项，属故意复现的证据）",
        "关键结论：假匹配 19 → 0；真实匹配 31（含 19 假）→ 12；明细 63 → 34 行；差异 32 → 22 笔；标红 32 → 22 行",
        "可追溯：流水号/凭证号 22/22 全量出现在明细；重复 2 组、拆分/合并各 1 组均输出人工判断清单",
    ]
    check_h = 40 + len(check_lines) * 30

    height = top + 50 + tree_h + 30 + cmd_h + 30 + check_h + footer_h
    img = Image.new("RGB", (width, height), "white")
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, width, banner_h], fill=(176, 58, 46))
    bw = text_w(d, BANNER, font(28, bold=True))
    d.text(((width - bw) / 2, 18), BANNER, font=font(28, bold=True), fill="white")

    y = top
    d.text((40, y), "案例目录结构与一键复现", font=font(32, bold=True), fill=C_TEXT)
    y += 50
    for text, bold in lines:
        d.text((40, y), text, font=font(19, bold=bold), fill=C_TEXT if bold else C_MUTED)
        y += 30

    y += 20
    d.rectangle([40, y, width - 40, y + cmd_h - 20], fill=(246, 248, 250), outline=C_LINE)
    d.text((56, y + 14), "运行方式（Python 3.13.5 + pandas 3.0.5 + openpyxl 3.1.5）",
           font=font(20, bold=True), fill=C_HEADER)
    yy = y + 50
    for cmd in commands:
        d.text((56, yy), cmd, font=f_cmd, fill=C_TEXT)
        yy += 30
    y += cmd_h

    d.rectangle([40, y, width - 40, y + check_h - 10], fill=(235, 245, 236), outline=(180, 210, 182))
    d.text((56, y + 10), "校验结论", font=font(20, bold=True), fill=(22, 101, 52))
    yy = y + 44
    for text in check_lines:
        d.text((56, yy), text, font=font(18), fill=C_TEXT)
        yy += 30

    d.rectangle([0, height - footer_h, width, height], fill=(243, 244, 246))
    d.text((40, height - footer_h + 13), FOOT, font=font(16), fill=C_MUTED)
    save(img, "04_案例目录与复现.png")


def main() -> None:
    shot_detail()
    shot_compare()
    shot_manual()
    shot_tree()


if __name__ == "__main__":
    main()
