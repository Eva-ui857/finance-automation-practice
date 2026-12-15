# -*- coding: utf-8 -*-
"""生成最终脱敏截图：xlsx/md → PDF（LibreOffice）→ PNG（pdftoppm）→ 加模拟数据水印。"""
from __future__ import annotations

import re
import shutil
import subprocess
import tempfile
import time
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

CASE = Path(__file__).resolve().parents[1] / "examples" / "模块3模拟案例"
SHOT = CASE / "screenshots"
TMP = Path(tempfile.mkdtemp(prefix="shot_"))
BANNER = "模拟数据，非真实企业 ｜ 模块3 财务报表与经营分析（虚构案例）"
FOOT = ("来源：examples/模块3模拟案例 ｜ 生成方式：脚本 + 随机种子 20250601 ｜ "
        "仅用于财务分析流程验证，不代表任何真实公司")
FONT_CANDIDATES = [
    "/usr/share/fonts/opentype/noto/NotoSerifCJK-Bold.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc",
]


def font(size: int) -> ImageFont.FreeTypeFont:
    for p in FONT_CANDIDATES:
        if Path(p).exists():
            try:
                return ImageFont.truetype(p, size, index=0)
            except OSError:
                continue
    raise RuntimeError("未找到中文字体")


def to_pdf(src: Path) -> Path:
    """LibreOffice 转 PDF（重试 3 次，避免 soffice 单实例锁导致的静默失败）。"""
    out = TMP / (src.stem + ".pdf")
    for i in range(3):
        if out.exists():
            out.unlink()
        subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(TMP), str(src)],
                       capture_output=True)
        time.sleep(1.0)
        if out.exists() and out.stat().st_size > 5000:
            return out
    raise RuntimeError(f"PDF 转换失败（已重试 3 次）：{src}")


def _norm(t: str) -> str:
    return re.sub(r"\s+", "", t)


def page_of(pdf: Path, keyword: str) -> int:
    n = int(subprocess.run(["pdfinfo", str(pdf)], capture_output=True, text=True).stdout
            .split("Pages:")[1].split()[0])
    for i in range(1, n + 1):
        txt = subprocess.run(["pdftotext", "-f", str(i), "-l", str(i), str(pdf), "-"],
                             capture_output=True, text=True).stdout
        if _norm(keyword) in _norm(txt):
            return i
    raise RuntimeError(f"未在 {pdf.name} 中找到关键字：{keyword}")


def render(pdf: Path, page: int, out: Path, dpi: int = 130) -> Path:
    prefix = TMP / f"p_{out.stem}"
    subprocess.run(["pdftoppm", "-png", "-r", str(dpi), "-f", str(page), "-l", str(page),
                    str(pdf), str(prefix)], check=True, capture_output=True)
    png = next(prefix.parent.glob(prefix.name + "*.png"))
    shutil.move(str(png), out)
    return out


def autotrim(png: Path) -> Path:
    """裁掉四周多余白边（保留 24px 内边距），避免截图大面积空白。"""
    im = Image.open(png).convert("RGB")
    g = im.convert("L").point(lambda v: 255 if v < 246 else 0)
    box = g.getbbox()
    if not box:
        return png
    l, t, r, b = box
    pad = 24
    im.crop((max(0, l - pad), max(0, t - pad),
             min(im.width, r + pad), min(im.height, b + pad))).save(png)
    return png


def stamp(png: Path) -> None:
    im = Image.open(png).convert("RGB")
    w, h = im.size
    top, bottom = 66, 46
    canvas = Image.new("RGB", (w, h + top + bottom), "white")
    canvas.paste(im, (0, top))
    d = ImageDraw.Draw(canvas)
    d.rectangle([0, 0, w, top], fill=(176, 58, 46))
    fb, fs_size = font(30), 19
    fs = font(fs_size)
    while d.textlength(FOOT, font=fs) > w - 36 and fs_size > 11:
        fs_size -= 1
        fs = font(fs_size)
    tw = d.textlength(BANNER, font=fb)
    d.text(((w - tw) / 2, (top - 30) / 2 - 2), BANNER, font=fb, fill="white")
    d.rectangle([0, h + top, w, h + top + bottom], fill=(243, 244, 246))
    d.text((18, h + top + 12), FOOT, font=fs, fill=(90, 96, 104))
    d.rectangle([0, 0, w - 1, h + top + bottom - 1], outline=(200, 200, 200))
    canvas.save(png)


def html(title: str, body: str) -> Path:
    p = TMP / f"{title}.html"
    p.write_text(
        "<html><head><meta charset='utf-8'></head><body style='font-family:Noto Serif CJK SC;'>"
        f"{body}</body></html>", encoding="utf-8")
    return p


def tree_html() -> str:
    lines = """examples/模块3模拟案例/
├── README.md                    架构说明 / 文件地图 / 结论 / 复核点
├── assumptions.md               虚构声明 / 模拟方法 / 关键假设
├── requirements.txt             pandas 3.0.5 · numpy 2.5.3 · openpyxl 3.1.5
├── run_all.sh                   一键复现（5 步）
├── data/                        01-13 CSV（12 期三表 + G1-G9 辅助表）
├── calculations/                指标计算说明.md / .csv（35 条）
├── outputs/                     结构化分析结果.md/.xlsx
│                                数字溯源表.xlsx（986 行 / 覆盖 100%）
│                                数据缺口清单.md/.csv
│                                测试记录.md · 验证报告.md · 一致性检查.md
├── report/                      README_待补充.md（模块4-5 v2 待补）
├── screenshots/                 最终脱敏截图（本组）
├── scripts/                     生成 / 分析 / 校验 / 构建 / 检查
│                                generate_mock_data.py（种子 20250601）
│                                analyze_fs.py · verify_analysis.py
│                                build_case_package.py · check_case_package.py
└── 排错记录/
    ├── 失败复盘.md              6 类失败 + 7 条团队规则
    ├── _待删除清单.md           D1-D3（未删除，待确认）
    ├── 中间迭代/                旧版 data_mock · output · 测试记录 · 脚本
    ├── 废弃版本/                旧分析包（8 CSV 口径，已被取代）
    ├── 重复文件/                与 outputs/ 正本 MD5 相同
    └── _待删除/                 临时运行日志"""
    esc = lines.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return ("<h2 style='color:#1f3a5f;'>最终目录结构（最终 / 中间 / 废弃 严格分离）</h2>"
            f"<pre style='font-family:Noto Serif CJK SC; font-size:11pt; line-height:1.35;'>{esc}</pre>")


def arch_html() -> str:
    cell = "border:1px solid #1f3a5f; padding:8px 10px; font-size:11pt;"
    head = "border:1px solid #1f3a5f; padding:8px 10px; font-size:11pt; background:#1f3a5f; color:#ffffff;"
    return f"""
<h2 style='color:#1f3a5f;'>案例架构：用户 → 团队助理 → 分析师 / 数据工程师 / 报告 Agent</h2>
<table cellspacing='0' cellpadding='0' style='border-collapse:collapse;'>
<tr><td style='{head}' width='30%'>角色</td><td style='{head}' width='38%'>职责</td><td style='{head}'>产物</td></tr>
<tr><td style='{cell}'>用户（张总 / 业务负责人）</td><td style='{cell}'>提出业务问题、确认预警阈值与风险偏好、审核结论</td><td style='{cell}'>审批意见</td></tr>
<tr><td style='{cell}'>团队助理 / 协调 Agent</td><td style='{cell}'>任务拆解、跨角色协调、汇总交付</td><td style='{cell}'>任务单、交付确认</td></tr>
<tr><td style='{cell}'>财务数据工程师</td><td style='{cell}'>模拟数据生成、13 张表、指标计算、勾稽校验</td><td style='{cell}'>data/、outputs/验证报告.md</td></tr>
<tr><td style='{cell}'>财务分析师</td><td style='{cell}'>静态指标、跨期趋势、预算差异、同业对比、风险与结论</td><td style='{cell}'>结构化分析结果、数据缺口清单</td></tr>
<tr><td style='{cell}'>报告与 PPT 内容 Agent</td><td style='{cell}'>正式报告与汇报稿（模块 4-5 v2）</td><td style='{cell}'>report/、ppt/（待补）</td></tr>
</table>
<p style='font-size:11pt;'>关键约束：Agent 之间<b>不通过聊天摘要传递数字</b>，一律通过文件传递；
报告数字必须命中 <b>outputs/数字溯源表.xlsx</b>（覆盖率 100%，白名单外 0 个）。</p>
<table cellspacing='0' cellpadding='0' style='border-collapse:collapse;'>
<tr><td style='{head}' colspan='2'>文件底座（唯一数据源）</td></tr>
<tr><td style='{cell}' width='34%'>data/01-13</td><td style='{cell}'>12 期三表联动勾稽 + G1-G9 辅助表（模拟）</td></tr>
<tr><td style='{cell}'>calculations/</td><td style='{cell}'>35 条指标口径：公式 / 输入字段 / 来源表 / 输出位置</td></tr>
<tr><td style='{cell}'>outputs/</td><td style='{cell}'>分析结果 md/xlsx、数字溯源表、缺口清单、测试记录、验证报告</td></tr>
</table>
<p style='font-size:10pt; color:#5a6068;'>校验状态：分析 33/33 通过 · 数据包一致性 20/20 通过 ·
随机种子 20250601 · 重跑 CSV 哈希一致</p>
"""


def main() -> None:
    SHOT.mkdir(parents=True, exist_ok=True)
    jobs = [
        ("01_分析结果_核心指标表.png", CASE / "outputs" / "结构化分析结果.xlsx", "核心指标表"),
        ("02_数字溯源表_覆盖率100.png", CASE / "outputs" / "数字溯源表.xlsx", "数字ID"),
        ("03_风险清单_20项.png", CASE / "outputs" / "结构化分析结果.xlsx", "风险清单（共 20 项"),
        ("04_文件结构_最终目录.png", html("文件结构", tree_html()), "examples/模块3模拟案例"),
        ("05_README_架构说明.png", html("架构说明", arch_html()), "案例架构"),
    ]
    for name, src, kw in jobs:
        pdf = to_pdf(src)
        page = page_of(pdf, kw)
        out = SHOT / name
        render(pdf, page, out)
        autotrim(out)
        stamp(out)
        print(f"[OK] {name}  ← {src.name} 第 {page} 页")


if __name__ == "__main__":
    main()
