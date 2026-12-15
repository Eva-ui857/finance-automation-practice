#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""模块 5 案例核对脚本（12 页 + 四要素 + 数据文件/字段 + T 编号）。

用法：
    python scripts/verify_ppt.py

依赖：openpyxl（读取数字溯源表）。
输出：outputs/核对结果.json；终端打印 PASS/FAIL。
"""

from __future__ import annotations

import csv
import json
import re
import sys
from datetime import datetime, timezone
from pathlib import Path

try:
    import openpyxl
except ImportError:  # pragma: no cover
    print("缺少 openpyxl：请先执行 pip install openpyxl", file=sys.stderr)
    sys.exit(2)

ROOT = Path(__file__).resolve().parents[1]
PPT = ROOT / "outputs" / "PPT内容文稿_模块5.md"
TRACE = ROOT / "data" / "module3_outputs" / "数字溯源表.xlsx"
MAP = ROOT / "calculations" / "页面数据映射.csv"
RESULT = ROOT / "outputs" / "核对结果.json"


def headers(path: Path) -> list[str]:
    with open(path, encoding="utf-8-sig") as f:
        return next(csv.reader(f))


def main() -> int:
    text = PPT.read_text(encoding="utf-8")
    parts = re.split(r"^## 第 (\d+) 页", text, flags=re.M)
    pages = []
    for i in range(1, len(parts), 2):
        pages.append({"page": int(parts[i]), "body": parts[i + 1]})

    trace_ids = {r[0] for r in openpyxl.load_workbook(TRACE, data_only=True)["数字溯源"].iter_rows(min_row=2, values_only=True) if r[0]}
    page_results = []
    missing_elements = []
    missing_files = []
    field_issues = []
    for p in pages:
        b = p["body"]
        has_core = "**核心要点**" in b
        has_chart = "**图表建议**" in b
        has_notes = "**汇报备注**" in b
        if not (has_core and has_chart and has_notes):
            missing_elements.append({"page": p["page"], "核心要点": has_core, "图表建议": has_chart, "汇报备注": has_notes})
        files = sorted(set(re.findall(r"data/module3_data/[0-9]{2}_[^\s`，；、]+\.csv", b)))
        for f in files:
            if not (ROOT / f).exists():
                missing_files.append({"page": p["page"], "file": f})
        m = re.search(r"\*\*图表建议\*\*(.*?)(\*\*汇报备注\*\*|$)", b, re.S)
        chart = m.group(1) if m else ""
        toks = [t.strip() for t in re.findall(r"`([^`]+)`", chart)]
        field_toks = [t for t in toks if not t.startswith("data/") and "=" not in t and "/" not in t and not t.startswith("T") and len(t) <= 40]
        all_headers = set()
        for f in files:
            all_headers.update(headers(ROOT / f))
        for t in field_toks:
            if all_headers and t not in all_headers:
                field_issues.append({"page": p["page"], "token": t, "files": files})
        page_results.append({"page": p["page"], "核心要点": has_core, "图表建议": has_chart, "汇报备注": has_notes,
                             "data_files": files, "field_tokens": field_toks})

    # 页面数据映射 CSV
    with open(MAP, encoding="utf-8-sig") as f:
        map_rows = list(csv.DictReader(f))
    map_pages = sorted(int(r["页码"]) for r in map_rows)
    map_ok = map_pages == list(range(1, 13))

    t_ids = re.findall(r"T\d{4}", text)
    missing_t = sorted({t for t in t_ids if t not in trace_ids})
    q4_ok = "2025Q4 期末单季口径" in text
    full_year_absent = ("32.35" not in text) and ("60.70" not in text)
    policy_ok = all(x in text for x in ["-2.72", "-3.53", "0.81"])
    pages_ok = [p["page"] for p in pages] == list(range(1, 13))

    status = "PASS" if (pages_ok and not missing_elements and not missing_files and not field_issues and not missing_t and map_ok and q4_ok and full_year_absent and policy_ok) else "FAIL"
    result = {
        "status": status,
        "generated_at": datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds"),
        "pages": {"count": len(pages), "numbers": [p["page"] for p in pages], "all_1_to_12": pages_ok,
                  "items": page_results, "missing_elements": missing_elements,
                  "missing_files": missing_files, "field_issues": field_issues},
        "mapping": {"path": str(MAP.relative_to(ROOT)), "rows": len(map_rows), "pages": map_pages, "all_1_to_12": map_ok},
        "trace": {"t_ids_total": len(t_ids), "t_ids_unique": len(set(t_ids)), "missing_t_ids": missing_t},
        "caliber": {"q4_customer_present": q4_ok, "full_year_absent": full_year_absent, "policy_bridge_tokens_present": policy_ok},
    }
    RESULT.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

    print("=" * 64)
    print("模块 5 PPT 内容文稿核对")
    print("=" * 64)
    print(f"页数：{len(pages)}（{pages_ok}）；页码：{[p['page'] for p in pages]}")
    print(f"四要素缺失：{len(missing_elements)}")
    print(f"数据文件缺失：{len(missing_files)}")
    print(f"字段不匹配：{len(field_issues)}")
    print(f"映射表：{len(map_rows)} 行；页码 1–12：{map_ok}")
    print(f"T 编号：{len(t_ids)} 个（唯一 {len(set(t_ids))}），缺失 {len(missing_t)}")
    print(f"客户 Q4 口径：{'存在' if q4_ok else '缺失'}；全年加权数值：{'未出现' if full_year_absent else '出现'}")
    print(f"政策桥 -2.72/-3.53/0.81：{'存在' if policy_ok else '缺失'}")
    print(f"总体：{status}")
    print(f"结果文件：{RESULT.relative_to(ROOT)}")
    if status != "PASS":
        for x in missing_elements:
            print("  四要素缺失：", x)
        for x in missing_files:
            print("  文件缺失：", x)
        for x in field_issues:
            print("  字段不匹配：", x)
        if missing_t:
            print("  缺失 T：", ", ".join(missing_t))
    return 0 if status == "PASS" else 1


if __name__ == "__main__":
    raise SystemExit(main())
