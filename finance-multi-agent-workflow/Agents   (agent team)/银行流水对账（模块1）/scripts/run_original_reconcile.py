# -*- coding: utf-8 -*-
"""模块1：用归档的原对账脚本（修复前 / 修复后）各跑一遍，产出可对比的两套结果。

原脚本以「当前工作目录」为基准读取 data/银行流水.xlsx、data/企业日记账.xlsx，
并写入 输出结果/。为了不改动原脚本一行代码，本脚本为每次运行创建独立的中转目录：

    outputs/原脚本运行/<运行名>/
        ├── 对账脚本_运行副本.py      （与 scripts/ 归档脚本 SHA256 一致）
        ├── data/银行流水.xlsx        （由本案例模拟数据复制并改名）
        ├── data/企业日记账.xlsx
        └── 对账结果_*.xlsx           （运行后从 输出结果/ 平铺到此处）

运行名：
    修复前、修复后               —— 22+22 笔本案例模拟数据
    演示数据_修复前、演示数据_修复后 —— 仓库原有 61+61 笔演示数据（同为模拟数据）

输出：上述 4 个目录，供 compare_fixed_vs_baseline.py 与 verify_module1.py 读取。
"""
from __future__ import annotations

import shutil
import subprocess
import sys
from pathlib import Path

CASE_DIR = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = Path(__file__).resolve().parent
DATA_DIR = CASE_DIR / "data"
RUN_DIR = CASE_DIR / "outputs" / "原脚本运行"

SIMULATED = {
    "银行流水": DATA_DIR / "银行流水_模拟.xlsx",
    "企业日记账": DATA_DIR / "企业日记账_模拟.xlsx",
}
DEMO = {
    "银行流水": DATA_DIR / "原仓库演示数据" / "银行流水.xlsx",
    "企业日记账": DATA_DIR / "原仓库演示数据" / "企业日记账.xlsx",
}

CASES = [
    ("修复前", SCRIPTS_DIR / "reconcile_original_before_fix.py", SIMULATED),
    ("修复后", SCRIPTS_DIR / "reconcile_original_fixed.py", SIMULATED),
    ("演示数据_修复前", SCRIPTS_DIR / "reconcile_original_before_fix.py", DEMO),
    ("演示数据_修复后", SCRIPTS_DIR / "reconcile_original_fixed.py", DEMO),
]


def run_one(name: str, script: Path, inputs: dict[str, Path]) -> None:
    work = RUN_DIR / name
    if work.exists():
        shutil.rmtree(work)
    (work / "data").mkdir(parents=True)

    run_script = work / "对账脚本_运行副本.py"
    shutil.copy2(script, run_script)
    for target_name, source in inputs.items():
        shutil.copy2(source, work / "data" / f"{target_name}.xlsx")

    completed = subprocess.run([sys.executable, run_script.name], cwd=work,
                               capture_output=True, text=True)
    if completed.returncode != 0:
        print(completed.stdout)
        print(completed.stderr, file=sys.stderr)
        raise SystemExit(f"{name} 运行失败，退出码 {completed.returncode}")

    out = work / "输出结果"
    if not out.exists():
        raise SystemExit(f"{name} 未生成 输出结果/ 目录")
    for item in out.iterdir():
        shutil.move(str(item), work / item.name)
    out.rmdir()

    print(f"√ {name}：{', '.join(p.name for p in work.glob('*.xlsx'))}")


def main() -> None:
    RUN_DIR.mkdir(parents=True, exist_ok=True)
    for name, script, inputs in CASES:
        missing = [str(p) for p in inputs.values() if not p.exists()]
        if missing:
            raise SystemExit(f"缺少输入数据：{missing}")
        run_one(name, script, inputs)
    print(f"全部完成，产物目录：{RUN_DIR}")


if __name__ == "__main__":
    main()
