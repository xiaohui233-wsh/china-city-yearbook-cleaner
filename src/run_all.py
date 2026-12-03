# -*- coding: utf-8 -*-
"""数据整理总入口：发现 → 提取 → 拼宽表 → 检查。"""
import argparse
import subprocess
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")
HERE = Path(__file__).resolve().parent
ROOT = HERE.parent


def main():
    parser = argparse.ArgumentParser(description="城市统计年鉴数据整理")
    parser.add_argument("--input", type=Path, default=ROOT / "data" / "raw", help="年鉴 Excel 所在目录")
    parser.add_argument("--years", default="", help="只处理指定版次年，逗号分隔，如 2011,2023")
    parser.add_argument("--limit", type=int, default=None, help="最多处理多少张表，用于小样本试跑")
    parser.add_argument("--skip-check", action="store_true", help="跳过检查报告")
    args = parser.parse_args()
    input_dir = args.input if args.input.is_absolute() else ROOT / args.input
    if not input_dir.is_dir():
        parser.error(f"输入目录不存在：{input_dir}")

    steps = [
        ("discover.py", ["--input", str(input_dir), "--years", args.years]
         + (["--limit", str(args.limit)] if args.limit is not None else [])),
        ("extract_all.py", ["--input", str(input_dir)]),
        ("build_wide.py", ["--input", str(input_dir)]),
    ]
    if not args.skip_check:
        steps.append(("check_all.py", []))
    for script, extra in steps:
        print(f"\n===== {script} =====", flush=True)
        subprocess.run([sys.executable, str(HERE / script)] + extra, check=True, cwd=HERE)
    print("\n数据整理完成，产物在 output/")


if __name__ == "__main__":
    main()
