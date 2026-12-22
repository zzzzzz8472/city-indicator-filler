#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""一键复现: 抓取外部年鉴数据 -> 填充工作簿。"""
import argparse
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--workbook", required=True, help="原始 豆包.xlsx 路径")
    ap.add_argument("--output", required=True, help="输出 xlsx 路径")
    ap.add_argument("--skip-fetch", action="store_true", help="跳过抓取，直接使用已有 external_values.csv")
    args = ap.parse_args()
    ext = HERE.parent / "data" / "external" / "external_values.csv"
    if not args.skip_fetch:
        subprocess.run([sys.executable, str(HERE / "fetch_external.py"), "--workbook", args.workbook], check=True)
    subprocess.run([sys.executable, str(HERE / "build_workbook.py"), "--source", args.workbook,
                    "--external", str(ext), "--output", args.output], check=True)


if __name__ == "__main__":
    main()
