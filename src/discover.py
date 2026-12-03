# -*- coding: utf-8 -*-
"""递归扫描指定输入目录，识别年份与地级表，输出可追溯的输入清单。"""
from pathlib import Path
import argparse
import csv
import re
import sys

import pandas as pd
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from config.settings import (
    DEFAULT_INPUT, OUTPUT_DIR, YEAR_MAP_FILE, YEAR_OFFSET,
)
from common import is_city_name, norm_city, norm_text, table_title, format_excel


def read_year_map() -> list:
    if not YEAR_MAP_FILE.exists():
        return []
    with YEAR_MAP_FILE.open(encoding="utf-8-sig", newline="") as f:
        return [(row["关键词"].strip(), int(row["年份"])) for row in csv.DictReader(f)
                if row.get("关键词") and row.get("年份")]


def guess_year(path: Path, input_dir: Path, year_map: list):
    """优先用人工映射，再从路径中由近及远提取 20xx 年份。"""
    rel = path.relative_to(input_dir).as_posix()
    for keyword, year in year_map:
        if keyword in rel:
            return year, "配置映射"
    parts = list(path.parts)[::-1]
    for part in parts:
        years = re.findall(r"20\d{2}", part)
        if years:
            return int(years[-1]), "路径识别"
    return None, "未识别年份"


def looks_like_city_table(path: Path) -> bool:
    """按表内特征判断是否地级城市表，兼容不规范文件名。"""
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        header = False
        city = False
        for r, row in enumerate(ws.iter_rows(min_row=1, max_row=60, max_col=3, values_only=True), 1):
            first = norm_text(row[0]) if row else ""
            if first == "城市":
                header = True
            if header and is_city_name(norm_city(row[0])):
                city = True
                break
        wb.close()
        return header and city
    except Exception:
        return False


def discover(input_dir: Path, years=None, limit=None) -> pd.DataFrame:
    year_map = read_year_map()
    rows = []
    for path in sorted(input_dir.rglob("*.xlsx")):
        if path.name.startswith("~$"):
            continue
        rel = path.relative_to(input_dir).as_posix()
        year, how = guess_year(path, input_dir, year_map)
        table_id, table_name = table_title(path)
        is_city_table = "地级" in rel or looks_like_city_table(path)
        status = "待提取" if year is not None and is_city_table else "跳过"
        reason = "未识别年份" if year is None else ("非地级城市表" if not is_city_table else "")
        rows.append({
            "文件路径": rel,
            "年份": year,
            "数据年": year + YEAR_OFFSET if year is not None else None,
            "表号": table_id,
            "表名": table_name,
            "年份来源": how,
            "是否地级表": is_city_table,
            "状态": status,
            "跳过原因": reason,
        })

    if not rows:
        raise FileNotFoundError(f"输入目录下未找到 xlsx：{input_dir}")

    df = pd.DataFrame(rows, columns=[
        "文件路径", "年份", "数据年", "表号", "表名", "年份来源", "是否地级表", "状态", "跳过原因",
    ])
    if years:
        df.loc[~df["年份"].isin(years), "状态"] = "跳过"
        df.loc[~df["年份"].isin(years), "跳过原因"] = "年份不在本次范围"
    if limit is not None:
        keep = df.index[df["状态"] == "待提取"][:limit]
        df.loc[~df.index.isin(keep) & (df["状态"] == "待提取"), "状态"] = "跳过"
        df.loc[df["状态"] == "跳过", "跳过原因"] = df.loc[df["状态"] == "跳过", "跳过原因"].replace("", "超出本次表数上限")

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    out = OUTPUT_DIR / "输入文件清单.xlsx"
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="输入清单", index=False)
    format_excel(out)
    print(f"扫描 xlsx {len(df)} 个，待提取 {int((df['状态'] == '待提取').sum())} 个，清单：{out}")
    return df


def main():
    parser = argparse.ArgumentParser(description="发现年鉴输入文件并识别年份")
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT)
    parser.add_argument("--years", default="", help="逗号分隔的版次年，如 2011,2023")
    parser.add_argument("--limit", type=int, default=None)
    args = parser.parse_args()
    years = [int(y) for y in args.years.split(",") if y.strip()]
    discover(args.input.resolve(), years or None, args.limit)


if __name__ == "__main__":
    main()
