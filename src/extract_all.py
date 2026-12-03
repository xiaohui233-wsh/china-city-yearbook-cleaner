# -*- coding: utf-8 -*-
"""按输入清单遍历全部地级表，输出逐指标长表与指标字典。"""
from pathlib import Path
import argparse
import re
import sys

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from config.settings import CSV_COLUMNS, DEFAULT_INPUT, OUTPUT_DIR, TIDY_DIR, YEAR_OFFSET
from common import format_excel, parse_num, read_table, split_header, table_title


def read_inventory() -> pd.DataFrame:
    return pd.read_excel(OUTPUT_DIR / "输入文件清单.xlsx", sheet_name="输入清单")


def unit_from_text(text: str) -> str:
    m = re.search(r"单位:([^|]+)", text)
    return m.group(1).strip()[:40] if m else ""


def extract(input_dir: Path) -> pd.DataFrame:
    inv = read_inventory()
    pending = inv[inv["状态"] == "待提取"]
    TIDY_DIR.mkdir(parents=True, exist_ok=True)
    all_rows, dict_rows = [], []

    for _, item in pending.iterrows():
        path = input_dir / item["文件路径"]
        year = int(item["年份"])
        table_id, table_name = table_title(path)
        ctx = read_table(path)
        unit_raw = unit_from_text(ctx["table_text"])
        print(f"提取 {item['文件路径']}：{len(ctx['rows'])} 城 × {len(ctx['headers'])} 列")
        for city, values in ctx["rows"]:
            for header, raw in values.items():
                indicator, scope = split_header(header)
                if not indicator:
                    continue
                all_rows.append({
                    "yearbook_year": year,
                    "year": year + YEAR_OFFSET,
                    "table_id": table_id,
                    "table_name": table_name,
                    "sheet": "；".join(ctx["sheets"]),
                    "city_name_raw": city,
                    "city_name": city,
                    "scope": scope,
                    "indicator_raw": header,
                    "indicator": indicator,
                    "unit_raw": unit_raw,
                    "value_raw": "" if raw is None else str(raw),
                    "value_num": parse_num(raw),
                    "source_file": item["文件路径"],
                    "source_header": header,
                })

    long_df = pd.DataFrame(all_rows, columns=CSV_COLUMNS)
    for year, group in long_df.groupby("yearbook_year"):
        out = TIDY_DIR / f"年鉴数据_{year}.csv"
        group.to_csv(out, index=False, encoding="utf-8-sig")
        print(f"已输出 {out}：{len(group)} 行")

    if not long_df.empty:
        summary = long_df[long_df["value_num"].notna()].groupby(
            ["yearbook_year", "year", "table_id", "table_name", "indicator_raw", "indicator", "scope", "unit_raw"],
            dropna=False,
        ).agg(覆盖城市数=("city_name", "nunique"), 有效值数=("value_num", "count")).reset_index()
        dict_rows = summary.to_dict("records")
    dict_df = pd.DataFrame(dict_rows, columns=[
        "yearbook_year", "year", "table_id", "table_name", "indicator_raw", "indicator",
        "scope", "unit_raw", "覆盖城市数", "有效值数",
    ])
    out = OUTPUT_DIR / "指标字典.xlsx"
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        dict_df.to_excel(writer, sheet_name="指标字典", index=False)
    format_excel(out)
    print(f"已输出 {out}：{len(dict_df)} 个指标")
    return long_df


def main():
    parser = argparse.ArgumentParser(description="提取年鉴全部指标")
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT)
    args = parser.parse_args()
    extract(args.input.resolve())


if __name__ == "__main__":
    main()
