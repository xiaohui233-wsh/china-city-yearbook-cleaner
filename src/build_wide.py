# -*- coding: utf-8 -*-
"""按“地区编号 + 年”把长表拼成不平衡面板宽表，口径不同的指标分列。"""
from pathlib import Path
import argparse
import csv
import sys

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from config.settings import (
    CONFIG_DIR, DEFAULT_INPUT, INDICATOR_ALIAS_FILE, OUTPUT_DIR, REGION_CODE_FILE, TIDY_DIR,
)
from common import format_excel


def read_mapping(path: Path):
    with path.open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def load_config():
    name_to_code, conflicts = {}, []
    for row in read_mapping(REGION_CODE_FILE):
        name, code = row["地区名称"].strip(), row["地区编号"].strip()
        if name in name_to_code and name_to_code[name] != code:
            conflicts.append((name, name_to_code[name], code))
        else:
            name_to_code[name] = code
    table_alias, indicator_alias = {}, {}
    for row in read_mapping(INDICATOR_ALIAS_FILE):
        target = table_alias if row["类型"].strip() == "表名" else indicator_alias
        target[row["原始值"].strip()] = row["标准值"].strip()
    return name_to_code, conflicts, table_alias, indicator_alias


def build() -> pd.DataFrame:
    name_to_code, conflicts, table_alias, indicator_alias = load_config()
    logs = [{"类型": "编号冲突", "地区": n, "年份": "", "内容": f"同时映射到 {c1} 与 {c2}"}
            for n, c1, c2 in conflicts]

    long_files = sorted(TIDY_DIR.glob("年鉴数据_*.csv"))
    if not long_files:
        raise FileNotFoundError(f"未找到长表：{TIDY_DIR / '年鉴数据_*.csv'}")
    long_df = pd.concat([pd.read_csv(f, dtype=str, keep_default_na=False) for f in long_files], ignore_index=True)
    long_df["value_num"] = pd.to_numeric(long_df["value_num"], errors="coerce")

    rows, meta = {}, {}
    unmapped = set()
    for _, item in long_df.iterrows():
        city = item["city_name"]
        code = name_to_code.get(city)
        if not code:
            unmapped.add(city)
            continue
        table = table_alias.get(item["table_name"], item["table_name"])
        indicator = indicator_alias.get(item["indicator"], item["indicator"])
        scope = item["scope"] or "未标注"
        column = f"{table}_{indicator}_{scope}"
        key = (code, int(item["year"]))
        row = rows.setdefault(key, {"地区编号": code, "年": key[1]})
        value = item["value_num"] if pd.notna(item["value_num"]) else item["value_raw"]
        if column in row and str(row[column]) != str(value) and str(value) != "":
            logs.append({"类型": "同键冲突", "地区": city, "年份": key[1], "内容": f"{column} 出现不同值，保留首条"})
            continue
        if column not in row:
            row[column] = value
        info = meta.setdefault(column, {
            "列名": column, "标准表名": table, "标准指标": indicator, "口径": scope,
            "原始表头示例": item["indicator_raw"], "单位": item["unit_raw"],
            "首次年份": key[1], "地区": set(),
        })
        info["地区"].add(code)
        info["首次年份"] = min(info["首次年份"], key[1])

    logs.extend({"类型": "未映射城市", "地区": city, "年份": "", "内容": "地区编号表中无此名称，宽表未纳入"}
                for city in sorted(unmapped))
    log_df = pd.DataFrame(logs, columns=["类型", "地区", "年份", "内容"])
    log_df.to_csv(OUTPUT_DIR / "宽表构建日志.csv", index=False, encoding="utf-8-sig")

    wide = pd.DataFrame(sorted(rows.values(), key=lambda r: (r["地区编号"], r["年"])))
    columns = ["地区编号", "年"] + sorted(c for c in wide.columns if c not in ("地区编号", "年"))
    wide = wide[columns]
    out = OUTPUT_DIR / "地区年_宽表.csv"
    wide.to_csv(out, index=False, encoding="utf-8-sig")
    print(f"已输出 {out}：{len(wide)} 行 × {wide.shape[1]} 列")

    dict_rows = []
    for info in sorted(meta.values(), key=lambda x: x["列名"]):
        item = dict(info)
        item["覆盖地区数"] = len(item.pop("地区"))
        dict_rows.append(item)
    dict_df = pd.DataFrame(dict_rows, columns=[
        "列名", "标准表名", "标准指标", "口径", "原始表头示例", "单位", "首次年份", "覆盖地区数",
    ])
    out = OUTPUT_DIR / "宽表数据字典.xlsx"
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        dict_df.to_excel(writer, sheet_name="数据字典", index=False)
    format_excel(out)
    print(f"已输出 {out}：{len(dict_df)} 列；未映射城市 {len(unmapped)} 个，冲突/异常 {len(logs)} 条")
    return wide


def main():
    parser = argparse.ArgumentParser(description="生成地区年宽表")
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT)
    args = parser.parse_args()
    build()


if __name__ == "__main__":
    main()
