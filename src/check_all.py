# -*- coding: utf-8 -*-
"""汇总输入、提取、宽表构建中的检查信息，输出统一检查报告。"""
from pathlib import Path
import sys

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from config.settings import OUTPUT_DIR, TIDY_DIR, YOY_HIGH, YOY_LOW
from common import format_excel


def check() -> None:
    inventory = pd.read_excel(OUTPUT_DIR / "输入文件清单.xlsx", sheet_name="输入清单")
    long_files = sorted(TIDY_DIR.glob("年鉴数据_*.csv"))
    frames = [pd.read_csv(f, dtype={"value_raw": str}, keep_default_na=False) for f in long_files]
    long_df = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
    long_df["value_num"] = pd.to_numeric(long_df["value_num"], errors="coerce")

    city_rows = []
    for _, item in inventory.iterrows():
        sub = long_df[long_df["source_file"] == item["文件路径"]] if not long_df.empty else long_df
        city_rows.append({
            "文件": item["文件路径"], "年份": item["年份"], "状态": item["状态"],
            "城市数": sub["city_name"].nunique() if len(sub) else 0,
            "指标列数": sub["indicator_raw"].nunique() if len(sub) else 0,
            "有效值数": int(sub["value_num"].notna().sum()) if len(sub) else 0,
            "重复城市": "；".join(sub[sub["city_name"].duplicated()]["city_name"].unique()) if len(sub) else "",
        })

    missing = []
    if len(long_df):
        grouped = long_df.groupby(["year", "table_name", "indicator", "scope"], dropna=False)
        for key, g in grouped:
            missing.append({
                "年": key[0], "表名": key[1], "指标": key[2], "口径": key[3],
                "记录数": len(g), "有效值数": int(g["value_num"].notna().sum()),
                "缺失数": int(g["value_num"].isna().sum()),
                "缺失率": g["value_num"].isna().mean(),
            })
    missing_df = pd.DataFrame(missing, columns=["年", "表名", "指标", "口径", "记录数", "有效值数", "缺失数", "缺失率"])

    anomalies = []
    if len(long_df):
        series = long_df[long_df["value_num"].notna()].sort_values(["city_name", "indicator", "scope", "year"])
        for key, g in series.groupby(["city_name", "indicator", "scope"], dropna=False):
            prev = None
            for _, row in g.iterrows():
                value = row["value_num"]
                if prev is not None and prev["value"] != 0:
                    ratio = value / prev["value"]
                    if ratio < YOY_LOW or ratio > YOY_HIGH:
                        anomalies.append({
                            "城市": key[0], "指标": key[1], "口径": key[2], "年": int(row["year"]),
                            "本年值": value, "上年值": prev["value"], "同比倍数": ratio,
                            "提示": "同比跳变，需核对原表或单位",
                        })
                prev = {"value": value}
    anomaly_df = pd.DataFrame(anomalies, columns=["城市", "指标", "口径", "年", "本年值", "上年值", "同比倍数", "提示"])

    log_path = OUTPUT_DIR / "宽表构建日志.csv"
    log_df = pd.read_csv(log_path, dtype=str, keep_default_na=False) if log_path.exists() else pd.DataFrame()

    out = OUTPUT_DIR / "检查报告.xlsx"
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        pd.DataFrame(city_rows).to_excel(writer, sheet_name="城市匹配", index=False)
        missing_df.to_excel(writer, sheet_name="缺失统计", index=False)
        anomaly_df.to_excel(writer, sheet_name="异常提示", index=False)
        log_df.to_excel(writer, sheet_name="宽表构建日志", index=False)
        inventory.to_excel(writer, sheet_name="输入清单", index=False)
    format_excel(out)
    print(f"已输出 {out}：城市匹配 {len(city_rows)} 行，缺失统计 {len(missing_df)} 行，异常 {len(anomaly_df)} 条")


def main():
    check()


if __name__ == "__main__":
    main()
