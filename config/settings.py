# -*- coding: utf-8 -*-
"""项目配置：路径、城市名修正、识别规则与检查阈值。"""
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_INPUT = ROOT / "data" / "raw"
OUTPUT_DIR = ROOT / "output"
TIDY_DIR = OUTPUT_DIR / "tidy"
CONFIG_DIR = ROOT / "config"

YEAR_MAP_FILE = CONFIG_DIR / "year_map.csv"
REGION_CODE_FILE = CONFIG_DIR / "region_code.csv"
INDICATOR_ALIAS_FILE = CONFIG_DIR / "indicator_alias.csv"

# 年鉴第 y 版收录 y-1 年数据；宽表中的 year 为数据年，yearbook_year 为版次年
YEAR_OFFSET = -1

PROV = {
    "北京", "天津", "河北", "山西", "内蒙古", "辽宁", "吉林", "黑龙江", "上海", "江苏", "浙江", "安徽",
    "福建", "江西", "山东", "河南", "湖北", "湖南", "广东", "广西", "海南", "重庆", "四川", "贵州",
    "云南", "西藏", "陕西", "甘肃", "青海", "宁夏", "新疆",
}

# 年鉴 OCR 乱码/旧名 → 标准名（沿用源项目人工核对结论）
FIX = {
    "兰州": "兰州市", "上饶市.": "上饶市", "思茅市": "普洱市", "襄樊市": "襄阳市", "潭州市": "漳州市",
    "召_市": "邵阳市", "固竭市": "固原市", "楼坊市": "潍坊市", "抚顾市": "抚顺市", "掄林市": "榆林市",
    "虫进古贝港市": "贵港市", "秦％岛市": "秦皇岛市", "折州市": "忻州市", "清南市": "渭南市",
    "曰喀则市": "日喀则市", "萌芦岛市": "葫芦岛市", "醭阳市": "濮阳市", "荷泽市": "菏泽市",
}

# 非城市行：合计、省级、说明行
NON_CITY = {"城市", "City", "city", "城市合计", "全省", "市辖区", "合计", "小计", "总计", "全国", "全区", "地区"}

YOY_LOW = 1 / 3
YOY_HIGH = 3.0

CSV_COLUMNS = [
    "yearbook_year", "year", "table_id", "table_name", "sheet", "city_name_raw",
    "city_name", "scope", "indicator_raw", "indicator", "unit_raw", "value_raw",
    "value_num", "source_file", "source_header",
]
