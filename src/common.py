# -*- coding: utf-8 -*-
"""从源脚本迁移的通用解析工具：表头规范化、数值容错、多 sheet 逐表读取。"""
from pathlib import Path
import re

import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import sys
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from config.settings import FIX, NON_CITY, PROV


def norm_text(value) -> str:
    """表头文本规范化：去空白、统一异体字、括号和英文口径。"""
    if value is None:
        return ""
    s = str(value).replace("\u3000", " ").replace("巿", "市")
    s = s.replace("（", "(").replace("）", ")")
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"DistrictsunderCity", "市辖区", s, flags=re.IGNORECASE)
    s = re.sub(r"TotalCity", "全市", s, flags=re.IGNORECASE)
    return s.replace("全市全市", "全市").replace("市辖区市辖区", "市辖区")


def norm_city(value) -> str:
    """城市名规范化：去空白和末尾句点。"""
    if value is None:
        return ""
    s = re.sub(r"\s+", "", str(value).replace("\u3000", " "))
    return s.rstrip(".")


def parse_num(value):
    """把单元格转为数值；空白、横线、省略号等返回 None。"""
    if isinstance(value, (int, float, np.integer, np.floating)):
        if isinstance(value, float) and np.isnan(value):
            return None
        return float(value)
    if isinstance(value, str):
        s = value.strip().replace("，", ",")
        if not s or s in {"#", "-", "—", "…", "－", "N/A", "NA"}:
            return None
        if "," in s and "." not in s:
            parts = s.split(",")
            if len(parts) == 2 and parts[0] and parts[1].isdigit() and len(parts[1]) in (1, 2):
                s = parts[0] + "." + parts[1]
            else:
                s = s.replace(",", "")
        else:
            s = s.replace(",", "")
        try:
            return float(s)
        except ValueError:
            return None
    return None


def is_city_name(name: str) -> bool:
    """判断规范化后的名称是否为地级城市行，排除省行与合计行。"""
    if not name or len(name) > 12 or name in NON_CITY or name in PROV:
        return False
    if name.endswith(("省", "自治区", "特别行政区")):
        return False
    return name.endswith(("市", "地区", "自治州", "盟")) and not name.endswith("市辖区")


def split_header(header: str):
    """把完整表头拆成中文指标名与统计口径（全市/市辖区）。"""
    parts = header.split("|")
    scope = ""
    if parts:
        tail = parts[-1]
        if "市辖区" in tail:
            scope = "市辖区"
            parts = parts[:-1]
        elif "全市" in tail:
            scope = "全市"
            parts = parts[:-1]
    full = "".join(parts)
    full = re.sub(r"\([^)]*\)", "", full)
    segments = re.findall(r"[\u4e00-\u9fa5]+", full)
    indicator = "".join(s for i, s in enumerate(segments) if i == 0 or s != segments[i - 1])
    return indicator, scope


def table_title(path: Path):
    """从首行标题提取表号与表名，提不出则回退文件名。"""
    wb = load_workbook(path, read_only=True, data_only=True)
    title = ""
    for row in wb.worksheets[0].iter_rows(min_row=1, max_row=3, max_col=3, values_only=True):
        for v in row:
            s = norm_text(v)
            if s and len(s) < 80 and not s.startswith("更多数据"):
                title = s
                break
        if title:
            break
    wb.close()
    m = re.match(r"(\d+-\d+)(.*)", title)
    if m:
        return m.group(1), m.group(2) or path.stem
    return "", title or path.stem


def read_table(path: Path):
    """读取一张年鉴表的所有工作表，返回全部指标列与城市行。

    合并单元格按左上角值展开；同一张表拆成多页时逐页解析后按城市合并。
    """
    wb = load_workbook(path, data_only=True, read_only=False)
    all_headers, header_seen = [], set()
    rows_by_city, duplicates, sheet_names, table_texts = {}, [], [], []

    for ws in wb.worksheets:
        title = ws.title.strip()
        if title.upper() == "CNKI" or "更多数据" in title or ws.max_row < 3:
            continue
        merged = {}
        for rng in ws.merged_cells.ranges:
            value = ws.cell(rng.min_row, rng.min_col).value
            for r in range(rng.min_row, rng.max_row + 1):
                for c in range(rng.min_col, rng.max_col + 1):
                    merged[(r, c)] = value

        def cell_value(r, c, _merged=merged, _ws=ws):
            if (r, c) in _merged:
                return _merged[(r, c)]
            return _ws.cell(r, c).value

        first_data = None
        for r in range(1, min(ws.max_row, 60) + 1):
            if is_city_name(norm_city(cell_value(r, 1))):
                first_data = r
                break
        if first_data is None:
            continue

        header_start = 1
        for r in range(1, first_data):
            if norm_text(cell_value(r, 1)) == "城市":
                header_start = r
                break
        header_end = header_start
        for r in range(header_start + 1, first_data):
            if str(ws.cell(r, 1).value or "").strip():
                break
            header_end = r

        sheet_names.append(title)
        local_headers = {}
        for c in range(2, ws.max_column + 1):  # 第 1 列是城市名，不是指标
            h = norm_text("|".join(str(cell_value(r, c) or "") for r in range(header_start, header_end + 1)))
            local_headers[c] = h
            if h and h not in header_seen:
                header_seen.add(h)
                all_headers.append(h)
        table_texts.append(norm_text("|".join(
            str(cell_value(r, c) or "")
            for r in range(1, first_data)
            for c in range(1, ws.max_column + 1)
        )))

        for r in range(first_data, ws.max_row + 1):
            raw_name = norm_city(cell_value(r, 1))
            name = FIX.get(raw_name, raw_name)
            if not is_city_name(name):
                continue
            if name in rows_by_city:
                duplicates.append(name)
                continue
            rows_by_city[name] = {
                h: cell_value(r, c) for c, h in local_headers.items() if h
            }

    wb.close()
    return {
        "path": path,
        "sheets": sheet_names,
        "headers": all_headers,
        "table_text": "|".join(table_texts),
        "rows": list(rows_by_city.items()),
        "duplicates": duplicates,
    }


def format_excel(path: Path):
    """统一报告样式：表头填充、冻结首行、筛选、列宽。"""
    wb = load_workbook(path)
    fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="微软雅黑", size=10)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for ws in wb.worksheets:
        for cell in ws[1]:
            cell.fill = fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.freeze_panes = "A2"
        if ws.max_row > 1 and ws.max_column > 1:
            ws.auto_filter.ref = ws.dimensions
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.font = body_font
                cell.border = border
        for idx in range(1, ws.max_column + 1):
            width = 14
            for cell in ws[get_column_letter(idx)][: min(ws.max_row, 80)]:
                if cell.value is not None:
                    width = max(width, min(len(str(cell.value)) * 1.2 + 2, 45))
            ws.column_dimensions[get_column_letter(idx)].width = width
    wb.save(path)
