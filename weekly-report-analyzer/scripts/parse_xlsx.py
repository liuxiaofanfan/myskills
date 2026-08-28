#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
周报 xlsx 本地解析脚本（不依赖 openpyxl/pandas）。

用法:
    python parse_xlsx.py <input.xlsx> <output.json>

输出 JSON 结构:
{
  "sheet_name": "项目管理汇总周报",
  "merged_cells": ["A1:J1", "E2:I2", ...],
  "rows": [
    [ "项目管理周报", "", "", ... ],   # 第 1 行（补齐到最大列数）
    [ "序号", "部门", ... ],
    ...
  ]
}

说明:
- rows 是完整的行列矩阵，每行补齐到该 sheet 的最大列数，空单元格为 ""。
- 合并单元格的值只填在左上角，其余合并区域为 ""；merged_cells 记录了合并范围，
  调用方可据此还原表头层级。
- 单元格中的换行符统一替换为 " / "，便于后续阅读。
"""

import sys
import json
import zipfile
import re
import xml.etree.ElementTree as ET

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def col_to_index(ref):
    """'A' -> 0, 'AB' -> 27"""
    m = re.match(r"([A-Z]+)", ref)
    if not m:
        return 0
    idx = 0
    for ch in m.group(1):
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def cell_ref(ref):
    """'A1' -> (col_idx, row_idx)  (0-based)"""
    m = re.match(r"([A-Z]+)(\d+)", ref)
    col = col_to_index(m.group(1))
    row = int(m.group(2)) - 1
    return col, row


def parse_shared_strings(zf):
    shared = []
    if "xl/sharedStrings.xml" not in zf.namelist():
        return shared
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    for si in root.findall("{%s}si" % NS_MAIN):
        txt = "".join(t.text or "" for t in si.iter("{%s}t" % NS_MAIN))
        shared.append(txt)
    return shared


def parse_sheet(zf, sheet_path, shared):
    root = ET.fromstring(zf.read(sheet_path))

    # 合并单元格
    merged = []
    mc = root.find("{%s}mergeCells" % NS_MAIN)
    if mc is not None:
        for m in mc.findall("{%s}mergeCell" % NS_MAIN):
            merged.append(m.get("ref"))

    # 单元格值
    cells = {}
    max_col = 0
    max_row = 0
    for c in root.iter("{%s}c" % NS_MAIN):
        ref = c.get("r")
        if not ref:
            continue
        col, row = cell_ref(ref)
        t = c.get("t")
        v = c.find("{%s}v" % NS_MAIN)
        val = v.text if v is not None else None
        if t == "s" and val is not None:
            val = shared[int(val)]
        elif t == "inlineStr":
            val = "".join(x.text or "" for x in c.iter("{%s}t" % NS_MAIN))
        if val is None:
            val = ""
        val = val.replace("\r", "").replace("\n", " / ")
        cells[(row, col)] = val
        max_col = max(max_col, col)
        max_row = max(max_row, row)

    # 补齐矩阵
    rows = []
    for r in range(max_row + 1):
        row = [cells.get((r, c), "") for c in range(max_col + 1)]
        rows.append(row)

    return {"merged_cells": merged, "rows": rows, "max_col": max_col + 1, "max_row": max_row + 1}


def main():
    if len(sys.argv) != 3:
        print("用法: python parse_xlsx.py <input.xlsx> <output.json>", file=sys.stderr)
        sys.exit(1)

    src = sys.argv[1]
    dst = sys.argv[2]

    zf = zipfile.ZipFile(src)
    shared = parse_shared_strings(zf)

    # 找第一个 worksheet
    sheet_path = None
    for name in zf.namelist():
        if re.match(r"xl/worksheets/sheet\d+\.xml", name):
            sheet_path = name
            break
    if sheet_path is None:
        print("错误: 未找到 worksheet", file=sys.stderr)
        sys.exit(1)

    result = parse_sheet(zf, sheet_path, shared)

    # sheet 名称（可能含中文）
    sheet_name = ""
    try:
        wb = ET.fromstring(zf.read("xl/workbook.xml"))
        for s in wb.iter("{%s}sheet" % NS_MAIN):
            sheet_name = s.get("name")
            break
    except KeyError:
        pass
    result["sheet_name"] = sheet_name

    with open(dst, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    print("OK -> %s (行数=%d, 列数=%d)" % (dst, result["max_row"], result["max_col"]))


if __name__ == "__main__":
    main()
