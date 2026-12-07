"""导出：流式写 xlsx（constant_memory），内存不随行数增长。"""
from __future__ import annotations

import csv
import os

import pandas as pd

CENTER = ["center", "vcenter"]


def _is_blank(v) -> bool:
    """空值判断：None / NaN / pd.NA（排名列这类可空整数会产生 pd.NA）/ NaT。"""
    if v is None or v is pd.NA or v is pd.NaT:
        return True
    return isinstance(v, float) and v != v


def _width_of(series: pd.Series, cap: int = 60) -> int:
    w = 8
    for v in series.head(500).tolist():
        if _is_blank(v):
            continue
        s = str(v)
        if s in ("nan", "NaT", "None", "<NA>"):
            continue
        # 中文按 2 个字符宽
        n = sum(2 if ord(ch) > 127 else 1 for ch in s)
        w = max(w, min(n, cap))
    return w


def export_xlsx(df: pd.DataFrame, path: str, sheet_name: str = "合并结果",
                header_fill: str = "#BBDEFB", progress=None,
                col_map: dict | None = None, freeze: bool = True) -> str:
    try:
        import xlsxwriter
    except ImportError:
        return _export_openpyxl(df, path, sheet_name, header_fill, progress)

    total = len(df)
    wb = xlsxwriter.Workbook(path, {"constant_memory": True, "strings_to_numbers": False})
    ws = wb.add_worksheet(sheet_name[:31])
    fmt_head = wb.add_format({"bold": True, "bg_color": header_fill.replace("#", ""),
                              "align": "center", "valign": "vcenter",
                              "border": 1, "border_color": "#000000", "text_wrap": True})
    fmt_cell = wb.add_format({"valign": "vcenter", "border": 1,
                              "border_color": "#000000", "text_wrap": True,
                              "align": "left"})
    fmt_num = wb.add_format({"valign": "vcenter", "border": 1,
                             "border_color": "#000000", "align": "left"})

    cols = [str(c) for c in df.columns]
    widths = [_width_of(df[c]) for c in df.columns]
    for i, (c, w) in enumerate(zip(cols, widths)):
        ws.set_column(i, i, min(max(w + 2, 8), 60))
        ws.write(0, i, c, fmt_head)
    if freeze:
        ws.freeze_panes(1, 0)
    ws.set_row(0, 28)

    chunk = 2000
    base = 1
    for start in range(0, total, chunk):
        block = df.iloc[start:start + chunk]
        for r_off, row in enumerate(block.itertuples(index=False, name=None), start=base + start):
            for c_i, v in enumerate(row):
                if _is_blank(v):
                    ws.write_blank(r_off, c_i, None, fmt_cell)
                elif isinstance(v, (int, float)) and not isinstance(v, bool):
                    ws.write_number(r_off, c_i, v, fmt_num)
                else:
                    ws.write_string(r_off, c_i, str(v), fmt_cell)
        if progress:
            progress(min(start + chunk, total), total)
    wb.close()
    return path


def _export_openpyxl(df, path, sheet_name, header_fill, progress) -> str:
    """xlsxwriter 不可用时兜底：openpyxl write_only 流式写。"""
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    side = Side(style="thin", color="000000")
    border = Border(left=side, right=side, top=side, bottom=side)
    fill = PatternFill("solid", fgColor=header_fill.replace("#", ""))
    wb = Workbook(write_only=True)
    ws = wb.create_sheet(sheet_name[:31])
    head = []
    for c in df.columns:
        cell = WriteOnlyCell(ws, value=str(c))
        cell.font = Font(bold=True)
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
        head.append(cell)
    ws.append(head)
    total = len(df)
    for i, row in enumerate(df.itertuples(index=False, name=None), 1):
        cells = []
        for v in row:
            if _is_blank(v):
                v = ""
            cell = WriteOnlyCell(ws, value=v)
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cells.append(cell)
        ws.append(cells)
        if progress and i % 2000 == 0:
            progress(i, total)
    wb.save(path)
    if progress:
        progress(total, total)
    return path


def export_csv(df: pd.DataFrame, path: str, progress=None) -> str:
    enc = "utf-8-sig"
    df.to_csv(path, index=False, encoding=enc, quoting=csv.QUOTE_MINIMAL)
    if progress:
        progress(len(df), len(df))
    return path
