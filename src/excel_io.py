"""Excel 读取层：格式探测 + 表头自动识别 + 多引擎回退。"""
from __future__ import annotations

import csv
import io
import os
import re
import zipfile

import pandas as pd

_HEADER_SCAN = 10   # 前 N 行里找表头

# 可作为数据源导入的扩展名（真正格式仍按文件头探测）
TABLE_EXTS = {".xlsx", ".xlsm", ".xls", ".xlsb", ".csv", ".htm", ".html", ".xml"}


def iter_table_files(root: str, recursive: bool = True) -> list[str]:
    """列出目录（或单个文件）下所有可导入的表格文件，跳过临时/隐藏文件。

    返回按路径排序的列表，顺序稳定，便于「第 1 个为基准表」可预期。
    """
    if os.path.isfile(root):
        ext = os.path.splitext(root)[1].lower()
        return [root] if ext in TABLE_EXTS else []
    out: list[str] = []
    for dirpath, dirnames, filenames in os.walk(root):
        if recursive:
            dirnames[:] = sorted(d for d in dirnames
                                if not d.startswith((".", "~$", "__")))
        else:
            dirnames[:] = []
        for fn in sorted(filenames):
            if fn.startswith(("~$", ".")):      # Excel 锁文件、隐藏文件
                continue
            if os.path.splitext(fn)[1].lower() in TABLE_EXTS:
                out.append(os.path.join(dirpath, fn))
    return out


def probe_format(path: str) -> str:
    """按文件头判断真实格式，不信任扩展名。"""
    try:
        with open(path, "rb") as f:
            head = f.read(2048)
    except OSError as e:
        raise ValueError(f"无法打开文件：{e}") from e
    if head[:4] == b"PK\x03\x04":
        try:
            with zipfile.ZipFile(path) as z:
                names = set(z.namelist())
            if "xl/workbook.xml" in names or any(n.startswith("xl/worksheets/") for n in names):
                return "xlsx"
        except zipfile.BadZipFile:
            pass
        return "unknown"
    if head[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        if b"EncryptedPackage" in head or b"EncryptionInfo" in head:
            return "encrypted"
        return "xls"
    low = head.lstrip().lower()
    if low.startswith(b"<?xml") or low.startswith(b"<workbook"):
        return "excelxml" if b"urn:schemas-microsoft-com:office:spreadsheet" in low else "xml"
    if low.startswith(b"<html") or b"<table" in low:
        return "html"
    try:
        head.decode("utf-8")
        return "csv"
    except UnicodeDecodeError:
        return "csv"


def _dedupe(cols) -> list[str]:
    seen, out = {}, []
    for c in cols:
        name = str(c).strip() or "未命名列"
        if name in seen:
            seen[name] += 1
            name = f"{name}.{seen[name]}"
        else:
            seen[name] = 0
        out.append(name)
    return out


def _read_raw(path: str, sheet, fmt: str) -> pd.DataFrame:
    if fmt in ("xlsx", "xml", "unknown"):
        return pd.read_excel(path, sheet_name=sheet, header=None, engine="openpyxl")
    if fmt == "xls":
        try:
            return pd.read_excel(path, sheet_name=sheet, header=None, engine="calamine")
        except Exception:
            return pd.read_excel(path, sheet_name=sheet, header=None, engine="xlrd")
    if fmt == "excelxml":
        return pd.read_xml(path, sheet_name=sheet) if sheet is not None else pd.read_xml(path)
    if fmt == "html":
        tables = pd.read_html(path, header=None)
        idx = 0 if sheet is None or sheet in ("0", 0) else int(sheet)
        return tables[idx]
    if fmt == "csv":
        fallback = None
        for enc in ("utf-8-sig", "gb18030", "utf-16"):
            for sep in (",", "\t", ";", "|"):
                try:
                    df = pd.read_csv(path, header=None, encoding=enc,
                                     sep=sep, skip_blank_lines=True)
                except Exception:
                    continue
                if df.shape[1] > 1:
                    return df
                # 只有一列也先记下：有些表本来就只有一列（如纯编号清单）
                if fallback is None and not df.empty:
                    fallback = df
        if fallback is not None:
            return fallback
        raise ValueError("CSV 文件解析失败，请检查编码与分隔符。")
    raise ValueError(f"不支持的格式：{fmt}")


def list_sheets(path: str, fmt: str | None = None) -> list[str]:
    fmt = fmt or probe_format(path)
    if fmt in ("xlsx", "xls"):
        engine = "openpyxl" if fmt == "xlsx" else None
        with pd.ExcelFile(path, engine=engine) as xl:
            return [str(s) for s in xl.sheet_names]
    if fmt == "html":
        return [str(i) for i in range(len(pd.read_html(path)))]
    return ["Sheet1"]


def read_sheet(path: str, sheet=None, detect_header: bool = True,
               fmt: str | None = None) -> pd.DataFrame:
    """读一个 sheet：丢弃全空行列、识别表头、列名去重。"""
    fmt = fmt or probe_format(path)
    if fmt == "encrypted":
        raise ValueError(f"文件【{os.path.basename(path)}】已加密或受密码保护，"
                         "请先用 Excel 去掉密码再导入。")
    raw = _read_raw(path, sheet, fmt)
    if raw is None or raw.empty:
        return pd.DataFrame()

    raw = raw.dropna(axis=0, how="all").dropna(axis=1, how="all")
    if raw.empty:
        return pd.DataFrame()

    header_row = 0
    if detect_header:
        best, best_score = 0, -1
        best_vals = []
        for i in range(min(_HEADER_SCAN, len(raw))):
            vals = raw.iloc[i].tolist()
            nonempty = [v for v in vals if str(v).strip() not in ("", "nan", "None")]
            # 表头行：非空多、且不像纯数字行
            score = len(nonempty) - sum(1 for v in nonempty if isinstance(v, (int, float))) * 0.5
            if score > best_score:
                best, best_score, best_vals = i, score, nonempty
        header_row = best

    df = raw.iloc[header_row + 1:].reset_index(drop=True)
    cols = _dedupe(raw.iloc[header_row].tolist())
    if len(cols) != df.shape[1]:
        cols = cols[:df.shape[1]] + [f"列{i}" for i in range(len(cols), df.shape[1])]
    df.columns = cols
    df = df.dropna(axis=0, how="all").reset_index(drop=True)

    # 尽量把「看起来是数字」的列转成数值，方便比对与导出
    for c in df.columns:
        if df[c].dtype == object:
            s = df[c].astype(str).str.strip()
            conv = pd.to_numeric(s.str.replace(",", "", regex=False), errors="coerce")
            if conv.notna().sum() >= max(3, int(len(s) * 0.8)):
                df[c] = conv
    return df


def load_workbook(path: str, progress=None):
    """返回 [(sheet名, DataFrame)]，跳过空表。"""
    fmt = probe_format(path)
    sheets = list_sheets(path, fmt)
    out = []
    for i, sh in enumerate(sheets, 1):
        if progress:
            progress(i, len(sheets), sh)
        try:
            df = read_sheet(path, sh, True, fmt)
        except Exception as e:  # 单表失败不影响其它表
            out.append((sh, None, str(e)))
            continue
        out.append((sh, df, None))
    return out
