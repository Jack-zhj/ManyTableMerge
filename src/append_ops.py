"""多表纵向合并计算层：表头校验 → 按顺序纵向拼接 → 来源列 / 连续序号。

和「多表横向合并」（按键关联、横向扩列）不同，纵向合并是**往下摞起来**：
列必须一样，行数相加，序号跨表连续。

三条硬规则：
1. 表头必须一致（列名、默认还包括顺序）；勾\"列名相同即可\"时按基准表列顺序对齐。
2. 追加次序 = 界面上的序号；第 1 张表 10 行，第 2 张就从第 11 行接上。
3. 连续序号可设起始值与步长：50 + 30 + 20 行 → 1 ~ 100。
"""
from __future__ import annotations

import os

import pandas as pd

import exporter

MODE_STRICT = "strict"     # 列名与顺序都要一致
MODE_NAME = "name"         # 列名一致即可，顺序不同自动按基准表对齐

DEFAULT_SOURCE = "来源表"
DEFAULT_SEQ = "序号"
SHEET_NAME = "追加合并结果"
MAX_PREVIEW = 2000         # 预览只渲染前 N 行，导出仍是全量


# ---------------------------------------------------------------- 表头校验

def norm_cols(cols) -> list[str]:
    """列名统一成字符串并去两侧空白，避免 \"金额 \" 与 \"金额\" 被当成两列。"""
    return [str(c).strip() for c in cols]


def header_diff(base_cols, cols, mode: str = MODE_STRICT) -> tuple[str, str]:
    """比较本表与基准表的表头。

    返回 (state, 短说明)，state 取值：
      ok      完全可用
      order   列名集合相同，只是顺序不同（严格模式不可用，按名对齐模式可用）
      diff    缺列 / 多列，任何模式都不可用
    """
    base, cur = norm_cols(base_cols), norm_cols(cols)
    if base == cur:
        return "ok", "一致"
    missing = [c for c in base if c not in cur]
    extra = [c for c in cur if c not in base]
    if missing and extra:
        return "diff", f"缺 {len(missing)} 列 / 多 {len(extra)} 列"
    if missing:
        return "diff", f"缺 {len(missing)} 列"
    if extra:
        return "diff", f"多 {len(extra)} 列"
    if mode == MODE_NAME:
        return "ok", "已按基准列序对齐"
    return "order", "列顺序不同"


def diff_detail(base_cols, cols) -> str:
    """鼠标悬停用的完整差异说明。"""
    base, cur = norm_cols(base_cols), norm_cols(cols)
    missing = [c for c in base if c not in cur]
    extra = [c for c in cur if c not in base]
    parts: list[str] = [f"基准表 {len(base)} 列，本表 {len(cur)} 列"]
    if missing:
        parts.append("缺列：" + "、".join(missing[:8]) + (" …" if len(missing) > 8 else ""))
    if extra:
        parts.append("多列：" + "、".join(extra[:8]) + (" …" if len(extra) > 8 else ""))
    if not missing and not extra:
        parts.append("列名相同，但排列顺序不同")
    return "\n".join(parts)


def usable(state: str, mode: str) -> bool:
    return state == "ok" or (state == "order" and mode == MODE_NAME)


def check_all(tables: list[dict], mode: str = MODE_STRICT) -> list[dict]:
    """逐表给出表头状态，界面用来上色与提示。"""
    base: list[str] = []
    for t in tables:
        cols = norm_cols(t["df"].columns) if t.get("df") is not None else []
        if cols:
            base = cols
            break
    out: list[dict] = []
    for t in tables:
        df = t.get("df")
        if df is None or df.empty:
            out.append({"state": "empty", "text": "空表", "usable": False,
                        "tip": "这张表没有数据行，不参与追加。"})
            continue
        st, txt = header_diff(base, df.columns, mode)
        out.append({"state": st, "text": txt, "usable": usable(st, mode),
                    "tip": diff_detail(base, df.columns)})
    return out


# ---------------------------------------------------------------- 追加

def _insert_check(cols: list[str], name: str, label: str):
    if name and name in cols:
        raise ValueError(f"「{label}」列名「{name}」和现有表头重名了，请换一个名字。")


def append_tables(tables: list[dict], *, mode: str = MODE_STRICT,
                  source_col: str | None = None, seq_col: str | None = None,
                  seq_start: int = 1, seq_step: int = 1
                  ) -> tuple[pd.DataFrame, list[dict], list[tuple[str, str]]]:
    """按 tables 的先后顺序纵向追加。

    返回 (结果表, 每表区间, 被跳过的表)。
    区间字段：index(在输入列表里的位置)、title、rows、
              first_row/last_row(追加后的行位置，1 起)、
              start/end(开启序号列时的序号值)。
    """
    source_col = (source_col or "").strip()
    seq_col = (seq_col or "").strip()
    if source_col and seq_col and source_col == seq_col:
        raise ValueError("「来源表」与「序号」不能使用同一个列名。")
    if int(seq_step) == 0:
        raise ValueError("序号步长不能为 0。")

    base: list[str] = []
    for t in tables:
        cols = norm_cols(t["df"].columns) if t.get("df") is not None else []
        if cols:
            base = cols
            break
    if not base:
        return (pd.DataFrame(), [],
                [(t.get("title", "?"), "空表") for t in tables])

    _insert_check(base, source_col, "来源表")
    _insert_check(base, seq_col, "序号")

    usable_tables: list[tuple[str, pd.DataFrame]] = []
    ranges: list[dict] = []
    skipped: list[tuple[str, str]] = []
    pos = 0

    for i, t in enumerate(tables):
        title = t.get("title", f"表{i + 1}")
        df = t.get("df")
        if df is None or df.empty:
            skipped.append((title, "空表"))
            continue
        st, txt = header_diff(base, df.columns, mode)
        if not usable(st, mode):
            skipped.append((title, txt))
            continue
        work = df.copy()
        work.columns = norm_cols(work.columns)
        if list(work.columns) != base:
            work = work.reindex(columns=base)        # 按基准表列序对齐
        n = len(work)
        r = {"index": i, "title": title, "rows": n,
             "first_row": pos + 1, "last_row": pos + n}
        if seq_col:
            r["start"] = int(seq_start) + pos * int(seq_step)
            r["end"] = r["start"] + (n - 1) * int(seq_step)
        ranges.append(r)
        usable_tables.append((title, work))
        pos += n

    if not usable_tables:
        return pd.DataFrame(columns=base), [], skipped

    out = pd.concat([w for _, w in usable_tables], ignore_index=True, sort=False)
    if len(out) != pos:      # 理论上不会发生，出现说明 concat 丢行了
        raise ValueError(f"追加后行数异常：应有 {pos} 行，实际 {len(out)} 行。")

    if source_col:
        counts = [len(w) for _, w in usable_tables]
        labels = (pd.Series([t for t, _ in usable_tables])
                  .repeat(counts).reset_index(drop=True))
        out.insert(0, source_col, labels)

    if seq_col:
        step, start = int(seq_step), int(seq_start)
        if step == 1:
            out.insert(0, seq_col, list(range(start, start + len(out))))
        else:
            out.insert(0, seq_col, [start + k * step for k in range(len(out))])

    return out, ranges, skipped


# ---------------------------------------------------------------- 展示辅助

def _span(a, b) -> str:
    """单行表显示「3」而不是「3–3」。"""
    return str(a) if a == b else f"{a}–{b}"


def ranges_text(ranges: list[dict], numbered: bool = True, limit: int = 5) -> str:
    """「表1 1–50 · 表2 51–80 …」；超出 limit 的表收成「等 N 张」。"""
    if not ranges:
        return "—"
    parts: list[str] = []
    for k, r in enumerate(ranges, 1):
        if numbered and "start" in r:
            parts.append(f"表{k} {_span(r['start'], r['end'])}")
        else:
            parts.append(f"表{k} 第 {_span(r['first_row'], r['last_row'])} 行")
    if len(parts) > limit:
        head = " · ".join(parts[:limit])
        return f"{head} … 等 {len(parts)} 张"
    return " · ".join(parts)


def seq_range_of(r: dict, numbered: bool = True) -> str:
    """单表区间，用于顺序表里的「序号区间」一列。"""
    if not r:
        return "—"
    if numbered and "start" in r:
        return _span(r["start"], r["end"])
    return f"第 {_span(r['first_row'], r['last_row'])} 行"


def fmt_dim(rows: int, cols: int) -> str:
    return f"{rows:,} 行 × {cols} 列"


def suggest_name(tables: list[dict]) -> str:
    """导出默认文件名：第一张表的文件名（去掉扩展名）。"""
    if not tables:
        return "追加合并"
    title = str(tables[0].get("title") or "追加合并")
    stem = os.path.splitext(title.split(" · ")[0])[0]
    return stem or "追加合并"


def export_result(df: pd.DataFrame, path: str, progress=None) -> str:
    """导出：xlsx 走与多表合并完全相同的样式（蓝底表头、全表边框、冻结首行）。"""
    if path.lower().endswith(".csv"):
        return exporter.export_csv(df, path, progress=progress)
    return exporter.export_xlsx(df, path, sheet_name=SHEET_NAME, progress=progress)
