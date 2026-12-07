"""单表处置的计算层：列运算、排名、全局替换、全表检索、透视表。

这里只做纯 pandas 计算，不碰界面，方便单测。
界面层（single_table.py）拿到结果后只负责展示。
"""
from __future__ import annotations

import re

import pandas as pd

_COLLATE_FN = None      # 文本排序规则，第一次排序时按系统 locale 初始化

# ---- 运算名称（界面下拉直接复用这些字符串，不要另写一份）
AGG_SUM = "求和"
AGG_MEAN = "平均值"
AGG_MEDIAN = "中位数"
AGG_RANGE = "最大差值"
AGG_OPS = [AGG_SUM, AGG_MEAN, AGG_MEDIAN, AGG_RANGE]

SORT_ASC = "排序（升序）"
SORT_DESC = "排序（降序）"
RANK_ASC = "排名（升序）"
RANK_DESC = "排名（降序）"
CALC_OPS = AGG_OPS + [SORT_ASC, SORT_DESC, RANK_ASC, RANK_DESC]

PIVOT_AGGS = ["求和", "计数", "平均值", "最大值", "最小值", "去重计数"]
_PIVOT_MAP = {
    "求和": "sum",
    "计数": "count",
    "平均值": "mean",
    "最大值": "max",
    "最小值": "min",
    "去重计数": "nunique",
}


# ---------------------------------------------------------------- 数值列识别

def numeric_like(series: pd.Series, ratio: float = 0.8) -> bool:
    """这一列是否当数值列处理。

    已经是数值 dtype 的直接算；文本列里 80% 以上能转成数字的也算
    （Excel 里常见的「1,200」这种带千分位的文本会先去掉逗号）。
    """
    if pd.api.types.is_bool_dtype(series):
        return False
    if pd.api.types.is_numeric_dtype(series):
        return True
    text = series.astype(str).str.strip()
    nonempty = int((text != "").sum())
    if not nonempty:
        return False
    conv = pd.to_numeric(text.str.replace(",", "", regex=False), errors="coerce")
    return int(conv.notna().sum()) >= max(1, int(nonempty * ratio))


def numeric_columns(df: pd.DataFrame) -> list[str]:
    return [str(c) for c in df.columns if numeric_like(df[c])]


def to_number(series: pd.Series) -> pd.Series:
    """转成可计算的数字序列；文本里的千分位逗号也一并去掉。"""
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce")
    return pd.to_numeric(series.astype(str).str.strip().str.replace(",", "", regex=False),
                         errors="coerce")


def _labels(df: pd.DataFrame, names) -> list:
    """把界面上的列名（字符串）换回表里真实的列标签，缺失的直接丢掉。"""
    wanted = {str(n) for n in (names or [])}
    return [c for c in df.columns if str(c) in wanted]


def fmt_num(v) -> str:
    """结果里的数字：整数不显示小数点，小数最多留 4 位。"""
    if v is None or (isinstance(v, float) and v != v):
        return "—"
    try:
        f = float(v)
    except (TypeError, ValueError):
        return str(v)
    if f == int(f) and abs(f) < 1e16:
        return str(int(f))
    return f"{f:.4f}".rstrip("0").rstrip(".")


# ---------------------------------------------------------------- 列运算

def column_stats(df: pd.DataFrame, columns: list[str], ops: list[str]) -> list[dict]:
    """对若干列逐个做聚合，返回可直接填进结果表的行。"""
    rows: list[dict] = []
    for c in _labels(df, columns):
        num = to_number(df[c])
        valid = num.dropna()
        for op in ops:
            if op not in AGG_OPS:
                continue
            if valid.empty:
                rows.append({"列名": str(c), "操作": op, "结果": None,
                             "说明": "该列没有可用数值", "样本": 0})
                continue
            if op == AGG_SUM:
                v, note = float(valid.sum()), f"{len(valid)} 个数值相加"
            elif op == AGG_MEAN:
                v = float(valid.mean())
                note = f"合计 {fmt_num(valid.sum())} ÷ {len(valid)} 个数值"
            elif op == AGG_MEDIAN:
                v, note = float(valid.median()), f"{len(valid)} 个数值排序后取中间"
            else:  # 最大差值 = 极差
                v = float(valid.max() - valid.min())
                note = f"最大 {fmt_num(valid.max())} − 最小 {fmt_num(valid.min())}"
            rows.append({"列名": str(c), "操作": op, "结果": v,
                         "说明": note, "样本": int(len(valid))})
    return rows


def _rank_name(columns, base: str) -> str:
    name, n = base, 2
    while name in columns:
        name = f"{base}_{n}"
        n += 1
    return name


def apply_rank(df: pd.DataFrame, columns: list[str], ascending: bool = True):
    """给选中列（或全表数值列）各加一列排名，返回 (新表, 新增列名)。

    排名用「最小名次」规则：并列都取同一个名次，后面的名次会跳号（1,2,2,4）。
    """
    out = df.copy()
    added: list[str] = []
    for c in _labels(df, columns):
        num = to_number(out[c])
        r = num.rank(method="min", ascending=ascending)
        name = _rank_name([str(x) for x in out.columns], f"{c}排名")
        out[name] = r.astype("Int64")
        added.append(name)
    return out, added


def _collate():
    """文本排序规则：交给系统 locale（中文 Windows 就是拼音序），失败退回原样比较。"""
    global _COLLATE_FN
    if _COLLATE_FN is None:
        try:
            import locale
            locale.setlocale(locale.LC_COLLATE, "")
            _COLLATE_FN = locale.strxfrm
        except Exception:
            _COLLATE_FN = lambda s: s          # noqa: E731
    return _COLLATE_FN


def text_keys(values) -> list:
    """把一列文本换成可排序的键：空值 → None（排最后），其余按 locale 规则。

    相同的值只算一次，几十万行的表也不会被排序规则拖慢。
    """
    f = _collate()
    cache: dict[str, str] = {}
    out: list = []
    for v in values:
        if v is None or v is pd.NA:
            out.append(None)
            continue
        s = str(v).strip()
        if not s or s.lower() == "nan":
            out.append(None)
            continue
        k = s.lower()
        if k not in cache:
            cache[k] = f(k)
        out.append(cache[k])
    return out


def sort_table(df: pd.DataFrame, columns: list[str], ascending: bool = True):
    """按指定列重排**整张表**：同一行的所有单元格一起移动，绝不会错位。

    - 数值列按数值大小排（「1,200」这种文本数值也按 1200 算）；
    - 文本列忽略大小写、去掉首尾空格再比；
    - 空值统一排在最后，先后关系保持稳定（mergesort）；
    - 勾了多列时按勾选顺序逐级排序，第一列是主键。
    返回 (新表, 说明文字)。
    """
    cols = _labels(df, columns)
    if not cols:
        raise ValueError("请先勾选要排序的列。")
    if df.empty:
        raise ValueError("表里还没有数据，无法排序。")

    out = df.copy()
    keys: list[str] = []
    for i, c in enumerate(cols):
        tmp = f"__sort_{i}__"
        while tmp in out.columns:
            tmp += "_"
        if numeric_like(out[c]):
            out[tmp] = to_number(out[c])
        else:
            # 原本空着的格子留成空值，排序时统一沉到最后；中文按系统拼音序
            out[tmp] = text_keys(out[c].astype(object))
        keys.append(tmp)

    out = out.sort_values(by=keys, ascending=[ascending] * len(keys),
                          kind="mergesort", na_position="last")
    out = out.drop(columns=keys).reset_index(drop=True)
    names = "、".join(str(c) for c in cols)
    way = "从小到大" if ascending else "从大到小"
    return out, f"整张表按「{names}」{way}重排，{len(out)} 行的所有列一起移动"


# ---------------------------------------------------------------- 全局替换

def replace_cells(df: pd.DataFrame, find: str, repl: str, *,
                  whole: bool = False, case: bool = False,
                  columns: list[str] | None = None):
    """全表替换，只动真正匹配到的单元格，其余内容原样保留。

    whole=True 时只有「整格与查找内容相同」才替换；
    否则按子串替换 —— 单元格里只把命中的那段换掉，前后文字不动。
    返回 (新表, 改动单元格数, 命中次数)。
    """
    out = df.copy()
    if not find:
        return out, 0, 0
    cols = _labels(df, columns) if columns else list(df.columns)
    flags = 0 if case else re.IGNORECASE
    pat = re.compile(re.escape(find), flags)
    cells = hits = 0

    for c in cols:
        text = out[c].astype(str)
        notna = out[c].notna()
        if whole:
            probe = text.str.strip()
            mask = (probe == find) if case else (probe.str.lower() == find.lower())
            mask &= notna
            if not mask.any():
                continue
            # 先转成 object 再逐格写：pandas 3 不允许直接把文本写进 int 列
            col = out[c].astype(object).copy()
            col.loc[mask] = repl
            out[c] = col
            n = int(mask.sum())
            cells += n
            hits += n
        else:
            mask = text.str.contains(pat, na=False, regex=True) & notna
            if not mask.any():
                continue

            def _sub(x, _pat=pat):
                return _pat.sub(lambda _m: repl, x)

            new_vals = text[mask].map(_sub)
            changed = new_vals[new_vals != text[mask]]
            if changed.empty:
                continue
            col = out[c].astype(object).copy()
            col.loc[changed.index] = changed
            out[c] = col
            cells += len(changed)
            hits += sum(len(pat.findall(str(text.loc[i]))) for i in changed.index)

    # 原本是数值的列，如果替换后仍全部是数字就还原成数值，别让整列变文本
    for c in cols:
        if pd.api.types.is_numeric_dtype(df[c]):
            conv = pd.to_numeric(out[c], errors="coerce")
            if int(conv.notna().sum()) == int(out[c].notna().sum()):
                out[c] = conv
    return out, cells, hits


# ---------------------------------------------------------------- 检索

def search_cells(df: pd.DataFrame, keyword: str, *,
                 case: bool = False, columns: list[str] | None = None) -> list[tuple[int, int]]:
    """全表检索，返回按「行→列」排好序的 (行号, 列号)，行号是位置而不是索引。"""
    kw = str(keyword or "")
    if not kw:
        return []
    flags = 0 if case else re.IGNORECASE
    pat = re.compile(re.escape(kw), flags)
    wanted = {str(c) for c in columns} if columns else None
    hits: list[tuple[int, int]] = []
    for col_i, c in enumerate(df.columns):
        if wanted is not None and str(c) not in wanted:
            continue
        mask = (df[c].notna()
                & df[c].astype(str).str.contains(pat, na=False, regex=True)).to_numpy()
        for row_i in mask.nonzero()[0]:
            hits.append((int(row_i), int(col_i)))
    hits.sort()
    return hits


# ---------------------------------------------------------------- 透视表

def _flat(cols) -> list[str]:
    out = []
    for c in cols:
        if isinstance(c, tuple):
            parts = [str(x) for x in c if str(x) not in ("", "nan", "None")]
            out.append("_".join(parts) if parts else "值")
        else:
            out.append(str(c))
    return out


def build_pivot(df: pd.DataFrame, rows: list[str], col: str | None,
                values: list[str], agg: str = "求和") -> pd.DataFrame:
    """生成透视表；行列字段都化成普通列，方便直接看和导出。"""
    rows = _labels(df, rows)
    values = _labels(df, values)
    if not rows:
        raise ValueError("请先勾选至少一个「行字段」。")
    if not values:
        raise ValueError("请先选择「值字段」。")
    if agg not in _PIVOT_MAP:
        raise ValueError(f"不支持的汇总方式：{agg}")
    col = _labels(df, [col])[0] if col else None

    # 只取用得到的列；行/列字段里的空值补一个「（空白）」，否则整组会被悄悄丢掉
    need = list(dict.fromkeys(rows + ([col] if col is not None else []) + values))
    work = df[need].copy()
    for c in rows + ([col] if col is not None else []):
        if work[c].isna().any():
            work[c] = work[c].astype(object).where(work[c].notna(), "（空白）")
    # 求和/平均/最大/最小 先把「1,200」这类文本数值换成数字，否则会变成字符串拼接
    if _PIVOT_MAP[agg] in ("sum", "mean", "max", "min"):
        for v in values:
            if not pd.api.types.is_numeric_dtype(work[v]):
                work[v] = to_number(work[v])

    try:
        p = work.pivot_table(index=rows, columns=col, values=values,
                             aggfunc=_PIVOT_MAP[agg], dropna=True)
    except Exception as e:  # 空表、类型不合适等
        raise ValueError(f"透视表生成失败：{e}") from e
    if p is None or p.empty:
        raise ValueError("按当前字段组合没有生成任何数据，请换一下行/列/值字段。")

    p = p.reset_index()
    p.columns = _flat(p.columns)
    # 去掉重名列（同一字段既是行又是值时会出现）
    seen: dict[str, int] = {}
    cols = []
    for c in p.columns:
        if c in seen:
            seen[c] += 1
            cols.append(f"{c}_{seen[c]}")
        else:
            seen[c] = 1
            cols.append(c)
    p.columns = cols
    return p.reset_index(drop=True)
