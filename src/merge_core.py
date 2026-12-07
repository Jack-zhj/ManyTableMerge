"""合并内核 v3.2

针对 v3.1 的三个硬伤重写：
1. 关联表的列一律保留。某表 0 匹配也照样输出它全部列（只填空值），
   修掉「不报错但只剩基准表列」。
2. 默认按基准表行数输出：主表 100 行 → 结果 100 行，右表同键多行只取首条；
   要「只显示共同行」用 mode="inner"。
3. 任意两表可连边，BFS 连通后逐表接入，表数量不设上限（实测 100 张）。
4. 组合键（1~2 列）+ 精确（忽略大小写/空格/全半角/数字格式）+ 模糊（阈值、
   稀有 bigram 分块），两种模式都支持多条件 AND。
"""

from __future__ import annotations

import re
import unicodedata
from collections import defaultdict
from dataclasses import dataclass, field

import pandas as pd

IDX = "__idx__"
_FLAG = "__hit%d__"
_SEP = "\x1f"
_NUM_RE = re.compile(r"-?\d+")
_NUM0_RE = re.compile(r"-?\d+\.0+")
_SPACE_RE = re.compile(r"\s+")


# ---------------------------------------------------------------- 归一化

def norm_text(v, lower=True, strip_all_space=True, nfkc=True, numeric=True) -> str:
    if v is None:
        return ""
    if isinstance(v, float):
        if v != v:                       # NaN
            return ""
        if numeric and float(v).is_integer():
            return str(int(v))
    s = str(v)
    if s.strip().lower() in ("nan", "nat", "none", "<na>"):
        return ""
    if nfkc:
        s = unicodedata.normalize("NFKC", s)
    if strip_all_space:
        s = _SPACE_RE.sub("", s)
    else:
        s = s.strip()
    if lower:
        s = s.lower()
    if numeric:
        s = _NUM0_RE.sub(lambda m: m.group(0).split(".")[0], s)
        s = _NUM_RE.sub(lambda m: str(int(m.group(0))), s)
    return s


def norm_series(series, opts: dict) -> pd.Series:
    o = opts or {}
    args = (o.get("lower", True), o.get("space", True),
            o.get("nfkc", True), o.get("numeric", True))
    words: list[str] = []
    for w in (o.get("ignores") or ()):
        nw = norm_text(w, *args)
        if nw:
            words.append(nw)
    if not words:
        return pd.Series([norm_text(v, *args) for v in series.tolist()],
                         index=series.index, dtype="object")
    words.sort(key=len, reverse=True)        # 长词先删，避免短词把它拆碎

    def clean(v):
        s = norm_text(v, *args)
        for w in words:
            if w in s:
                s = s.replace(w, "")
        return s

    return pd.Series([clean(v) for v in series.tolist()],
                     index=series.index, dtype="object")


def key_series(df: pd.DataFrame, cols: list[str], opts: dict) -> pd.Series:
    """1~2 列归一后拼成比较键；任一列为空则整键无效（None）。"""
    cols = [c for c in (cols or []) if c in df.columns]
    if not cols:
        return pd.Series([None] * len(df), index=df.index, dtype="object")
    parts = [norm_series(df[c], opts).tolist() for c in cols]
    return pd.Series(_join_parts(parts), dtype="object")


def _join_parts(parts: list[list[str]]) -> list:
    """把若干归一化列拼成比较键（任一为空 → None）。"""
    if not parts:
        return []
    if len(parts) == 1:
        return [v if v else None for v in parts[0]]
    out = []
    for tup in zip(*parts):
        out.append(None if any(v == "" for v in tup) else _SEP.join(tup))
    return out


# ---------------------------------------------------------------- 数据结构

@dataclass
class Condition:
    """表A.列A1[+列A2]  ==  表B.列B1[+列B2]"""
    left_table: int
    left_cols: list[str]
    right_table: int
    right_cols: list[str]
    match: str = "exact"        # exact | fuzzy
    rel: str = "all"            # all（两列都要匹配）| any（任一列即可）
    threshold: float = 0.85     # 旧参数：相似度阈值（min_run=0 时才用）
    min_run: int = 0            # 精度：连续多少个字符相同即算命中（0=按阈值）

    def normalized(self, n_tables: int) -> "Condition":
        lc = [c for c in self.left_cols if c]
        rc = [c for c in self.right_cols if c]
        if not lc or not rc:
            raise ValueError("关联条件不完整：两侧都要选择字段。")
        if self.left_table == self.right_table:
            raise ValueError("关联条件两侧不能是同一张表。")
        for t in (self.left_table, self.right_table):
            if not (0 <= t < n_tables):
                raise ValueError(f"关联条件引用了不存在的表（序号 {t}）。")
        if len(lc) != len(rc):
            if len(lc) == 1:
                rc = rc[:1]
            elif len(rc) == 1:
                lc = lc[:1]
            else:
                raise ValueError("关联条件两侧字段数量不一致。")
        return Condition(self.left_table, lc[:2], self.right_table, rc[:2],
                         self.match, self.rel, float(self.threshold),
                         int(self.min_run or 0))


@dataclass
class MergeResult:
    df: pd.DataFrame
    col_map: dict[str, str]
    stats: list[dict] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    mode: str = "left"


# ---------------------------------------------------------------- 模糊匹配

def similarity(a: str, b: str) -> float:
    """bigram Dice + 长度修正；对「有共同部分」友好，纯 Python 但足够快。"""
    if a == b:
        return 1.0
    la, lb = len(a), len(b)
    if not la or not lb:
        return 0.0
    if la > lb:
        a, b, la, lb = b, a, lb, la
    if la / lb < 0.4:
        return 0.0
    ga = {a[i:i + 2] for i in range(la - 1)} if la > 1 else {a}
    gb = {b[i:i + 2] for i in range(lb - 1)} if lb > 1 else {b}
    inter = len(ga & gb)
    if not inter:
        return 0.0
    dice = 2.0 * inter / (len(ga) + len(gb))
    return dice * (1.0 - abs(la - lb) / max(la, lb) * 0.25)


def _probe_keys(k: str) -> list[str]:
    if len(k) <= 2:
        return [k]
    return [k[i:i + 2] for i in range(len(k) - 1)]


# ---------------------------------------------------------------- 包含匹配
# 「华信通信华南省分公司业务数字化平台系统」vs「业务数字化平台」：
# 相似度只有 2*7/(21+7)=0.50，任何合理阈值都过不了，但业务上显然是一条。
# 所以单独给一条规则：短串完整出现在长串里就算命中。加两道闸防止泛词乱配。

CONT_MIN_LEN = 4        # 参与包含匹配的最短串（"系统""平台"这种两字泛词不参与）
CONT_MIN_COVER = 0.25   # 短串至少占长串 25%，否则视为碰巧撞词
CONT_FREE_LEN = 6       # 6 字以上本身就够具体，不再看占比
CONT_MAX_POST = 400     # 单个 bigram 命中超过这么多条就认为太泛，不作为召回线索
RUN_MAX_CAND = 400      # 「连续 N 字」模式下最多收集多少个候选
RUN_VERIFY = 40         # 其中真正算一次最长连续片段的条数（其余按命中片段数排序）
ANNOT_TAIL = "）)】]」》>"   # 以这些收尾的尾部公共段基本是注释/地址，直接当噪声
KEY_DIFF_MAX = 1        # 剥掉公共头尾后两侧各剩这么点字 → 差异就是关键字，判不同


def _grams(s: str) -> list[str]:
    if len(s) < 2:
        return [s] if s else []
    return list(dict.fromkeys(s[i:i + 2] for i in range(len(s) - 1)))


def contain_score(a: str, b: str, min_len: int = CONT_MIN_LEN,
                  min_cover: float = CONT_MIN_COVER) -> float:
    """a、b 一个是另一个的完整子串 → 1.0，否则 0.0。"""
    if not a or not b or a == b:
        return 0.0
    short, long = (a, b) if len(a) <= len(b) else (b, a)
    ls, ll = len(short), len(long)
    if ls < min_len:
        return 0.0
    if ls < CONT_FREE_LEN and ls / ll < min_cover:
        return 0.0
    return 1.0 if short in long else 0.0


def _ngrams(s: str, n: int) -> list[str]:
    """去重后的定长片段列表。"""
    if n <= 0 or len(s) < n:
        return []
    if n == 1:
        return list(dict.fromkeys(s))
    return list(dict.fromkeys(s[i:i + n] for i in range(len(s) - n + 1)))


def longest_run(a: str, b: str) -> int:
    """最长连续公共片段长度：字符/汉字/数字一视同仁，逐字比较。

    「华信通信华南省分公司业务数字化平台系统」vs「业务数字化平台」→ 7。
    """
    if not a or not b:
        return 0
    if len(a) > len(b):
        a, b = b, a
    la = len(a)
    pos: dict[str, list[int]] = {}
    for i, ch in enumerate(a):
        pos.setdefault(ch, []).append(i)
    prev = [0] * (la + 1)
    best = 0
    for ch in b:
        cur = [0] * (la + 1)
        for i in pos.get(ch, ()):
            v = prev[i] + 1
            cur[i + 1] = v
            if v > best:
                best = v
        prev = cur
    return best


def edge_run(a: str, b: str) -> int:
    """最长且「贴边」的连续公共片段：片段必须触及任一侧的开头或结尾。

    被两侧差异夹在中间的公共段不计入 —— 例如
        「项目甲-临江市青松区-业务平台」vs「项目乙-临江市青松区-归档系统」
    中间那段地址两侧都不同，靠它判成同一条是错的。
    """
    if not a or not b:
        return 0
    la, lb = len(a), len(b)
    if la > lb:
        a, b, la, lb = b, a, lb, la
    pos: dict[str, list[int]] = {}
    for i, ch in enumerate(a):
        pos.setdefault(ch, []).append(i)
    prev = [0] * (la + 1)
    best = 0
    for j, ch in enumerate(b):
        cur = [0] * (la + 1)
        row = pos.get(ch)
        if row:
            for i in row:
                v = prev[i] + 1
                cur[i + 1] = v
                if v > best and (i + 1 - v == 0 or j + 1 - v == 0
                                 or i + 1 == la or j + 1 == lb):
                    best = v
        prev = cur
    return best


def aligned_run(a: str, b: str, need: int = 0) -> int:
    """有效连续片段的长度：忽略两侧共同的「头」和「尾」，只看业务差异段。

    业务名常写成「公司名 + 业务名」或「业务名 + 地址」，公共的头尾是噪声，
    再长也不能作为匹配依据 —— 否则
        「华信通信华南省分公司业务数字化平台系统」
        「华信通信华南省分公司归档文件系统」
    会因为在「华信通信华南省分公司」上连续相同而被判成同一条。

    公共部分可能出现在开头，也可能出现在结尾，还可能带括号注释，所以头、尾
    都要剥，而不是只剥开头。

    剥离规则：
    - 共同开头：只要双方在该段之后都还有内容就剥。
    - 共同结尾：以括号注释收尾的直接剥；否则剥掉的部分不能超过剩余主体，
      免得把「…分公司计费系统」这种真正的业务匹配段当成噪声。
    - 剥完只剩一两个字（甲/乙、A/B、第1/第2、v1/v2）→ 判不同，返回 0。
    - 一方本身就是另一方的一部分（包含关系）→ 不剥离，照常比较。
    """
    if not a or not b:
        return 0
    la, lb = len(a), len(b)
    limit = min(la, lb)

    i = 0
    while i < limit and a[i] == b[i]:
        i += 1
    j = 0
    while j < limit - i and a[la - 1 - j] == b[lb - 1 - j]:
        j += 1

    if i + j >= limit:                       # 头尾吃光短串 → 包含 / 相等关系
        return longest_run(a, b)
    if la - i - j <= KEY_DIFF_MAX and lb - i - j <= KEY_DIFF_MAX:
        return 0                             # 剥完只剩一两个字 → 差异就是关键字
    if j and a[la - 1] not in ANNOT_TAIL and j >= limit - i - j:
        j = 0                                # 公共尾部不比主体短 → 更像业务名，不当噪声剥

    a2 = a[i:la - j] if j else a[i:]
    b2 = b[i:lb - j] if j else b[i:]
    if need and min(len(a2), len(b2)) < need:
        return 0
    return edge_run(a2, b2)


def fuzzy_map(left_keys: list[str], right_keys: list[str], threshold: float,
              allowed: set[int] | None = None, progress=None,
              contain: bool = True, min_run: int = 0) -> dict[int, int]:
    """left 行号 -> right 行号。

    三档判定，优先级从高到低：
    1. 精确相同（绝大多数行走这条）
    2. min_run >= 2 时：最长连续公共片段 >= min_run 即命中（界面「精度设置」）
    3. 否则按相似度阈值；contain=True 时再加「短名整段出现在长名里」
    """
    exact: dict[str, int] = {}
    for i, k in enumerate(right_keys):
        if k and k not in exact:
            exact[k] = i

    mapping: dict[int, int] = {}
    todo: list[int] = []
    for i, k in enumerate(left_keys):
        if not k:
            continue
        j = exact.get(k)
        if j is not None and (allowed is None or j in allowed):
            mapping[i] = j
        else:
            todo.append(i)

    if not todo:
        return mapping

    use_run = int(min_run or 0) >= 2
    run_need = max(2, int(min_run or 0))

    inv: dict[str, list[int]] = defaultdict(list)
    by_len: dict[int, list[int]] = defaultdict(list)
    gram_inv: dict[str, list[int]] = defaultdict(list)   # 全 bigram，供「包含匹配」
    run_inv: dict[str, list[int]] = defaultdict(list)    # 长度=精度的片段，供「连续 N 字」

    for j, k in enumerate(right_keys):
        if not k or (allowed is not None and j not in allowed):
            continue
        for g in _probe_keys(k):
            inv[g].append(j)
        by_len[len(k)].append(j)
        if contain and len(k) >= CONT_MIN_LEN:
            for g in _grams(k):
                gram_inv[g].append(j)
        if use_run and len(k) >= run_need:
            for g in _ngrams(k, run_need):
                run_inv[g].append(j)

    def _run_hit(k: str) -> int:
        """连续相同字符达到精度的最优右行。

        召回靠「长度 = 精度」的片段倒排：有 N 连串相同，必然共享 N-gram，
        所以不会漏；再对少量候选真正算一次最长连续片段，避免逐对 DP 平方级。
        比对时跳过双方共同的开头（公司名等），只看差异部分，见 aligned_run()。
        """
        if not run_inv or len(k) < run_need:
            return -1
        grams = _ngrams(k, run_need)
        posts = sorted(((len(v), g) for g, v in
                        ((g, run_inv.get(g, ())) for g in grams) if v),
                       key=lambda x: x[0])
        if not posts:
            return -1
        # 共享的片段越多，说明重叠越长（先按这个粗排）
        cnt: dict[int, int] = {}
        for _size, g in posts:
            for j in run_inv[g]:
                cnt[j] = cnt.get(j, 0) + 1
            if len(cnt) >= RUN_MAX_CAND:
                break
        ranked = sorted(cnt.items(), key=lambda kv: (-kv[1], -len(right_keys[kv[0]])))
        best_j, best_rank = -1, (0, 0)
        for j, _hits in ranked[:RUN_VERIFY]:
            rk = right_keys[j]
            run = aligned_run(k, rk, need=run_need)
            if run < run_need:
                continue
            rank = (run, min(len(k), len(rk)))
            if rank > best_rank:
                best_rank, best_j = rank, j
                if run >= len(k):           # 整条被包含，不可能更好
                    break
        return best_j

    def _contain_hit(k: str) -> int:
        """在右键里找被 k 包含 / 包含 k 的那一条，取最具体的。"""
        if len(k) < CONT_MIN_LEN or not gram_inv:
            return -1
        posts = sorted(((len(v), g) for g, v in
                        ((g, gram_inv.get(g, ())) for g in _grams(k))
                        if v and len(v) <= CONT_MAX_POST),
                       key=lambda x: x[0])
        if not posts:
            return -1
        cands: set[int] = set()
        for _size, g in posts:
            cands.update(gram_inv[g])
            if len(cands) > CONT_MAX_POST:
                break
        best_j, best_rank = -1, (0, 0.0)
        for j in cands:
            rk = right_keys[j]
            if contain_score(k, rk) <= 0:
                continue
            short_n = min(len(k), len(rk))
            rank = (short_n, short_n / max(len(k), len(rk)))
            if rank > best_rank:            # 短串越长越具体，其次覆盖率越高
                best_rank, best_j = rank, j
        return best_j

    def _similar_hit(k: str) -> int:
        lk = len(k)
        lo, hi = max(1, int(lk * 0.7)), int(lk * 1.45) + 1
        cand: set[int] = set()
        posts = sorted(((len(v), g) for g, v in
                        ((g, inv.get(g, ())) for g in _probe_keys(k)) if v),
                       key=lambda x: x[0])
        for _size, g in posts[:2]:
            cand.update(inv[g])
        if len(cand) > 600:
            cand = set(inv[posts[0][1]])
        if not cand:
            for ln in range(lo, hi + 1):
                cand.update(by_len.get(ln, ()))
        best_j, best_s = -1, threshold
        for j in cand:
            if not (lo <= len(right_keys[j]) <= hi):
                continue
            s = similarity(k, right_keys[j])
            if s > best_s:
                best_s, best_j = s, j
        return best_j

    memo: dict[str, int] = {}
    total = len(todo)
    for n, i in enumerate(todo, 1):
        k = left_keys[i]
        j = memo.get(k, -2)
        if j == -2:
            if use_run:
                # 精度模式只认「连续 N 字相同」，不被包含匹配放宽
                j = _run_hit(k)
            else:
                j = _contain_hit(k) if contain else -1
                if j < 0:
                    j = _similar_hit(k)
            memo[k] = j
        if j >= 0:
            mapping[i] = j
        if progress and (n % 200 == 0 or n == total):
            progress(n, total)
    return mapping


# ---------------------------------------------------------------- 主流程

def _rename_right_cols(right: pd.DataFrame, tname: str, taken: set[str]) -> dict:
    out = {}
    for c in right.columns:
        base = str(c)
        name = base
        if name in taken:
            name = f"{base}({tname})"
            k = 2
            while name in taken:
                name = f"{base}({tname}){k}"
                k += 1
        taken.add(name)
        out[c] = name
    return out


def _bfs_order(n: int, conds: list[Condition]) -> list[int]:
    adj = defaultdict(set)
    for c in conds:
        adj[c.left_table].add(c.right_table)
        adj[c.right_table].add(c.left_table)
    seen, order, queue = {0}, [0], [0]
    while queue:
        cur = queue.pop(0)
        for nx in sorted(adj[cur]):
            if nx not in seen:
                seen.add(nx)
                order.append(nx)
                queue.append(nx)
    return order


def _cond_pairs(conds: list[Condition], ti: int, placed: set[int],
                origin: dict) -> list[tuple[Condition, list[str]]]:
    """取本表与已接入表之间的条件，统一成 (条件, 已接入侧列名列表)。"""
    out = []
    for c in conds:
        if c.right_table == ti and c.left_table in placed:
            cols = [origin.get((c.left_table, x)) for x in c.left_cols]
            if all(cols):
                out.append((c, cols))
        elif c.left_table == ti and c.right_table in placed:
            cols = [origin.get((c.right_table, x)) for x in c.right_cols]
            if all(cols):
                out.append((c, cols))
    return out


def merge_tables(tables: list[dict], conditions: list[Condition],
                 mode: str = "left", dup: str = "first",
                 opts: dict | None = None, threshold: float = 0.85,
                 progress=None, contain: bool = True) -> MergeResult:
    """tables: [{"name": str, "df": DataFrame}]，第 0 张为基准表。

    mode: "left"  基准表行数不动，右表匹配不到填空（默认）
          "inner" 只保留所有表都匹配上的行
    dup : "first" 右表同键多行只取第一条，行数不膨胀（默认）
          "expand" 1:N 正常展开
    contain: 模糊条件里是否启用「包含即匹配」（短名完整出现在长名里算命中）
    """
    if len(tables) < 2:
        raise ValueError("至少需要 2 张表才能合并。")
    if not conditions:
        raise ValueError("还没有配置关联条件。")

    n = len(tables)
    conds = [c.normalized(n) for c in conditions]
    order = _bfs_order(n, conds)
    warnings: list[str] = []

    if len(order) == 1:
        raise ValueError(
            "没有任何一张表通过条件连到基准表「%s」。\n\n"
            "请检查条件里选中的表与字段是否都属于已勾选的表，"
            "或点「自动配条件」让工具连线。" % tables[0]["name"])
    if len(order) != n:
        # 用户常常整份工作簿勾选进来，某些 Sheet 并不需要参与合并。
        # 直接跳过并提示，不要因为一张表没连上就中断整次合并。
        drop = [tables[i]["name"] for i in range(n) if i not in set(order)]
        warnings.append(
            "以下表没有配置条件，未连到基准表，本次已跳过：\n  "
            + "\n  ".join(drop)
            + "\n（如需参与合并，请为它们各加一条条件）")

    live = len(order)
    o = opts or {}
    stats: list[dict] = [{"name": tables[0]["name"], "total": len(tables[0]["df"]),
                          "matched": len(tables[0]["df"]), "unmatched": 0}]
    if progress:
        progress("准备合并…", 0, live)

    base = tables[0]["df"].reset_index(drop=True).copy()
    merged = base.copy()
    merged[IDX] = range(len(merged))
    flags: dict[int, list[bool]] = {0: [True] * len(merged)}

    taken = {str(c) for c in merged.columns}
    col_map = {str(c): tables[0]["name"] for c in base.columns}
    origin = {(0, str(c)): str(c) for c in base.columns}

    # 归一化缓存：同一个左列在 100 张表里会被反复当连接键，只算一次。
    # 仅在 dup=="first" 时有效（行序、行数不变）。
    norm_cache: dict[str, list[str]] = {}

    def _left_norm(col: str) -> list[str]:
        if dup != "first":
            return norm_series(merged[col], o).tolist()
        v = norm_cache.get(col)
        if v is None:
            v = norm_series(merged[col], o).tolist()
            norm_cache[col] = v
        return v

    def _left_key(cols: list[str]) -> list:
        return _join_parts([_left_norm(c) for c in cols if c])

    for step, ti in enumerate(order[1:], 1):
        right = tables[ti]["df"].reset_index(drop=True)
        tname = tables[ti]["name"]
        if progress:
            progress(f"接入「{tname}」…", step, live)

        pairs = _cond_pairs(conds, ti, set(order[:step]), origin)
        if not pairs:
            warnings.append(f"表「{tname}」没有可用的连接条件，已跳过（列未接入）。")
            continue

        # 复合键：所有精确条件合并成一个 AND 键；模糊条件单独处理后再校验精确键
        exact_pairs = [(c, lc) for c, lc in pairs if c.match != "fuzzy"]
        fuzzy_pairs = [(c, lc) for c, lc in pairs if c.match == "fuzzy"]

        def _right_cols(c: Condition) -> list[str]:
            return c.right_cols if c.right_table == ti else c.left_cols

        exact_lcols = [x for _, lc in exact_pairs for x in lc]
        exact_rcols = [x for c, _ in exact_pairs for x in _right_cols(c)]

        lut: dict[str, list[int]] = defaultdict(list)
        if exact_pairs:
            rkey = key_series(right, exact_rcols, o)
            for j, k in enumerate(rkey.tolist()):
                if k:
                    lut[k].append(j)

        # 每个左行得到右行号（-1 未命中）；用纯 list 构建，避免逐行 iat 赋值
        if fuzzy_pairs:
            c, lcols = fuzzy_pairs[0]
            lkey = _left_key([x for x in lcols if x])
            rkey = key_series(right, _right_cols(c), o).tolist()
            allowed = None
            if exact_pairs:
                elkey = _left_key(exact_lcols)
                allowed = set()
                for k in elkey:
                    if k:
                        allowed.update(lut.get(k, ()))
            th = c.threshold or threshold
            fmap = fuzzy_map(lkey, rkey, th, allowed, contain=contain,
                             min_run=int(c.min_run or 0),
                             progress=(lambda d, t, _n=tname:
                                       progress(f"模糊匹配「{_n}」：{d}/{t}", d, t))
                             if progress else None)
            row_list = [fmap.get(i, -1) for i in range(len(merged))]
        else:
            elkey = _left_key(exact_lcols)
            row_list = []
            for k in elkey:
                hits = lut.get(k) if k else None
                row_list.append(hits[0] if hits else -1)
        row_match = pd.Series(row_list, dtype="int64")

        # 未命中的左行，给一次诊断提示（只针对精确条件）
        miss = sum(1 for x in row_list if x < 0)
        if miss == len(merged) and exact_pairs:
            sample_r = key_series(right, exact_rcols, o).dropna().head(3).tolist()
            sample_l = [x for x in elkey if x][:3]
            warnings.append(
                f"表「{tname}」一行都没匹配上。\n"
                f"  已合并侧示例 → {'、'.join(sample_l) or '（全空）'}\n"
                f"  本表示例     → {'、'.join(sample_r) or '（全空）'}\n"
                f"  请核对两侧字段，或把匹配方式改成「模糊」。")

        hit = row_match >= 0
        # 右表的连接键列若与已合并侧同名列重复，直接跳过（值本来就相等，避免 100 表时
        # 出现 100 个「编号(表xxx)」垃圾列）；不同名或模糊匹配置信度低时保留原值。
        skip = set()
        if exact_pairs:
            for c, _lc in exact_pairs:
                for rc in _right_cols(c):
                    if str(rc) in taken:
                        skip.add(rc)
        keep_idx = [i for i, c in enumerate(right.columns) if c not in skip]
        right_keep = right.iloc[:, keep_idx]
        rename = _rename_right_cols(right_keep, tname, taken)

        if dup == "expand" and not fuzzy_pairs:
            left_pos, right_pos = [], []
            for i in range(len(merged)):
                if row_match.iat[i] >= 0:
                    for j in lut[elkey[i]]:
                        left_pos.append(i)
                        right_pos.append(j)
                else:
                    left_pos.append(i)
                    right_pos.append(-1)
            new_merged = merged.iloc[left_pos].reset_index(drop=True)
            add = right_keep.reindex(right_pos).reset_index(drop=True)
            add.columns = [rename[c] for c in right_keep.columns]
            merged = pd.concat([new_merged, add], axis=1)
            flags[ti] = [r >= 0 for r in right_pos]
        else:
            add = right_keep.reindex(row_match.tolist()).reset_index(drop=True)
            add.columns = [rename[c] for c in right_keep.columns]
            merged = pd.concat([merged, add], axis=1)
            flags[ti] = hit.tolist()

        for oc, nc in rename.items():
            origin[(ti, str(oc))] = nc
            col_map[nc] = tname
        for rc in skip:
            # 被跳过的键列指回已合并侧的列，供后续链式条件继续使用
            origin[(ti, str(rc))] = str(rc)

        matched = int(hit.sum())
        stats.append({"name": tname, "total": len(right), "matched": matched,
                      "unmatched": len(right) - matched})
        if matched == 0:
            warnings.append(f"表「{tname}」匹配 0 行：列已全部保留，值留空。")

    if mode == "inner":
        import numpy as np
        mask = np.ones(len(merged), dtype=bool)
        for t in range(n):
            arr = flags.get(t)
            mask &= np.array(arr, dtype=bool) if arr is not None else np.zeros(len(merged), dtype=bool)
        merged = merged[mask]

    drop_cols = {c for c in merged.columns
                 if c == IDX or str(c).startswith("__hit")}
    ordered: list[str] = [str(c) for c in base.columns]
    seen = set(ordered)
    for (t_idx, _oc), mc in origin.items():
        if mc not in seen and mc not in drop_cols:
            ordered.append(mc)
            seen.add(mc)
    rest = [c for c in merged.columns if c not in seen and c not in drop_cols]
    merged = merged[ordered + rest].reset_index(drop=True)

    return MergeResult(df=merged, col_map=col_map, stats=stats,
                       warnings=warnings, mode=mode)


# ---------------------------------------------------------------- 自动配条件

def _sample_set(series, opts: dict, limit: int = 400) -> set[str]:
    vals = norm_series(series.dropna(), opts).tolist() if len(series) else []
    s = set()
    for v in vals[:limit]:
        if v:
            s.add(v)
    return s


def suggest_conditions(tables: list[dict], opts: dict | None = None,
                       min_overlap: float = 0.3) -> list[Condition]:
    """给多表场景自动配条件：每张表挑与已接入表重合度最高的字段对。

    100 张表手工点 99 条条件不现实，这里按「列名相似 + 取值交集占比」打分。
    """
    o = opts or {}
    if len(tables) < 2:
        return []
    conds: list[Condition] = []
    placed = [0]
    cache: dict[tuple[int, str], set[str]] = {}

    def vals(ti: int, col: str) -> set[str]:
        key = (ti, col)
        if key not in cache:
            cache[key] = _sample_set(tables[ti]["df"][col], o)
        return cache[key]

    for ti in range(1, len(tables)):
        best = None
        tdf = tables[ti]["df"]
        for src in placed:
            sdf = tables[src]["df"]
            for cb in sdf.columns:
                sb = vals(src, str(cb))
                if not sb:
                    continue
                for ci in tdf.columns:
                    sc = vals(ti, str(ci))
                    if not sc:
                        continue
                    inter = len(sb & sc)
                    if not inter:
                        continue
                    overlap = inter / min(len(sb), len(sc))
                    name_bonus = 0.25 if norm_text(cb) == norm_text(ci) else 0.0
                    score = overlap + name_bonus
                    if overlap >= min_overlap and (best is None or score > best[0]):
                        best = (score, src, str(cb), str(ci))
        if best:
            _s, src, cb, ci = best
            conds.append(Condition(src, [cb], ti, [ci]))
            placed.append(ti)
    return conds
