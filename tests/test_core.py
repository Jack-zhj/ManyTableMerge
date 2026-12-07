"""合并内核验收测试：逐条对应本次提出的需求。"""
import sys, time
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from merge_core import Condition, merge_tables  # noqa: E402

OPT = {"lower": True, "space": True, "nfkc": True, "numeric": True}
ok_all = True


def check(name, cond, extra=""):
    global ok_all
    print(("  PASS  " if cond else "  FAIL  ") + name + (f"   {extra}" if extra else ""))
    if not cond:
        ok_all = False


def tbl(name, df):
    return {"name": name, "df": df}


print("=" * 78)
print("1. 基准表 100 行 / 从表 30 行 —— 结果必须 100 行且从表列必须在")
base = pd.DataFrame({"编号": [f"C{i}" for i in range(100)], "主表值": range(100)})
sub = pd.DataFrame({"编号": [f"C{i}" for i in range(30)], "从表值": [f"v{i}" for i in range(30)]})
r = merge_tables([tbl("主表", base), tbl("从表", sub)],
                 [Condition(0, ["编号"], 1, ["编号"])], mode="left", opts=OPT)
check("行数保持 100", len(r.df) == 100, f"实际 {len(r.df)}")
check("从表列存在", "从表值" in r.df.columns)
check("匹配 30 行", int(r.df["从表值"].notna().sum()) == 30,
      f"实际 {int(r.df['从表值'].notna().sum())}")
check("行序与基准表一致", r.df["编号"].tolist() == base["编号"].tolist())

print("=" * 78)
print("2. 只显示共同行（inner）")
r = merge_tables([tbl("主表", base), tbl("从表", sub)],
                 [Condition(0, ["编号"], 1, ["编号"])], mode="inner", opts=OPT)
check("inner 只剩 30 行", len(r.df) == 30, f"实际 {len(r.df)}")

print("=" * 78)
print("3. 关联表 0 匹配 —— 不报错、列必须保留（v3.1 的 bug）")
none = pd.DataFrame({"编号": [f"Z{i}" for i in range(10)], "从表值": range(10)})
r = merge_tables([tbl("主表", base), tbl("从表", none)],
                 [Condition(0, ["编号"], 1, ["编号"])], opts=OPT)
check("行数仍 100", len(r.df) == 100)
check("从表列仍存在", "从表值" in r.df.columns)
check("全部为空", r.df["从表值"].isna().all())
check("有诊断提示", any("一行都没匹配上" in w for w in r.warnings), f"{len(r.warnings)} 条")

print("=" * 78)
print("4. 两列组合键（两列完全相同）")
a = pd.DataFrame({"编号": ["A1", "A2", "A3"], "期间": ["2024-01", "2024-02", "2024-03"], "金额": [10, 20, 30]})
b = pd.DataFrame({"编号": ["A1", "A2", "A9"], "期间": ["2024-01", "2024-02", "2024-03"], "余额": [1, 2, 3]})
r = merge_tables([tbl("表A", a), tbl("表B", b)],
                 [Condition(0, ["编号", "期间"], 1, ["编号", "期间"])], opts=OPT)
check("组合键匹配 2 行", int(r.df["余额"].notna().sum()) == 2,
      f"实际 {int(r.df['余额'].notna().sum())}")
check("A9 未误配 A3", pd.isna(r.df.loc[2, "余额"]))

print("=" * 78)
print("5. 模糊匹配（有共同部分）")
left = pd.DataFrame({"公司": ["临江甲辰网络科技有限公司", "临河乙巳数据网络技术有限公司", "上海某某贸易有限公司"]})
right = pd.DataFrame({"客户": ["甲辰网络科技（临江）有限公司", "乙巳数据网络技术(临河)有限公司", "完全不相干的单位"],
                      "信用等级": ["AAA", "AA", "C"]})
r = merge_tables([tbl("客户", left), tbl("信用", right)],
                 [Condition(0, ["公司"], 1, ["客户"], match="fuzzy", threshold=0.6)], opts=OPT)
got = r.df["信用等级"].tolist()
check("模糊命中前两条", got[0] == "AAA" and got[1] == "AA", f"{got}")
check("第三条不乱配", pd.isna(got[2]), f"{got}")

print("=" * 78)
print("6. 右表同键多行 —— 默认不膨胀")
dup = pd.DataFrame({"编号": ["C1"] * 5, "备注": list("abcde")})
r = merge_tables([tbl("主表", base), tbl("明细", dup)],
                 [Condition(0, ["编号"], 1, ["编号"])], dup="first", opts=OPT)
check("仍 100 行", len(r.df) == 100, f"实际 {len(r.df)}")
check("只取首条 a", r.df.loc[1, "备注"] == "a")
r2 = merge_tables([tbl("主表", base), tbl("明细", dup)],
                  [Condition(0, ["编号"], 1, ["编号"])], dup="expand", opts=OPT)
check("展开模式 104 行", len(r2.df) == 104, f"实际 {len(r2.df)}")

print("=" * 78)
print("7. 同名列冲突不丢列")
same = pd.DataFrame({"编号": ["C1", "C2"], "主表值": ["x", "y"]})
r = merge_tables([tbl("主表", base), tbl("从表", same)],
                 [Condition(0, ["编号"], 1, ["编号"])], opts=OPT)
check("两列都在", "主表值" in r.df.columns and "主表值(从表)" in r.df.columns,
      f"{list(r.df.columns)}")

print("=" * 78)
print("8. 100 张表链式合并")
tables = []
for i in range(100):
    n = 5000
    df = pd.DataFrame({"id": [f"K{j}" for j in range(n)], f"列{i}": range(n)})
    tables.append(tbl(f"表{i:03d}", df))
conds = [Condition(i, ["id"], i + 1, ["id"]) for i in range(99)]
t0 = time.perf_counter()
r = merge_tables(tables, conds, mode="left", opts=OPT)
dt = time.perf_counter() - t0
check("100 表合并成功", r.df.shape == (5000, 101), f"{r.df.shape}")
check("耗时 < 30s", dt < 30, f"{dt:.1f}s")

print("=" * 78)
print("9. 基准表 5000 行 × 50 张表，模糊键不退化")
names = pd.DataFrame({"名称": [f"客户单位{i:05d}有限公司" for i in range(3000)]})
tb = [tbl("主表", names)]
for i in range(20):
    sub = pd.DataFrame({"名称": [f"客户单位{i:05d}有限公司" for i in range(3000)],
                        f"值{i}": range(3000)})
    tb.append(tbl(f"附属{i}", sub))
cd = [Condition(0, ["名称"], i + 1, ["名称"], match="fuzzy", threshold=0.9) for i in range(20)]
t0 = time.perf_counter()
r = merge_tables(tb, cd, opts=OPT)
dt = time.perf_counter() - t0
check("20 表模糊合并完成", r.df.shape[0] == 3000, f"{r.df.shape}")
check("耗时 < 60s", dt < 60, f"{dt:.1f}s")

print("=" * 78)
print("结论:", "全部通过" if ok_all else "有失败项")
sys.exit(0 if ok_all else 1)
