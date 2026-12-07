"""包含匹配验收：短名完整出现在长名里也算同一条（含防误配闸门）。"""
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

import pandas as pd

from merge_core import Condition, contain_score, fuzzy_map, merge_tables

OPT = {"lower": True, "space": True, "nfkc": True, "numeric": True}
ok = True


def check(tag, cond, extra=""):
    global ok
    print(f"  {'PASS' if cond else 'FAIL'}  {tag}  {extra}")
    if not cond:
        ok = False


def title(s):
    print("\n" + "=" * 70)
    print(s)


# ------------------------------------------------------------ 用户原例
title("1. 用户原例：长名 vs 短名")
A = pd.DataFrame({"系统名称": ["华信通信华南省分公司业务数字化平台系统",
                        "远通通信东江分公司计费系统",
                        "国能电力北方省电力集团营销系统"],
                  "A值": ["a1", "a2", "a3"]})
B = pd.DataFrame({"业务系统名称": ["业务数字化平台", "计费系统", "不相关的系统"],
                  "B值": ["b1", "b2", "b3"]})
conds = [Condition(0, ["系统名称"], 1, ["业务系统名称"], "fuzzy", "all", 0.85)]
res = merge_tables([{"name": "A", "df": A}, {"name": "B", "df": B}], conds, opts=OPT)
print(res.df[["系统名称", "A值", "B值"]].to_string(index=False))
check("基准表 3 行不动", len(res.df) == 3, f"{len(res.df)}")
check("「业务数字化平台」关联上了", res.df.loc[0, "B值"] == "b1")
check("「计费系统」关联上了", res.df.loc[1, "B值"] == "b2")
check("不相干的行留空", pd.isna(res.df.loc[2, "B值"]))

# ------------------------------------------------------------ 反向
title("2. 反向：基准表短、关联表长")
A2 = pd.DataFrame({"系统名称": ["业务数字化平台"]})
B2 = pd.DataFrame({"业务系统名称": ["华信通信华南省分公司业务数字化平台系统"], "B值": ["hit"]})
r2 = merge_tables([{"name": "A", "df": A2}, {"name": "B", "df": B2}], conds, opts=OPT)
check("反向也能对上", r2.df.loc[0, "B值"] == "hit")

# ------------------------------------------------------------ 闸门
title("3. 防误配：泛词、占比过低、开关关闭")
check("两字泛词不参与（系统）", contain_score("华信通信华南省分公司业务数字化平台系统", "系统") == 0.0)
check("四字但占比过低不参与（平台系统 4/19 = 21%）",
      contain_score("华信通信华南省分公司业务数字化平台系统", "平台系统") == 0.0)
check("六字以上不受占比限制（业务数字化平台系统）",
      contain_score("华信通信华南省分公司业务数字化平台系统", "业务数字化平台系统") == 1.0)
check("占比 25% 以上可命中（业务数字化平台 7/19 = 37%）",
      contain_score("华信通信华南省分公司业务数字化平台系统", "业务数字化平台") == 1.0)
check("只是字面相近不算包含",
      contain_score("华信通信华南省分公司业务数字化平台系统", "业务数字平台") == 0.0)

off = merge_tables([{"name": "A", "df": A}, {"name": "B", "df": B}], conds,
                   opts=OPT, contain=False)
print("  关闭包含匹配后:", off.df["B值"].tolist())
check("关掉开关就不匹配（回到纯相似度）",
      off.df["B值"].isna().all())

# ------------------------------------------------------------ 多个候选取最具体
title("4. 多个包含候选：取最具体的那个")
A3 = pd.DataFrame({"系统名称": ["华信通信华南省分公司业务数字化平台系统"]})
B3 = pd.DataFrame({"业务系统名称": ["业务数字化平台", "数字化平台"], "B值": ["长的", "短的"]})
r3 = merge_tables([{"name": "A", "df": A3}, {"name": "B", "df": B3}], conds, opts=OPT)
check("取更具体的「业务数字化平台」", r3.df.loc[0, "B值"] == "长的",
      f"{r3.df.loc[0, 'B值']}")

# ------------------------------------------------------------ 行数语义不变
title("5. 行数语义：主表 100 行、从表 30 行")
left = pd.DataFrame({"名": [f"华信通信华南省分公司第{i}业务平台系统" for i in range(100)]})
right = pd.DataFrame({"名": [f"第{i}业务平台" for i in range(30)], "值": range(30)})
c5 = [Condition(0, ["名"], 1, ["名"], "fuzzy", "all", 0.85)]
r5 = merge_tables([{"name": "L", "df": left}, {"name": "R", "df": right}], c5, opts=OPT)
check("结果仍 100 行", len(r5.df) == 100, f"{len(r5.df)}")
check("30 行取到值", int(r5.df["值"].notna().sum()) == 30, f"{r5.df['值'].notna().sum()}")

# ------------------------------------------------------------ 性能
title("6. 性能：5000×5000 打开包含匹配")
lk = [f"甲科技有限公司第{i}分公司".lower() for i in range(5000)]
rk = [f"甲科技有限公司第{i}分部".lower() for i in range(5000)]
t = time.perf_counter()
mp = fuzzy_map(lk, rk, 0.8, contain=True)
d1 = time.perf_counter() - t
t = time.perf_counter()
mp2 = fuzzy_map(lk, rk, 0.8, contain=False)
d2 = time.perf_counter() - t
print(f"  含包含匹配 {d1:.2f}s（命中 {len(mp)}） / 关闭 {d2:.2f}s（命中 {len(mp2)}）")
check("速度仍可用（< 30s）", d1 < 30, f"{d1:.2f}s")
check("命中数没有被包含规则破坏", len(mp) == len(mp2), f"{len(mp)} vs {len(mp2)}")

print("\n" + "=" * 70)
print("结论:", "全部通过" if ok else "存在失败")
sys.exit(0 if ok else 1)
