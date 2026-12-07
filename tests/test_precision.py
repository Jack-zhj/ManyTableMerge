"""精度设置验收：连续 N 个字符相同（N=2..11），汉字/字母/数字混排都算。"""
import os
import sys
import tempfile
import time
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

import pandas as pd

from merge_core import Condition, fuzzy_map, longest_run, merge_tables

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


title("1. 最长连续公共片段")
cases = [
    ("华信通信华南省分公司业务数字化平台系统", "业务数字化平台", 7),
    ("华信通信华南省分公司业务数字化平台系统", "业务数字平台", 4),   # 业务数字 4 连
    ("ABC123华信通信", "123华信", 5),                              # 数字+汉字混排
    ("客户编号A001", "编号a001", 6),                                # 大小写归一后 6 连
    ("完全无关的两个名字", "另起炉灶", 0),
]
for a, b, want in cases:
    got = longest_run(a.lower(), b.lower())
    check(f"「{a}」vs「{b}」= {want}", got == want, f"实际 {got}")

title("2. 10 档精度边界（用 7 连的名字逐个档位试）")
L = ["华信通信华南省分公司业务数字化平台系统"]
R = ["业务数字化平台"]
for level in range(1, 11):
    need = level + 1
    hit = bool(fuzzy_map(L, R, 0.85, min_run=need))
    want = need <= 7
    check(f"{level} 级（连续 {need} 字）→ {'命中' if want else '不命中'}", hit == want,
          f"实际 {'命中' if hit else '不命中'}")

title("3. 每一档都能命中「刚好 N 连」的一对")
for need in range(2, 12):
    core = "甲乙丙丁戊己庚辛壬癸子丑"[:need]          # 长度 = need
    left = [f"前缀{core}"]
    right = [f"别的{core}"]
    hit = bool(fuzzy_map(left, right, 0.85, min_run=need))
    miss = bool(fuzzy_map(left, right, 0.85, min_run=need + 1))
    check(f"连续 {need} 字：本级命中 / 高一级不命中", hit and not miss,
          f"{hit} / {miss}")

title("4. 走完整合并流程（用户原例，6 级）")
A = pd.DataFrame({"系统名称": ["华信通信华南省分公司业务数字化平台系统",
                        "远通通信东江分公司计费系统",
                        "国能电力北方省电力集团营销系统"],
                  "A值": ["a1", "a2", "a3"]})
B = pd.DataFrame({"业务系统名称": ["业务数字化平台", "计费系统", "不相关"],
                  "B值": ["b1", "b2", "b3"]})
# 2 连时「系统」两个字也会撞上（这是 1 级最宽松的必然结果），4 连才只认「计费系统」
for need, want in ((2, 3), (3, 2), (4, 2), (5, 1), (8, 0)):
    c = [Condition(0, ["系统名称"], 1, ["业务系统名称"], "fuzzy", "all", 0.85, need)]
    res = merge_tables([{"name": "A", "df": A}, {"name": "B", "df": B}], c, opts=OPT)
    got = int(res.df["B值"].notna().sum())
    check(f"连续 {need} 字 → 命中 {want} 行", got == want and len(res.df) == 3,
          f"命中 {got} / 总行 {len(res.df)}")

title("5. 泛词不会再吞行（2 连也要求连续性）")
A2 = pd.DataFrame({"名称": ["甲系统集成", "乙平台建设", "丙网络工程"]})
B2 = pd.DataFrame({"名称": ["系统", "平台", "网络"], "值": [1, 2, 3]})
c5 = [Condition(0, ["名称"], 1, ["名称"], "fuzzy", "all", 0.85, 3)]   # 连续 3 字
r5 = merge_tables([{"name": "A", "df": A2}, {"name": "B", "df": B2}], c5, opts=OPT)
check("2 字泛词在 3 级（连续 3 字）下不匹配", int(r5.df["值"].notna().sum()) == 0,
      f"命中 {int(r5.df['值'].notna().sum())}")
r5b = merge_tables([{"name": "A", "df": A2}, {"name": "B", "df": B2}],
                   [Condition(0, ["名称"], 1, ["名称"], "fuzzy", "all", 0.85, 2)], opts=OPT)
check("1 级（2 连）时这些泛词才会命中", int(r5b.df["值"].notna().sum()) == 3,
      f"命中 {int(r5b.df['值'].notna().sum())}")

title("6. 性能（5000 × 5000，同前缀公司名）")
lk = [f"甲科技有限公司第{i}分公司".lower() for i in range(5000)]
rk = [f"甲科技有限公司第{i}分部".lower() for i in range(5000)]
for need in (2, 6, 11):
    t = time.perf_counter()
    mp = fuzzy_map(lk, rk, 0.8, min_run=need)
    d = time.perf_counter() - t
    print(f"  连续 {need} 字：{d:.2f}s 命中 {len(mp)}")
    check(f"连续 {need} 字耗时 < 40s", d < 40, f"{d:.2f}s")

title("7. 界面：精度下拉 10 档")
from PyQt5.QtWidgets import QApplication

import excel_io
import ui_main

app = QApplication.instance() or QApplication(sys.argv)
tmp = Path(tempfile.mkdtemp())
pa, pb = tmp / "a.xlsx", tmp / "b.xlsx"
pd.DataFrame({"系统名称": ["华信通信华南省分公司业务数字化平台系统"]}).to_excel(pa, index=False)
pd.DataFrame({"业务系统名称": ["业务数字化平台"]}).to_excel(pb, index=False)

w = ui_main.MainWindow()
for f in (pa, pb):
    w.files.append({"path": str(f), "name": f.name, "sheets": excel_io.load_workbook(str(f))})
w.refresh_tree()
w.add_condition()

combo = w.cond_table.cellWidget(0, 7)
check("条件是下拉框而非阈值输入", isinstance(combo, ui_main.ElideComboBox), type(combo).__name__)
check("共 10 档", combo.count() == 10, f"{combo.count()}")
check("首档 = 连续 2 字", "连 2 字" in combo.itemText(0), combo.itemText(0))
check("末档 = 连续 11 字", "连 11 字" in combo.itemText(9), combo.itemText(9))
check("默认 5 级", combo.currentIndex() == 4, f"index={combo.currentIndex()}")
check("表头写着设置精度", w.cond_table.horizontalHeaderItem(7).text() == "设置精度",
      w.cond_table.horizontalHeaderItem(7).text())
check("未选模糊时无⑤精度步骤", not any("设置精度" in c.text() for c in w.step_bar._chips),
      " / ".join(c.text() for c in w.step_bar._chips))
check("未选模糊时自动合并是第⑤步", w.act_merge.text().startswith("5"),
      w.act_merge.text())
check("未选模糊时导出结果是第⑥步", w.act_export.text().startswith("6"),
      w.act_export.text())
check("合并结果不是步骤（无序号徽标）", "合并结果" not in w._card_badges,
      str(list(w._card_badges)))
check("④ 匹配 表头标红（自绘）",
      3 in w.cond_table.horizontalHeader().hot_cols(),
      str(w.cond_table.horizontalHeader().hot_cols()))
check("未选模糊时精度表头不标红", 7 not in w.cond_table.horizontalHeader().hot_cols(),
      str(w.cond_table.horizontalHeader().hot_cols()))
check("精确匹配时精度列仍可点（不是禁用）", combo.isEnabled() and combo._locked,
      f"enabled={combo.isEnabled()} locked={combo._locked}")
check("精确匹配时提示「精确匹配无需设置」",
      combo.toolTip().startswith("精确匹配无需设置"), repr(combo.toolTip()))

# 选表/列后读取条件
w.cond_table.cellWidget(0, 1).setCurrentText("系统名称")
w.cond_table.cellWidget(0, 5).setCurrentText("业务系统名称")
w.cond_table.cellWidget(0, 3).setCurrentText("模糊匹配")
combo.setCurrentIndex(4)
c = w.get_conditions()[0]
check("5 级 → 连续 6 字", c.min_run == 6, f"min_run={c.min_run}")
combo.setCurrentIndex(9)
check("10 级 → 连续 11 字", w.get_conditions()[0].min_run == 11,
      f"min_run={w.get_conditions()[0].min_run}")
check("选模糊后出现⑤设置精度步骤", any("设置精度" in c.text() for c in w.step_bar._chips),
      " / ".join(c.text() for c in w.step_bar._chips))
check("选模糊后表头变⑤设置精度", w.cond_table.horizontalHeaderItem(7).text() == "⑤ 设置精度",
      w.cond_table.horizontalHeaderItem(7).text())
check("改模糊后精度列解锁、提示清空",
      (not combo._locked) and combo.toolTip() == "",
      f"locked={combo._locked} tip={combo.toolTip()!r}")
check("选模糊后⑤设置精度表头也标红",
      w.cond_table.horizontalHeader().hot_cols() == [3, 7],
      str(w.cond_table.horizontalHeader().hot_cols()))
check("后续步骤顺延：自动合并变⑥", w.act_merge.text().startswith("6"), w.act_merge.text())
check("后续步骤顺延：导出结果变⑦", w.act_export.text().startswith("7"), w.act_export.text())
check("步骤条共 7 步", len(w.step_bar._chips) == 7, f"{len(w.step_bar._chips)}")
check("步骤条末两步是自动合并/导出结果",
      [c.text() for c in w.step_bar._chips][-2:] == ["6　自动合并", "7　导出结果"],
      " / ".join(c.text() for c in w.step_bar._chips))
w.cond_table.cellWidget(0, 3).setCurrentText("精确匹配")
check("改回精确后恢复 6 步", len(w.step_bar._chips) == 6, f"{len(w.step_bar._chips)}")
check("改回精确后自动合并回到⑤", w.act_merge.text().startswith("5"), w.act_merge.text())
check("改回精确后导出回到⑥", w.act_export.text().startswith("6"), w.act_export.text())

print("\n" + "=" * 70)
print("结论:", "全部通过" if ok else "存在失败")
sys.exit(0 if ok else 1)
