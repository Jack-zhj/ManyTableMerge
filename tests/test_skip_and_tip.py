"""专项验收：① 未配条件的表自动跳过不再崩 ② 名称被截断时悬停显示全名。"""
import os
import sys
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

import pandas as pd
from PyQt5.QtCore import QEvent, QPoint, Qt
from PyQt5.QtGui import QHelpEvent, QMouseEvent
from PyQt5.QtWidgets import QApplication, QTableView, QTreeWidgetItem

import merge_core
import ui_main
from merge_core import Condition, merge_tables

ok = True


def check(tag, cond, extra=""):
    global ok
    print(f"  {'PASS' if cond else 'FAIL'}  {tag}  {extra}")
    if not cond:
        ok = False


def title(s):
    print("\n" + "=" * 70)
    print(s)


# ---------------------------------------------------------------- 1 跳过未连表
title("1. 勾了没配条件的 Sheet —— 跳过并提示，不再报错")

base = pd.DataFrame({"系统名称": ["系统A", "系统B", "系统C"], "数量": [1, 2, 3]})
t1 = pd.DataFrame({"系统名称": ["系统A", "系统C"], "接口数": [10, 20]})
t2 = pd.DataFrame({"列X": ["a", "b"], "列Y": ["c", "d"]})
t3 = pd.DataFrame({"列Z": ["x"]})
tables = [
    {"name": "归档文件系统.xlsx / Sheet1", "df": base},
    {"name": "外接系统已对接-接口清单.xlsx / Sheet1", "df": t1},
    {"name": "外接系统已对接-接口清单.xlsx / Sheet2", "df": t2},
    {"name": "外接系统已对接-接口清单.xlsx / Sheet3", "df": t3},
]
conds = [Condition(0, ["系统名称"], 1, ["系统名称"], "exact")]

res = merge_tables(tables, conds)
check("合并成功不抛错", True, f"shape={res.df.shape}")
check("基准表行数保持 3", len(res.df) == 3, f"实际 {len(res.df)}")
check("关联列已接入", "接口数" in res.df.columns, f"列={list(res.df.columns)}")
vals = res.df["接口数"].tolist()
check("关联值正确（A/C 命中，B 留空）",
      vals[0] == 10 and pd.isna(vals[1]) and vals[2] == 20, f"{vals}")
check("提示里点名了被跳过的 Sheet",
      any("Sheet2" in w and "Sheet3" in w for w in res.warnings),
      f"{res.warnings}")

# 一张表都连不上时才报错
title("2. 一条有效条件都没有 —— 给出可读提示")
try:
    merge_tables(tables, [Condition(0, ["系统名称"], 1, ["列X"], "exact")][:0] or
                 [Condition(2, ["列X"], 3, ["列Z"], "exact")])
    check("应当抛错", False)
except ValueError as e:
    check("抛的是 ValueError 且文案可读", "基准表" in str(e), str(e).splitlines()[0])

# ---------------------------------------------------------------- 3 悬停提示
app = QApplication.instance() or QApplication(sys.argv)

title("3. 下拉框：文字截断才出 tooltip")
combo = ui_main.ElideComboBox()
combo.addItems(["归档文件系统---外接数据统计汇总表.xlsx", "短名"])
combo.resize(76, 26)
combo._refresh_tip()
check("窄宽度有提示", combo.toolTip().startswith("归档文件系统"), repr(combo.toolTip()))
combo.setCurrentIndex(1)
combo._refresh_tip()
check("文字够短不打扰", combo.toolTip() == "", repr(combo.toolTip()))
combo.setCurrentIndex(0)
combo.resize(520, 26)
combo._refresh_tip()
check("拉宽后自动撤销", combo.toolTip() == "", repr(combo.toolTip()))

title("4. 结果表头：列名截断才出 tooltip")
view = QTableView()
view.setModel(ui_main.PandasModel(pd.DataFrame({"一个非常非常长的列名字段名称": [1, 2]})))
view.setHorizontalHeader(ui_main.ElideHeader(Qt.Horizontal, view))
view.resize(400, 160)
view.show()
app.processEvents()
head = view.horizontalHeader()
head.resizeSection(0, 60)
pos = QPoint(12, head.height() // 2)
ev = QHelpEvent(QEvent.ToolTip, pos, head.viewport().mapToGlobal(pos))
check("截断时表头显示全名", head.viewportEvent(ev) is True)
head.resizeSection(0, 600)
check("不截断时放行给默认处理", head.viewportEvent(ev) is False)

title("5. 文件树：名称截断才出 tooltip")
tree = ui_main.ElideTree()
tree.setHeaderLabels(["文件 / Sheet", "行 × 列"])
tree.resize(300, 200)
item = QTreeWidgetItem(["一个很长很长的工作簿名称_2026年度.xlsx", "10 行 × 3 列"])
item.setData(0, Qt.UserRole, r"D:\data\一个很长很长的工作簿名称_2026年度.xlsx")
tree.addTopLevelItem(item)
tree.show()
app.processEvents()
tree.setColumnWidth(0, 90)
rect = tree.visualItemRect(item)
center = QPoint(30, rect.center().y())   # 落在第 0 列（长文件名那列）
QApplication.sendEvent(tree.viewport(), QMouseEvent(QEvent.MouseMove, center,
                                         Qt.NoButton, Qt.NoButton, Qt.NoModifier))
check("截断时显示完整路径", item.toolTip(0).endswith(".xlsx"), repr(item.toolTip(0)))

print("\n" + "=" * 70)
print("结论:", "全部通过" if ok else "存在失败")
sys.exit(0 if ok else 1)
