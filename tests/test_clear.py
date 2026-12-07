"""一键清空验收：表 / 条件 / 结果三样一起回到初始态。"""
import os
import sys
import tempfile
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

import pandas as pd
from PyQt5.QtWidgets import QApplication, QMessageBox

import excel_io
import ui_main
from merge_core import Condition, merge_tables, suggest_conditions

ok = True


def check(tag, cond, extra=""):
    global ok
    print(f"  {'PASS' if cond else 'FAIL'}  {tag}  {extra}")
    if not cond:
        ok = False


app = QApplication.instance() or QApplication(sys.argv)

# 自动回答确认框：一律 Yes
ui_main.QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.Yes)

tmp = Path(tempfile.mkdtemp())
pa, pb = tmp / "客户主表.xlsx", tmp / "客户信用表.xlsx"
pd.DataFrame({"客户编号": [f"C{i:03d}" for i in range(50)], "金额": range(50)}).to_excel(pa, index=False)
pd.DataFrame({"编号": [f"C{i:03d}" for i in range(20)],
              "等级": ["A"] * 20}).to_excel(pb, index=False)

w = ui_main.MainWindow()
for p in (pa, pb):
    w.files.append({"path": str(p), "name": p.name, "sheets": excel_io.load_workbook(str(p))})
w.refresh_tree()

tables = w.current_tables()
for c in suggest_conditions(tables, w.norm_opts()):
    w.add_condition(c)
res = merge_tables(tables, w.get_conditions(), mode="left", opts=w.norm_opts())
w._after_merge(res)
w.ed_filter.setText("C00")
w.apply_filter()
w.act_export.setEnabled(True)

print("\n" + "=" * 70)
print("清空之前")
print(f"  文件 {len(w.files)} 个 / 树节点 {w.tree.topLevelItemCount()} 个 / "
      f"条件 {w.cond_table.rowCount()} 条 / 结果 {w.merged_df.shape}")
check("前置状态已就绪",
      len(w.files) == 2 and w.cond_table.rowCount() >= 1 and w.merged_df is not None
      and w.model.rowCount() > 0)

w.clear_all()

print("\n" + "=" * 70)
print("清空之后")
check("文件列表清空", w.files == [], f"{w.files}")
check("文件树清空", w.tree.topLevelItemCount() == 0, f"{w.tree.topLevelItemCount()}")
check("条件表清空", w.cond_table.rowCount() == 0, f"{w.cond_table.rowCount()}")
check("条件缓存清空", w._cond_rows == [], f"{len(w._cond_rows)}")
check("合并结果置空", w.merged_df is None)
check("来源映射清空", w.col_map == {}, f"{w.col_map}")
check("结果表格清空", w.model.rowCount() == 0, f"{w.model.rowCount()}")
check("统计文案复位", w.lbl_stat.text() == "还没有结果", repr(w.lbl_stat.text()))
check("条件提示复位", "尚未配置" in w.lbl_cond.text() or "0 条" in w.lbl_cond.text(),
      repr(w.lbl_cond.text()))
check("搜索框清空", w.ed_filter.text() == "", repr(w.ed_filter.text()))
check("导出按钮禁用", not w.act_export.isEnabled())
check("状态栏提示", "已清空" in w.lbl_status.text(), repr(w.lbl_status.text()))
check("清空后可再次合并而被拦截", w.current_tables() == [])

# 空状态再点一次：不应弹窗、不应报错
ui_main.QMessageBox.question = staticmethod(
    lambda *a, **k: (_ for _ in ()).throw(AssertionError("空状态不该弹确认框")))
w.clear_all()
check("空状态重复点击安全", "已是空" in w.lbl_status.text(), repr(w.lbl_status.text()))

# 清空后还能重新加载
w.files.append({"path": str(pa), "name": pa.name, "sheets": excel_io.load_workbook(str(pa))})
w.files.append({"path": str(pb), "name": pb.name, "sheets": excel_io.load_workbook(str(pb))})
w.refresh_tree()
check("可重新加载并配条件", len(w.current_tables()) == 2)

print("\n" + "=" * 70)
print("结论:", "全部通过" if ok else "存在失败")
sys.exit(0 if ok else 1)
