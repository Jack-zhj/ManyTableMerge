"""界面冒烟测试：离屏模式构造窗口、灌数据、配条件、合并、导出。"""
import os
import sys
import tempfile
from pathlib import Path

os.environ["QT_QPA_PLATFORM"] = "offscreen"
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

import pandas as pd
from PyQt5.QtWidgets import QApplication

import excel_io
import exporter
from merge_core import merge_tables
import ui_main

tmp = Path(tempfile.mkdtemp())
p1 = tmp / "主表.xlsx"
p2 = tmp / "从表.xlsx"
pd.DataFrame({"客户编号": [f"C{i}" for i in range(100)],
              "客户名称": [f"临江第{i}贸易有限公司" for i in range(100)],
              "金额": range(100)}).to_excel(p1, index=False)
pd.DataFrame({"编号": [f"C{i}" for i in range(30)],
              "信用等级": [f"L{i}" for i in range(30)]}).to_excel(p2, index=False)

app = QApplication(sys.argv)
w = ui_main.MainWindow()

for p in (p1, p2):
    w.files.append({"path": str(p), "name": p.name, "sheets": excel_io.load_workbook(str(p))})
w.refresh_tree()
print("表数量:", len(w.current_tables()))

w.add_condition()                      # 手工条件行
tbl = w.current_tables()
names = [t["name"] for t in tbl]
w.cond_table.cellWidget(0, 0).setCurrentText(names[0])
w.cond_table.cellWidget(0, 4).setCurrentText(names[1])
w._on_table_pick(0, "a")
w.cond_table.cellWidget(0, 1).setCurrentText("客户编号")
w.cond_table.cellWidget(0, 5).setCurrentText("编号")
conds = w.get_conditions()
print("条件:", conds)
assert conds and conds[0].left_cols == ["客户编号"] and conds[0].right_cols == ["编号"]

res = merge_tables(tbl, conds, mode="left", opts=w.norm_opts())
w._after_merge(res)
print("左连接:", res.df.shape, "从表列在:", "信用等级" in res.df.columns,
      "有值行数:", int(res.df["信用等级"].notna().sum()))
assert res.df.shape[0] == 100 and "信用等级" in res.df.columns
assert int(res.df["信用等级"].notna().sum()) == 30

res2 = merge_tables(tbl, conds, mode="inner", opts=w.norm_opts())
print("内连接:", res2.df.shape)
assert res2.df.shape[0] == 30

# 模糊条件：改成模糊 + 另一组数据
tmp2 = tmp / "模糊表.xlsx"
pd.DataFrame({"名称": ["临江第1贸易公司", "临江第2贸易公司"],
              "评分": [88, 99]}).to_excel(tmp2, index=False)
w.files.append({"path": str(tmp2), "name": tmp2.name, "sheets": excel_io.load_workbook(str(tmp2))})
w.refresh_tree()
tbl = w.current_tables()
print("模糊前表数:", len(tbl))

# 导出
out = tmp / "out.xlsx"
exporter.export_xlsx(res.df, str(out))
print("导出:", out.stat().st_size, "字节")
back = pd.read_excel(out)
assert back.shape == res.df.shape, (back.shape, res.df.shape)

print("界面冒烟测试通过")
