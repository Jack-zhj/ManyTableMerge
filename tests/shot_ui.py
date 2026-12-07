import os, sys, tempfile
from pathlib import Path
os.environ["QT_QPA_PLATFORM"] = "offscreen"
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
import pandas as pd
from PyQt5.QtWidgets import QApplication
import excel_io, ui_main
from merge_core import suggest_conditions, merge_tables

tmp = Path(tempfile.mkdtemp())
products = ["笔记本电脑", "台式主机", "显示器", "打印机", "路由器"]
rows_a, rows_b = [], []
for i in range(120):
    rows_a.append({"客户编号": f"C{i:04d}", "客户名称": f"临江第{i}贸易有限公司",
                   "订单号": f"SO{i:06d}", "金额": (i * 137) % 9000 + 100})
for i in range(90):
    rows_b.append({"编号": f"C{i:04d}", "信用等级": ["AAA", "AA", "A", "B"][i % 4],
                   "账期": [30, 60, 90][i % 3]})
pa, pb = tmp / "客户主表.xlsx", tmp / "客户信用表.xlsx"
pd.DataFrame(rows_a).to_excel(pa, index=False)
pd.DataFrame(rows_b).to_excel(pb, index=False)

app = QApplication(sys.argv)
w = ui_main.MainWindow()
for p in (pa, pb):
    w.files.append({"path": str(p), "name": p.name, "sheets": excel_io.load_workbook(str(p))})
w.refresh_tree()
tables = w.current_tables()
for c in suggest_conditions(tables, w.norm_opts()):
    w.add_condition(c)
res = merge_tables(tables, w.get_conditions(), mode="left", opts=w.norm_opts())
w._after_merge(res)
w.resize(1500, 900)
w.show()
app.processEvents()
w.grab().save("D:/mangy_excel_union/v3.2/ui_preview.png")
print("saved", res.df.shape, w.lbl_stat.text())
