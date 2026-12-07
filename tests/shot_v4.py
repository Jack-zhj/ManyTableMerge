import os, sys, tempfile
from pathlib import Path
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
import pandas as pd
from PyQt5.QtWidgets import QApplication
import excel_io, ui_main

app = QApplication.instance() or QApplication(sys.argv)
from PyQt5.QtGui import QFontDatabase, QFont
for _f in ("C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/msyhbd.ttc"):
    QFontDatabase.addApplicationFont(_f)
app.setFont(QFont("Microsoft YaHei", 9))
w = ui_main.MainWindow()
w.resize(1480, 900)

tmp = Path(tempfile.mkdtemp())
a = tmp / "客户主表.xlsx"; b = tmp / "客户信用表.xlsx"; c = tmp / "业务系统对接表.xlsx"
pd.DataFrame({"客户编号": [f"C{i:03d}" for i in range(40)],
              "客户名称": [f"华信通信华南省分公司第{i}业务系统" for i in range(40)],
              "金额": range(40)}).to_excel(a, index=False)
pd.DataFrame({"编号": [f"C{i:03d}" for i in range(25)],
              "信用等级": ["AAA"] * 25, "授信额度": [10000] * 25}).to_excel(b, index=False)
pd.DataFrame({"系统名称": [f"华信通信华南省分公司第{i}业务系统" for i in range(25)],
              "负责人": [f"张{i}" for i in range(25)]}).to_excel(c, index=False)

for p in (a, b, c):
    w.files.append({"path": str(p), "name": p.name, "sheets": excel_io.load_workbook(str(p))})
w.refresh_tree()
names = [t["name"] for t in w.current_tables()]
print("tables:", names)
w.add_condition()
w.cond_table.cellWidget(0, 0).setCurrentText(names[0])
w.cond_table.cellWidget(0, 1).setCurrentText("客户编号")
w.cond_table.cellWidget(0, 4).setCurrentText(names[1])
w.cond_table.cellWidget(0, 5).setCurrentText("编号")
tables = w.current_tables()
ui_main.QMessageBox.warning = staticmethod(lambda *a, **k: None)
from merge_core import merge_tables
res = merge_tables(tables, w.get_conditions(), mode="left", opts=w.norm_opts())
w._after_merge(res)
w.show()
app.processEvents()
out = ROOT / "ui_v4.png"
w.grab().save(str(out))
print("saved", out, w.size())
# 全屏窗口
w.show_fullscreen()
app.processEvents()
w._full.grab().save(str(ROOT / "ui_v4_full.png"))
print("full ok", w._full.isFullScreen(), w._full.view.model().rowCount())
