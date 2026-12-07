import os, sys, tempfile
from pathlib import Path
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
import pandas as pd
from PyQt5.QtWidgets import QApplication
from PyQt5.QtGui import QFontDatabase, QFont
from PyQt5.QtCore import QTimer
import ui_main, excel_io
from merge_core import merge_tables

app = QApplication(sys.argv)
for f in ("C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/msyhbd.ttc"):
    QFontDatabase.addApplicationFont(f)
app.setFont(QFont("Microsoft YaHei", 9))
ui_main.QMessageBox.warning = staticmethod(lambda *a, **k: None)


def build(w, fuzzy=True):
    tmp = Path(tempfile.mkdtemp()) / "客户数据"
    tmp.mkdir(parents=True)
    for i in range(6):
        pd.DataFrame({"客户编号": [f"C{j:03d}" for j in range(30)],
                      "客户名称": [f"华信通信华南省分公司第{j}业务系统" for j in range(30)],
                      f"指标{i}": range(30)}).to_excel(tmp / f"业务表{i+1}.xlsx", index=False)
    w.files = [{"path": p, "name": os.path.basename(p), "sheets": excel_io.load_workbook(p)}
               for p in excel_io.iter_table_files(str(tmp))]
    w.refresh_tree()
    w.add_condition()
    w.add_condition()
    names = [t["name"] for t in w.current_tables()]
    for r in range(2):
        w.cond_table.cellWidget(r, 0).setCurrentText(names[0])
        w.cond_table.cellWidget(r, 1).setCurrentText("客户编号")
        w.cond_table.cellWidget(r, 4).setCurrentText(names[r + 1])
        w.cond_table.cellWidget(r, 5).setCurrentText("客户编号")
    if fuzzy:
        w.cond_table.cellWidget(1, 3).setCurrentText("模糊匹配")
    res = merge_tables(w.current_tables(), w.get_conditions(), mode="left", opts=w.norm_opts())
    w._after_merge(res)


w = ui_main.MainWindow()
w.resize(1600, 950)
w.show()
build(w, fuzzy=True)
w2 = ui_main.MainWindow()
w2.resize(1220, 800)
w2.show()
build(w2, fuzzy=False)


def shot():
    print("chips:", [c.text() for c in w.step_bar._chips])
    print("btn:", w.act_merge.text(), "|", w.act_export.text())
    print("bar:", w.step_bar.width(), "chips:", sum(c.sizeHint().width() for c in w.step_bar._chips))
    print("hdr3/7:", w.cond_table.horizontalHeaderItem(3).text(),
          "|", w.cond_table.horizontalHeaderItem(7).text())
    print("widths:", [w.cond_table.columnWidth(i) for i in range(9)])
    w.grab().save(str(ROOT / "ui_steps_fuzzy.png"))
    w2.grab().save(str(ROOT / "ui_steps_exact.png"))
    app.quit()


QTimer.singleShot(600, shot)
app.exec_()
