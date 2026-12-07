"""渲染「多表纵向合并」页：1600 宽与 1220 宽各一张，检查布局。"""
import os, sys
from pathlib import Path
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
import pandas as pd
from PyQt5.QtWidgets import QApplication
from PyQt5.QtGui import QFontDatabase, QFont
from PyQt5.QtCore import QTimer
import ui_main

app = QApplication(sys.argv)
for f in ("C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/msyhbd.ttc"):
    QFontDatabase.addApplicationFont(f)
app.setFont(QFont("Microsoft YaHei", 9))
ui_main.QMessageBox.warning = staticmethod(lambda *a, **k: None)
ui_main.QMessageBox.information = staticmethod(lambda *a, **k: None)

ROWS = [
    ("客户名称", ["华信通信华南省分公司业务数字化平台", "远通通信东江分公司计费系统",
                  "联达网络南岭分公司客服系统", "华信通信华南省分公司归档文件系统",
                  "远通通信东江分公司账单系统", "联达网络南岭分公司工单系统"]),
    ("地区", ["华东", "华南", "华南", "华东", "华南", "华东"]),
    ("合同金额", [128000, 96000, 154000, 87000, 132500, 64000]),
    ("回款金额", [120000, 96000, 90000, 87000, 100000, 32000]),
    ("负责人", ["张伟", "李娜", "王强", "张伟", "赵敏", "王强"]),
]


def frame(month: int, n: int):
    data = {}
    for col, vals in ROWS:
        out = []
        for k in range(n):
            v = vals[k % len(vals)]
            if col == "客户名称":
                out.append(f"客户{month}-{k:03d}")
            elif isinstance(v, int):
                out.append(v + month * 10)
            else:
                out.append(f"{v}{month}")
        data[col] = out
    return pd.DataFrame(data)


def prep(w, wide: bool):
    w.module_bar.set_current(ui_main.PAGE_APPEND)
    ap = w.append_page
    ap.load_frames([("1月台账.xlsx", frame(1, 50)),
                    ("2月台账.xlsx", frame(2, 30)),
                    ("3月台账.xlsx", frame(3, 20))])
    if wide:
        ap.tbl.selectRow(1)
        ap.sp_start.setValue(1)
    return ap


w = ui_main.MainWindow()
w.resize(1600, 950)
w.show()
ap = prep(w, True)

w2 = ui_main.MainWindow()
w2.resize(1220, 800)
w2.show()
ap2 = prep(w2, False)


def shot():
    w.grab().save(str(ROOT / "ui_append_1600.png"))
    w2.grab().save(str(ROOT / "ui_append_1220.png"))
    print("page", ap.size().width(), ap.size().height())
    print("split", ap.split.sizes())
    print("steps", len(ap.steps._chips), ap.steps.states())
    print("stat", ap.lbl_stat.text())
    print("ranges", ap.lbl_ranges.text())
    print("tbl width", ap.tbl.width(), "cols",
          [ap.tbl.columnWidth(i) for i in range(5)])
    print("view width", ap.view.width(), "hscroll",
          ap.view.horizontalScrollBar().isVisible())
    print("1220 split", ap2.split.sizes(), "tbl", ap2.tbl.width(), "view", ap2.view.width())
    print("1220 export card", ap2.btn_export.isVisible(), ap2.btn_export.size())
    app.quit()


QTimer.singleShot(700, shot)
app.exec_()
