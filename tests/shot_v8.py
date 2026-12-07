"""渲染：三个模块切换（横向 / 纵向 / 单表）+ 单表按列排名后整表重排的效果。"""
import os, sys
from pathlib import Path
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
import random
import pandas as pd
from PyQt5.QtWidgets import QApplication, QLabel
from PyQt5.QtGui import QFontDatabase, QFont
from PyQt5.QtCore import QTimer
import ui_main

app = QApplication(sys.argv)
for f in ("C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/msyhbd.ttc"):
    QFontDatabase.addApplicationFont(f)
app.setFont(QFont("Microsoft YaHei", 9))
ui_main.QMessageBox.warning = staticmethod(lambda *a, **k: None)
ui_main.QMessageBox.information = staticmethod(lambda *a, **k: None)

random.seed(7)
NAMES = ["张伟", "李娜", "王强", "赵敏", "刘洋", "陈静", "杨帆", "周涛", "吴敏", "郑凯",
         "孙丽", "马超", "朱琳", "胡军", "林芳", "郭鹏", "何倩", "高翔", "罗敏", "梁静"]
rows = []
for i in range(36):
    yw = random.randint(68, 112)
    sx = random.randint(62, 108)
    yy = random.randint(55, 105)
    rows.append({"年级": "七年级", "班级": f"{i % 8 + 1}班", "姓名": NAMES[i % 20],
                 "语文": yw, "数学": sx, "英语": yy, "总分": yw + sx + yy})
DF = pd.DataFrame(rows)


def prep(w):
    w.module_bar.set_current(ui_main.PAGE_SINGLE)
    sp = w.single_page
    sp.set_frame(DF, "七八第一次月考成绩.xlsx · Sheet1")
    # 只勾「英语」一列，做「排名（升序）」
    sp._check_all(sp.list_cols, False)
    for i in range(sp.list_cols.count()):
        it = sp.list_cols.item(i)
        it.setCheckState(2 if it.text() == "英语" else 0)
    sp.cmb_op.setCurrentText("排名（升序）")
    sp.do_calc()
    return sp


w = ui_main.MainWindow()
w.resize(1600, 950)
w.show()
sp = prep(w)

w2 = ui_main.MainWindow()
w2.resize(1220, 800)
w2.show()
sp2 = prep(w2)


def shot():
    app.processEvents()
    w.grab().save(str(ROOT / "ui_sort_1600.png"))
    w2.grab().save(str(ROOT / "ui_sort_1220.png"))

    label = w.findChild(QLabel, "moduleHint")
    print("modules", [b.text() for b in w.module_bar._btns])
    print("hint", label.text() if label else "")
    print("英语前 6 行", sp.work_df["英语"].head(6).tolist())
    print("英语排名前 6 行", sp.work_df["英语排名"].head(6).tolist())
    print("姓名前 3", sp.work_df["姓名"].head(3).tolist())
    print("行数", len(sp.work_df))
    print("三角标列", sp.view.horizontalHeader().sortIndicatorSection(),
          "顺序", sp.view.horizontalHeader().sortIndicatorOrder())
    print("结果表", [sp.tbl_result.item(i, 2).text() for i in range(sp.tbl_result.rowCount())])
    print("说明", sp.lbl_calc.text())
    app.quit()


QTimer.singleShot(700, shot)
app.exec_()
