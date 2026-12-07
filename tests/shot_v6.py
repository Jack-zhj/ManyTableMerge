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

DF = pd.DataFrame({
    "客户名称": ["华信通信华南省分公司业务数字化平台", "远通通信东江分公司计费系统",
                 "联达网络南岭分公司客服系统", "华信通信华南省分公司归档文件系统",
                 "远通通信东江分公司账单系统", "联达网络南岭分公司工单系统"],
    "地区": ["华东", "华南", "华南", "华东", "华南", "华东"],
    "合同金额": [128000, 96000, 154000, 87000, 132500, 64000],
    "回款金额": [120000, 96000, 90000, 87000, 100000, 32000],
    "数量": [3, 2, 5, 2, 4, 1],
    "负责人": ["张伟", "李娜", "王强", "张伟", "赵敏", "王强"],
})


def prep(w):
    w.module_bar.set_current(ui_main.PAGE_SINGLE)
    sp = w.single_page
    sp.set_frame(DF, "客户合同台账.xlsx · Sheet1")
    sp.cmb_op.setCurrentText("求和")
    sp.rb_all.setChecked(True)
    sp.do_calc()
    sp.ed_search.setText("华东")
    sp.do_search()
    sp.jump(1)
    sp.ed_find.setText("华信通信")
    sp.ed_repl.setText("华信通信集团")
    return sp


w = ui_main.MainWindow()
w.resize(1600, 950)
w.show()
sp = prep(w)
sp.do_replace()

w2 = ui_main.MainWindow()
w2.resize(1220, 800)
w2.show()
prep(w2)


def shot():
    sp.tool_switch.set_current(0)
    app.processEvents()
    w.grab().save(str(ROOT / "ui_single_1600.png"))
    sp.tool_switch.set_current(1)
    app.processEvents()
    w.grab().save(str(ROOT / "ui_single_replace.png"))
    sp.tool_switch.set_current(2)
    app.processEvents()
    w.grab().save(str(ROOT / "ui_single_pivot.png"))
    w2.single_page.tool_switch.set_current(0)
    app.processEvents()
    w2.grab().save(str(ROOT / "ui_single_1220.png"))
    print("page size", sp.size().width(), sp.size().height())
    print("split", sp.split.sizes())
    print("tools width", sp.list_cols.width(), sp.tbl_result.width())
    print("matches", len(sp._matches), sp.lbl_match.text())
    print("replace", sp.lbl_replace.text())
    print("stack", sp.tool_stack.size(), [sp.tool_stack.widget(i).size() for i in range(3)])
    app.quit()


QTimer.singleShot(600, shot)
app.exec_()
