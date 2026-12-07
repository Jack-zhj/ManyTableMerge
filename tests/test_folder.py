"""文件夹导入验收：递归扫描、去重、整份勾选、Sheet 全导入。"""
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

ok = True


def check(tag, cond, extra=""):
    global ok
    print(f"  {'PASS' if cond else 'FAIL'}  {tag}  {extra}")
    if not cond:
        ok = False


app = QApplication.instance() or QApplication(sys.argv)
ui_main.QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.Yes)
ui_main.QMessageBox.information = staticmethod(lambda *a, **k: None)

tmp = Path(tempfile.mkdtemp())
root = tmp / "客户资料"
sub = root / "2026年"
sub.mkdir(parents=True)

with pd.ExcelWriter(root / "客户主表.xlsx") as xw:
    pd.DataFrame({"客户编号": ["C1", "C2"], "名称": ["甲", "乙"]}).to_excel(xw, sheet_name="主表", index=False)
    pd.DataFrame({"客户编号": ["C1"], "备注": ["vip"]}).to_excel(xw, sheet_name="副表", index=False)
pd.DataFrame({"编号": ["C1"], "等级": ["A"]}).to_excel(sub / "信用表.xlsx", index=False)
pd.DataFrame({"编号": ["C2"]}).to_csv(sub / "补充.csv", index=False, encoding="utf-8-sig")
(root / "~$客户主表.xlsx").write_bytes(b"lock")     # Excel 临时文件，要跳过
(root / "说明.txt").write_text("别导入我", encoding="utf-8")

print("\n1. 目录扫描")
found = excel_io.iter_table_files(str(root))
names = [os.path.basename(p) for p in found]
check("递归找到 3 个表格", len(found) == 3, names)
check("跳过 ~$ 临时文件", not any(n.startswith("~$") for n in names))
check("跳过 txt", "说明.txt" not in names)
check("顺序稳定（主表在前）", names[0] == "客户主表.xlsx", names)

print("\n2. 界面导入文件夹")
w = ui_main.MainWindow()
w.import_folder.__func__  # 存在
paths = excel_io.iter_table_files(str(root))
w._load_files_async(paths, "导入中…")
w._task.wait(20000)
app.processEvents()

check("导入 3 个文件", len(w.files) == 3, [f["name"] for f in w.files])
check("文件树 3 个顶层节点", w.tree.topLevelItemCount() == 3)
sheets = [s[0] for f in w.files for s in f["sheets"]]
check("多 Sheet 全部读入", "主表" in sheets and "副表" in sheets, sheets)
check("步骤条：1/2 已完成",
      w.step_bar._chips[0].property("state") == "done")
check("条件提示可配条件", "添加条件" in w.lbl_cond.text() or "自动" in w.lbl_cond.text(),
      w.lbl_cond.text())

print("\n3. 重复导入不产生副本")
before = len(w.files)
w._load_files_async(paths, "再次导入…")
app.processEvents()
check("仍在 3 个", len(w.files) == before, len(w.files))

print("\n4. 勾选文件 → 连带全部 Sheet")
top = w.tree.topLevelItem(0)
top.setCheckState(0, 0)      # 取消
states = [top.child(i).checkState(0) for i in range(top.childCount())]
check("取消父项 → 子项全取消", all(s == 0 for s in states), states)
top.setCheckState(0, 2)      # 勾选
states = [top.child(i).checkState(0) for i in range(top.childCount())]
check("勾选父项 → 子项全勾选", all(s == 2 for s in states), states)

tables = w.current_tables()
check("参与合并的表数=4 张 Sheet", len(tables) == 4, [t["name"] for t in tables])
check("名称不再重复带扩展名",
      all(".xlsx" not in t["name"] and ".csv" not in t["name"] for t in tables),
      [t["name"] for t in tables])

print("\n5. 清空后回到初始")
w.clear_all()
check("文件清空", w.files == [])
check("步骤条回到第 1 步",
      w.step_bar._chips[0].property("state") == "active"
      and w.step_bar._chips[3].property("state") == "todo")

print("\n" + "=" * 70)
print("结论:", "全部通过" if ok else "存在失败")
sys.exit(0 if ok else 1)
