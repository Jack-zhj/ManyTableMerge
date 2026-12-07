"""多表纵向合并验收：表头校验 / 顺序追加 / 连续序号 / 界面重排 / 导出渲染。

跑法：
    python tests/test_append.py
"""
import os
import sys
import tempfile
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

import pandas as pd
from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import QApplication

import append_ops as ops
import append_ui as au
import ui_main

ok = True


def check(tag, cond, extra=""):
    global ok
    print(f"  {'PASS' if cond else 'FAIL'}  {tag}  {extra}")
    if not cond:
        ok = False


def title(s):
    print("\n" + "=" * 70)
    print(s)


def mk(t, n, cols=("客户", "金额")):
    data = {c: ([f"{t}-{i}" for i in range(n)] if c == "客户" else list(range(n)))
            for c in cols}
    return {"title": t, "df": pd.DataFrame(data)}


# ---------------------------------------------------------------- 计算层
title("1. 表头校验：列名 + 顺序")
base = ["客户", "金额"]
check("完全一致 → ok", ops.header_diff(base, ["客户", "金额"]) == ("ok", "一致"))
st, txt = ops.header_diff(base, ["金额", "客户"])
check("顺序不同（严格）→ order", st == "order" and "顺序" in txt, f"{st} / {txt}")
check("顺序不同（按名对齐）→ ok",
      ops.header_diff(base, ["金额", "客户"], ops.MODE_NAME)[0] == "ok")
st, txt = ops.header_diff(base, ["客户"])
check("缺列 → diff + 说缺 1 列", st == "diff" and "缺 1" in txt, txt)
st, txt = ops.header_diff(base, ["客户", "金额", "备注"])
check("多列 → diff + 说多 1 列", st == "diff" and "多 1" in txt, txt)
check("差异详情列出具体列名", "金额" in ops.diff_detail(base, ["客户"]))
check("列名两侧空格不算差异", ops.header_diff(["金额"], [" 金额 "])[0] == "ok")
check("空表标记为不可用",
      ops.check_all([mk("A", 2), {"title": "空", "df": pd.DataFrame()}])[1]["state"] == "empty")

# ---------------------------------------------------------------- 顺序追加
title("2. 50 + 30 + 20 行按顺序追加 = 100 行，序号 1~100")
tabs = [mk("1月.xlsx", 50), mk("2月.xlsx", 30), mk("3月.xlsx", 20)]
df, ranges, skipped = ops.append_tables(tabs, source_col="来源表", seq_col="序号")
check("总行数 100", len(df) == 100, str(len(df)))
check("列顺序：序号 / 来源表 / 原列",
      list(df.columns) == ["序号", "来源表", "客户", "金额"], str(list(df.columns)))
check("序号 1 → 100 连续", df["序号"].tolist() == list(range(1, 101)))
check("没有表被跳过", skipped == [], str(skipped))
check("表1 占 1–50", (ranges[0]["start"], ranges[0]["end"]) == (1, 50), str(ranges[0]))
check("表2 从 51 接上", (ranges[1]["start"], ranges[1]["end"]) == (51, 80), str(ranges[1]))
check("表3 到 100", (ranges[2]["start"], ranges[2]["end"]) == (81, 100), str(ranges[2]))
check("第 51 行确实来自第 2 张表",
      df.loc[50, "来源表"] == "2月.xlsx" and df.loc[50, "客户"] == "2月.xlsx-0",
      f"{df.loc[50, '来源表']} / {df.loc[50, '客户']}")
check("区间文字：表1 1–50 · 表2 51–80 · 表3 81–100",
      ops.ranges_text(ranges) == "表1 1–50 · 表2 51–80 · 表3 81–100",
      ops.ranges_text(ranges))
check("每张表来源行数正确",
      df["来源表"].value_counts().to_dict() == {"1月.xlsx": 50, "2月.xlsx": 30, "3月.xlsx": 20},
      str(df["来源表"].value_counts().to_dict()))

title("3. 序号起点 / 步长可设置")
df2, r2, _ = ops.append_tables(tabs, seq_col="序号", seq_start=101)
check("起始 101 → 101~200", df2["序号"].iloc[0] == 101 and df2["序号"].iloc[-1] == 200,
      f"{df2['序号'].iloc[0]}~{df2['序号'].iloc[-1]}")
check("起点变了区间也跟着变", r2[1]["start"] == 151, str(r2[1]))
df3, _, _ = ops.append_tables(tabs, seq_col="序号", seq_step=2)
check("步长 2 → 1,3,5…", df3["序号"].head(3).tolist() == [1, 3, 5]
      and df3["序号"].iloc[-1] == 199, str(df3["序号"].head(3).tolist()))
check("不勾序号就不加列",
      list(ops.append_tables(tabs, source_col="来源表")[0].columns) == ["来源表", "客户", "金额"])

title("4. 表头不一致的表自动跳过 / 宽松模式对齐")
bad = {"title": "缺列.xlsx", "df": pd.DataFrame({"客户": ["X"]})}
df4, r4, s4 = ops.append_tables([mk("A", 2), bad, mk("B", 3)], seq_col="序号")
check("缺列的表被跳过", len(df4) == 5 and s4 and s4[0][0] == "缺列.xlsx", str(s4))
check("跳过后序号仍连续", df4["序号"].tolist() == [1, 2, 3, 4, 5])
odd = {"title": "乱序.xlsx", "df": pd.DataFrame({"金额": [9], "客户": ["乱"]})}
df5, _, s5 = ops.append_tables([mk("A", 2), odd], mode=ops.MODE_STRICT, seq_col="序号")
check("严格模式：列顺序不同的表不走", len(df5) == 2 and s5, str(s5))
df6, r6, s6 = ops.append_tables([mk("A", 2), odd], mode=ops.MODE_NAME, seq_col="序号")
check("宽松模式：顺序不同也能接上",
      len(df6) == 3 and not s6 and list(df6.columns) == ["序号", "客户", "金额"],
      str(s6))
check("宽松模式按基准表列序对齐", df6.iloc[-1].tolist() == [3, "乱", 9],
      str(df6.iloc[-1].tolist()))

title("5. 边界与错误")
try:
    ops.append_tables(tabs, seq_col="客户")
    check("序号列名与现有表头重名要报错", False)
except ValueError as e:
    check("序号列名与现有表头重名要报错", "重名" in str(e), str(e))
try:
    ops.append_tables(tabs, source_col="序号", seq_col="序号")
    check("来源列与序号列同名要报错", False)
except ValueError as e:
    check("来源列与序号列同名要报错", "同一个列名" in str(e), str(e))
try:
    ops.append_tables(tabs, seq_col="序号", seq_step=0)
    check("步长 0 要报错", False)
except ValueError as e:
    check("步长 0 要报错", "不能为 0" in str(e))
empties = [{"title": "空1", "df": pd.DataFrame()}, {"title": "空2", "df": pd.DataFrame()}]
de, re_, se = ops.append_tables(empties, seq_col="序号")
check("全是空表时返回空结果且给出原因", de.empty and len(se) == 2, str(se))
check("默认文件名取自第一张表", ops.suggest_name(tabs) == "1月", ops.suggest_name(tabs))

# ---------------------------------------------------------------- 界面
title("6. 界面：三个模块平行 + 五步彩色编号")
app = QApplication.instance() or QApplication([])
for f in ("C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/msyhbd.ttc"):
    from PyQt5.QtGui import QFontDatabase
    QFontDatabase.addApplicationFont(f)

au.QMessageBox.information = staticmethod(lambda *a, **k: None)
au.QMessageBox.warning = staticmethod(lambda *a, **k: None)
au.QMessageBox.question = staticmethod(lambda *a, **k: au.QMessageBox.Yes)
ui_main.QMessageBox.information = staticmethod(lambda *a, **k: None)
ui_main.QMessageBox.warning = staticmethod(lambda *a, **k: None)

w = ui_main.MainWindow()
w.resize(1440, 900)
w.show()
app.processEvents()
check("模块切换有三个，顺序为横向 / 纵向 / 单表",
      [b.text() for b in w.module_bar._btns] ==
      ["多表横向合并", "多表纵向合并", "单表处置"],
      str([b.text() for b in w.module_bar._btns]))
check("默认停在横向合并页", w.stack.currentIndex() == ui_main.PAGE_MERGE,
      str(w.stack.currentIndex()))
w.module_bar.set_current(ui_main.PAGE_APPEND)
app.processEvents()
check("可切到纵向合并页", w.stack.currentIndex() == ui_main.PAGE_APPEND
      and w.append_page.isVisible())
ap = w.append_page
chips = [c.text() for c in ap.steps._chips]
check("五个步骤都有序号",
      len(chips) == 5 and chips[0] == "1　导入表格" and chips[-1] == "5　导出结果", str(chips))
check("未添加表时只高亮第 1 步", ap.steps.states() == ["active", "todo", "todo", "todo", "todo"],
      str(ap.steps.states()))
check("卡片序号徽标与步骤一致", len(ap.findChildren(au.QLabel, "cardNum")) == 5,
      str(len(ap.findChildren(au.QLabel, "cardNum"))))

title("7. 界面：导入 3 张表后自动生成预览")
ap.load_frames([("1月台账.xlsx", mk("一月", 50)["df"]),
                ("2月台账.xlsx", mk("二月", 30)["df"]),
                ("3月台账.xlsx", mk("三月", 20)["df"])])
app.processEvents()
check("预览 100 行 × 4 列", ap.model.rowCount() == 100 and ap.model.columnCount() == 4,
      f"{ap.model.rowCount()} × {ap.model.columnCount()}")
check("统计文字", ap.lbl_stat.text().startswith("3 张表 · 100 行"), ap.lbl_stat.text())
check("区间文字正确",
      ap.lbl_ranges.text() == "序号区间：表1 1–50 · 表2 51–80 · 表3 81–100", ap.lbl_ranges.text())
check("顺序表 3 行", ap.tbl.rowCount() == 3, str(ap.tbl.rowCount()))
check("顺序表显示每表区间",
      [ap.tbl.item(i, 3).text() for i in range(3)] == ["1–50", "51–80", "81–100"],
      str([ap.tbl.item(i, 3).text() for i in range(3)]))
check("表头状态为一致且是绿色",
      ap.tbl.item(0, 4).text() == "一致"
      and ap.tbl.item(0, 4).foreground().color().name() == au.C_OK.lower(),
      ap.tbl.item(0, 4).foreground().color().name())
check("前四步完成、第 5 步待导出",
      ap.steps.states() == ["done", "done", "done", "done", "active"], str(ap.steps.states()))
check("行号从 1 开始（纵向表头）",
      ap.model.headerData(0, Qt.Vertical) == "1")

title("8. 序号列设置：起点 / 步长 / 关闭")
ap.sp_start.setValue(101)
app.processEvents()
check("起点 101 生效", ap.result["序号"].iloc[0] == 101 and ap.result["序号"].iloc[-1] == 200,
      f"{ap.result['序号'].iloc[0]}~{ap.result['序号'].iloc[-1]}")
check("区间文字同步", "表1 101–150" in ap.lbl_ranges.text(), ap.lbl_ranges.text())
ap.sp_step.setValue(2)
app.processEvents()
check("步长 2 生效", ap.result["序号"].head(3).tolist() == [101, 103, 105]
      and ap.result["序号"].iloc[-1] == 299, str(ap.result["序号"].head(3).tolist()))
ap.sp_start.setValue(1)
ap.sp_step.setValue(1)
app.processEvents()
ap.chk_seq.setChecked(False)
app.processEvents()
check("关掉序号列", "序号" not in ap.result.columns)
check("关掉后区间改成行区间", ap.lbl_ranges.text().startswith("行区间："), ap.lbl_ranges.text())
ap.chk_seq.setChecked(True)
app.processEvents()
check("重新打开序号列，恢复 1~100", ap.result["序号"].tolist() == list(range(1, 101)))

title("9. 顺序调整：上移 / 置顶 / 双击序号改位次")
ap.tbl.selectRow(2)
ap.move(-1)
app.processEvents()
check("上移后第 3 张到了第 2 位",
      [t["title"] for t in ap.tables][1] == "3月台账.xlsx",
      str([t["title"] for t in ap.tables]))
check("区间随顺序重算", ap.lbl_ranges.text() == "序号区间：表1 1–50 · 表2 51–70 · 表3 71–100",
      ap.lbl_ranges.text())
ap.tbl.item(2, 0).setText("1")
app.processEvents()
check("双击序号改成 1 → 置顶",
      [t["title"] for t in ap.tables][0] == "2月台账.xlsx",
      str([t["title"] for t in ap.tables]))
check("置顶后区间：30 行先算", ap.result["序号"].iloc[:2].tolist() == [1, 2]
      and ap.lbl_ranges.text().startswith("序号区间：表1 1–30"), ap.lbl_ranges.text())
ap.tbl.item(0, 0).setText("99")
app.processEvents()
check("非法序号被拦下并还原", ap.tbl.item(0, 0).text() == "1",
      ap.tbl.item(0, 0).text())

title("10. 表头不一致：标红 + 跳过")
ap.tables.append({"title": "缺列.xlsx", "df": pd.DataFrame({"客户": ["孤儿"]}),
                  "path": "", "sheet": ""})
ap.rebuild()
app.processEvents()
check("不一致的那行标红", ap.tbl.item(3, 4).foreground().color().name() == au.C_BAD.lower(),
      ap.tbl.item(3, 4).foreground().color().name())
check("不一致的表不参与追加", len(ap.result) == 100, str(len(ap.result)))
check("表头提示变红并说明张数",
      "1 张表不一致" in ap.lbl_head.text(), ap.lbl_head.text())

title("11. 导出：与多表合并同一套渲染")
tmp = Path(tempfile.mkdtemp())
out = tmp / "追加.xlsx"
au.QFileDialog.getSaveFileName = staticmethod(lambda *a, **k: (str(out), ""))
ap.export_result()
app.processEvents()
check("文件已生成", out.exists(), str(out))
check("导出后第 5 步完成",
      ap.steps.states() == ["done", "done", "done", "done", "done"], str(ap.steps.states()))
back = pd.read_excel(out)
check("读回行数一致", len(back) == 100, str(back.shape))
check("读回列一致", list(back.columns) == ["序号", "来源表", "客户", "金额"],
      str(list(back.columns)))
from openpyxl import load_workbook
ws = load_workbook(out).active
check("表头蓝底（与多表合并一致）",
      str(ws["A1"].fill.start_color.rgb).upper() == "FFBBDEFB",
      str(ws["A1"].fill.start_color.rgb))
check("表头加粗", ws["A1"].font.bold is True)
check("冻结首行", ws.freeze_panes == "A2", str(ws.freeze_panes))
check("数据行有边框", ws["A2"].border.left.style is not None)

title("12. 切回其它模块，状态不丢")
w.module_bar.set_current(ui_main.PAGE_MERGE)
app.processEvents()
check("回到横向合并页", w.stack.currentIndex() == ui_main.PAGE_MERGE)
check("合并工具栏动作恢复", all(a.isVisible() for a in w._merge_actions))
check("追加页数据仍在", len(ap.result) == 100, str(len(ap.result)))
w.module_bar.set_current(ui_main.PAGE_SINGLE)
app.processEvents()
check("切到单表页再回纵向页", w.stack.currentIndex() == ui_main.PAGE_SINGLE)
w.module_bar.set_current(ui_main.PAGE_APPEND)
app.processEvents()
check("追加页步骤状态保留", ap.steps.states()[-1] == "done", str(ap.steps.states()))

title("13. 清空全部")
ap.clear_all()
app.processEvents()
check("清空后无表", ap.tables == [] and ap.result.empty)
check("清空后回到第 1 步", ap.steps.states()[0] == "active", str(ap.steps.states()))
check("导出按钮禁用", not ap.btn_export.isEnabled())

w.close()
print("\n" + "=" * 70)
print("RESULT =", "PASS" if ok else "FAIL")
sys.exit(0 if ok else 1)
