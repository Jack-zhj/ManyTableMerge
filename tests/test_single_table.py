"""单表处置验收：列运算 / 排名 / 全表替换 / 检索标黄 / 透视表 + 模块切换。

计算层和界面一起测，跑法：
    python tests/test_single_table.py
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

import exporter
import single_table as st
import table_ops as ops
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


DF = pd.DataFrame({
    "客户名称": ["华信通信华南分公司业务平台", "远通通信东江分公司计费系统",
                 "联达网络南岭分公司客服系统", "华信通信华南分公司归档文件系统"],
    "地区": ["华东", "华南", "华南", "华东"],
    "合同金额": [100, 250, 120, 80],
    "回款金额": [90, 250, 60, 80],
    "数量": ["1,200", "800", "1,000", "—"],
    "备注": ["华东-重点", "普通", None, "重点客户"],
})

title("1. 数值列识别与列运算")
nums = ops.numeric_columns(DF)
check("识别出 3 个数值列", nums == ["合同金额", "回款金额", "数量"], str(nums))
rows = ops.column_stats(DF, ["合同金额"], ops.AGG_OPS)
got = {r["操作"]: r["结果"] for r in rows}
check("求和 = 550", got[ops.AGG_SUM] == 550, str(got))
check("平均值 = 137.5", got[ops.AGG_MEAN] == 137.5, str(got))
check("中位数 = 110", got[ops.AGG_MEDIAN] == 110, str(got))
check("最大差值（极差）= 170", got[ops.AGG_RANGE] == 170, str(got))
qty = {r["操作"]: r["结果"] for r in ops.column_stats(DF, ["数量"], ops.AGG_OPS)}
check("带千分位的文本列也能算：求和 3000", qty[ops.AGG_SUM] == 3000, str(qty))
check("「—」这类占位符算作空值（样本 3 个）",
      ops.column_stats(DF, ["数量"], [ops.AGG_SUM])[0]["样本"] == 3,
      str(ops.column_stats(DF, ["数量"], [ops.AGG_SUM])[0]))
all_rows = ops.column_stats(DF, nums, [ops.AGG_SUM])
check("全表扩展：3 列各一条结果", len(all_rows) == 3, str(len(all_rows)))
check("没有数值的列返回空结果而不是报错",
      ops.column_stats(pd.DataFrame({"名称": ["a", "b"]}), ["名称"], [ops.AGG_SUM])[0]["结果"] is None)

title("2. 列排名（升序 / 降序 / 并列 / 全表）")
r_up, added = ops.apply_rank(DF, ["合同金额"], ascending=True)
check("升序：1 = 最小值", r_up[added[0]].tolist() == [2, 4, 3, 1], str(r_up[added[0]].tolist()))
r_dn, added2 = ops.apply_rank(DF, ["合同金额"], ascending=False)
check("降序：1 = 最大值", r_dn[added2[0]].tolist() == [3, 1, 2, 4], str(r_dn[added2[0]].tolist()))
tie = pd.DataFrame({"v": [250, 250, 80]})
rt, at = ops.apply_rank(tie, ["v"], ascending=False)
check("并列同名次、后面跳号（1,1,3）", rt[at[0]].tolist() == [1, 1, 3], str(rt[at[0]].tolist()))
r_all, added_all = ops.apply_rank(DF, nums, ascending=False)
check("全表扩展：每个数值列都新增排名列", len(added_all) == 3, str(added_all))
check("排名不改变原列", r_all["合同金额"].tolist() == [100, 250, 120, 80], str(r_all["合同金额"].tolist()))
dup = pd.DataFrame({"v": [1, 2], "v排名": [9, 9]})
rd, ad = ops.apply_rank(dup, ["v"], True)
check("重名自动加后缀", ad[0] == "v排名_2" and ad[0] in rd.columns, str(ad))

title("3. 全局替换：只替换命中的内容")
out, cells, hits = ops.replace_cells(DF, "华信通信", "华信通信集团")
check("改了 2 个单元格", cells == 2, f"cells={cells} hits={hits}")
check("只替换命中片段，前后文字保留",
      out["客户名称"].iloc[0] == "华信通信集团华南分公司业务平台", out["客户名称"].iloc[0])
check("未命中的单元格原样不动",
      out["客户名称"].iloc[1] == "远通通信东江分公司计费系统", out["客户名称"].iloc[1])
out2, c2, _ = ops.replace_cells(DF, "华东", "华东区", whole=True)
check("整格匹配：只换整格等于「华东」的 2 格", c2 == 2, str(c2))
check("整格匹配不碰「华东-重点」", out2["备注"].iloc[0] == "华东-重点", out2["备注"].iloc[0])
out3, c3, _ = ops.replace_cells(DF, "华东", "华东区", columns=["备注"])
check("限定列：只动「备注」列", c3 == 1 and out3["地区"].tolist() == DF["地区"].tolist(),
      f"cells={c3} 地区={out3['地区'].tolist()}")
case_df = pd.DataFrame({"t": ["ABCabc"]})
out4, c4, h4 = ops.replace_cells(case_df, "abc", "X")
check("默认不区分大小写：1 格 2 处", c4 == 1 and h4 == 2, f"cells={c4} hits={h4}")
out5, c5, _ = ops.replace_cells(case_df, "abc", "X", case=True)
check("区分大小写只换小写那处", c5 == 1 and out5["t"].iloc[0] == "ABCX", out5["t"].iloc[0])
out6, c6, _ = ops.replace_cells(DF, "nan", "X")
check("空单元格不会被当成 nan 文本替换", c6 == 0, str(c6))
out7, c7, _ = ops.replace_cells(DF, "华信通信", "")
check("替换为空 = 只删掉命中的片段",
      out7["客户名称"].iloc[0] == "华南分公司业务平台", out7["客户名称"].iloc[0])
num_out, nc, _ = ops.replace_cells(pd.DataFrame({"v": [100, 200]}), "100", "300", whole=True)
check("数值列整格替换后仍是数字", pd.api.types.is_numeric_dtype(num_out["v"]),
      str(num_out["v"].dtype) + " " + str(num_out["v"].tolist()))

title("4. 全表检索")
hit = ops.search_cells(DF, "华东")
check("命中 3 处，按行→列排序", hit == [(0, 1), (0, 5), (3, 1)], str(hit))
check("大小写敏感选项生效",
      ops.search_cells(pd.DataFrame({"t": ["ABC"]}), "abc", case=True) == []
      and ops.search_cells(pd.DataFrame({"t": ["ABC"]}), "abc") == [(0, 0)])
check("数字单元格也能检索到", ops.search_cells(DF, "250") == [(1, 2), (1, 3)],
      str(ops.search_cells(DF, "250")))
check("空值不会被检索为 nan", ops.search_cells(DF, "nan") == [])
check("空关键字返回空", ops.search_cells(DF, "  ") == [])

title("5. 透视表")
p = ops.build_pivot(DF, ["地区"], None, ["合同金额"], "求和")
check("按地区汇总：2 行", len(p) == 2, str(p.to_dict("records")))
check("华东 = 180", int(p.loc[p["地区"] == "华东", "合同金额"].iloc[0]) == 180)
check("华南 = 370", int(p.loc[p["地区"] == "华南", "合同金额"].iloc[0]) == 370)
pc = ops.build_pivot(DF, ["地区"], "备注", ["合同金额"], "求和")
check("列字段展开成普通列名（含「（空白）」组）",
      any("空白" in str(c) for c in pc.columns), str(list(pc.columns)))
pm = ops.build_pivot(DF, ["地区", "客户名称"], None, ["合同金额"], "平均值")
check("多行字段 + 平均值", len(pm) == 4 and "客户名称" in pm.columns, str(pm.shape))
pn = ops.build_pivot(DF, ["地区"], None, ["数量"], "计数")
check("计数可用于文本列", int(pn["数量"].sum()) == 4, str(pn.to_dict("records")))
ptxt = ops.build_pivot(pd.DataFrame({"地区": ["华东", "华南", "华东"],
                                     "数量": ["1,200", "800", "1,000"]}),
                       ["地区"], None, ["数量"], "求和")
check("文本数值列按数字求和，不做字符串拼接",
      ptxt.set_index("地区")["数量"].to_dict() == {"华东": 2200, "华南": 800},
      str(ptxt.to_dict("records")))
pmean = ops.build_pivot(pd.DataFrame({"地区": ["华东", "华东"], "数量": ["1,200", "800"]}),
                        ["地区"], None, ["数量"], "平均值")
check("文本数值列也能算平均值", abs(float(pmean["数量"].iloc[0]) - 1000) < 1e-9,
      str(pmean.to_dict("records")))
for bad, tag in (( ([], None, ["合同金额"], "求和"), "没选行字段要报错"),
                 ((["地区"], None, [], "求和"), "没选值字段要报错")):
    try:
        ops.build_pivot(DF, bad[0], bad[1], bad[2], bad[3])
        check(tag, False)
    except ValueError:
        check(tag, True)

title("6. 导出：可空排名列不会写成 <NA>")
tmp = Path(tempfile.mkdtemp())
ranked, _ = ops.apply_rank(DF, ["数量"], True)     # 数量有 1 个非数字 → 排名有空值
pj = tmp / "ranked.xlsx"
exporter.export_xlsx(ranked, str(pj), sheet_name="test")
back = pd.read_excel(pj)
check("读回的排名列没有 <NA> 文本",
      "<NA>" not in back.astype(str).values, str(back["数量排名"].tolist()))
check("空排名读回是空值", bool(pd.isna(back["数量排名"].iloc[3])),
      str(back["数量排名"].tolist()))

title("7. 界面：模块切换 + 单表处置")
app = QApplication.instance() or QApplication(sys.argv)
st.QMessageBox.question = staticmethod(lambda *a, **k: st.QMessageBox.Yes)
st.QMessageBox.information = staticmethod(lambda *a, **k: None)
st.QMessageBox.warning = staticmethod(lambda *a, **k: None)
ui_main.QMessageBox.information = staticmethod(lambda *a, **k: None)
ui_main.QMessageBox.warning = staticmethod(lambda *a, **k: None)

w = ui_main.MainWindow()
w.show()
app.processEvents()
check("默认停在横向合并页", w.stack.currentIndex() == ui_main.PAGE_MERGE,
      str(w.stack.currentIndex()))
check("模块顺序：横向 / 纵向 / 单表",
      [b.text() for b in w.module_bar._btns] == ["多表横向合并", "多表纵向合并", "单表处置"],
      str([b.text() for b in w.module_bar._btns]))
check("工具栏合并动作可见", all(a.isVisible() for a in w._merge_actions))
w.module_bar.set_current(ui_main.PAGE_SINGLE)
app.processEvents()
check("可切到单表处置页", w.stack.currentIndex() == ui_main.PAGE_SINGLE and w.single_page.isVisible())
check("切到单表页后合并动作隐藏", all(not a.isVisible() for a in w._merge_actions),
      str([a.isVisible() for a in w._merge_actions]))

sp = w.single_page
sp.set_frame(DF, "客户台账.xlsx")
check("载入后表格 4 行 6 列", (sp.model.rowCount(), sp.model.columnCount()) == (4, 6),
      f"{sp.model.rowCount()}×{sp.model.columnCount()}")
check("列清单 6 项", sp.list_cols.count() == 6, str(sp.list_cols.count()))
check("默认勾选第一个数值列", sp._checked(sp.list_cols) == ["合同金额"], str(sp._checked(sp.list_cols)))
check("默认行字段选第一个文本列", sp._checked(sp.list_rows) == ["客户名称"],
      str(sp._checked(sp.list_rows)))
check("值字段默认合同金额", sp.cmb_pval.currentText() == "合同金额", sp.cmb_pval.currentText())
check("工具页签三个", sp.tool_switch._btns[0].text().startswith("②")
      and len(sp.tool_switch._btns) == 3,
      " / ".join(b.text() for b in sp.tool_switch._btns))

title("8. 界面：列运算")
sp.cmb_op.setCurrentText("求和")
sp.do_calc()
check("结果表 1 行", sp.tbl_result.rowCount() == 1, str(sp.tbl_result.rowCount()))
check("结果 = 550", sp.tbl_result.item(0, 2).text() == "550", sp.tbl_result.item(0, 2).text())
check("结果说明在 tooltip 里", "4 个数值" in sp.tbl_result.item(0, 2).toolTip(),
      sp.tbl_result.item(0, 2).toolTip())
sp.rb_all.setChecked(True)
sp.do_calc()
check("扩展到全表：3 条结果", sp.tbl_result.rowCount() == 3, str(sp.tbl_result.rowCount()))
sp.cmb_op.setCurrentText("排名（降序）")
sp.rb_sel.setChecked(True)
sp._check_all(sp.list_cols, False)
for i in range(sp.list_cols.count()):
    it = sp.list_cols.item(i)
    it.setCheckState(Qt.Checked if it.text() == "合同金额" else Qt.Unchecked)
sp.do_calc()
check("新增「合同金额排名」列", "合同金额排名" in sp.work_df.columns, str(list(sp.work_df.columns)))
check("降序 1 = 最大值", sp.work_df["合同金额排名"].tolist() == [1, 2, 3, 4],
      str(sp.work_df["合同金额排名"].tolist()))
check("排名同时把整表按金额从大到小排好",
      sp.work_df["合同金额"].tolist() == [250, 120, 100, 80]
      and sp.work_df["客户名称"].iloc[0] == "远通通信东江分公司计费系统",
      str(sp.work_df["合同金额"].tolist()))
check("排名后标记为已改动", sp._dirty and sp.btn_reset.isEnabled())
check("排名结果表写着已新增", sp.tbl_result.item(0, 2).text() == "已新增",
      sp.tbl_result.item(0, 2).text())
sp.rb_all.setChecked(True)
sp.do_calc()
check("再对全表排名不会产生「排名排名」列",
      not any(str(c).endswith("排名排名") for c in sp.work_df.columns),
      str(list(sp.work_df.columns)))

title("9. 界面：整表排序（整行一起移动，不错位）")
sp.reset_table()
app.processEvents()
check("恢复原表后行序也还原", sp.work_df["合同金额"].tolist() == [100, 250, 120, 80],
      str(sp.work_df["合同金额"].tolist()))
sp.rb_sel.setChecked(True)
sp._check_all(sp.list_cols, False)
for i in range(sp.list_cols.count()):
    it = sp.list_cols.item(i)
    it.setCheckState(Qt.Checked if it.text() == "合同金额" else Qt.Unchecked)
sp.cmb_op.setCurrentText("排序（升序）")
sp.do_calc()
check("升序：整表按金额从小到大", sp.work_df["合同金额"].tolist() == [80, 100, 120, 250],
      str(sp.work_df["合同金额"].tolist()))
check("同一行的其它列跟着一起走，没有错位",
      sp.work_df["客户名称"].tolist() == ["华信通信华南分公司归档文件系统",
                                          "华信通信华南分公司业务平台",
                                          "联达网络南岭分公司客服系统",
                                          "远通通信东江分公司计费系统"]
      and sp.work_df["回款金额"].tolist() == [80, 90, 60, 250]
      and sp.work_df["备注"].tolist()[:2] == ["重点客户", "华东-重点"]
      and pd.isna(sp.work_df["备注"].iloc[2])
      and sp.work_df["备注"].iloc[3] == "普通",
      str(sp.work_df[["客户名称", "回款金额", "备注"]].to_dict("records")))
check("全表行数一行不少", len(sp.work_df) == len(DF), str(len(sp.work_df)))
check("结果表写已重排", sp.tbl_result.item(0, 2).text() == "已重排",
      sp.tbl_result.item(0, 2).text())
check("表头三角标在刚排过的列上",
      sp.view.horizontalHeader().sortIndicatorSection() == list(sp.work_df.columns).index("合同金额"),
      str(sp.view.horizontalHeader().sortIndicatorSection()))
check("排序算作已改动，可恢复原表", sp._sorted and sp.btn_reset.isEnabled())
sp.cmb_op.setCurrentText("排序（降序）")
sp.do_calc()
check("降序：最大在前", sp.work_df["合同金额"].tolist() == [250, 120, 100, 80],
      str(sp.work_df["合同金额"].tolist()))
check("降序时客户名仍与金额同行",
      sp.work_df["客户名称"].iloc[0] == "远通通信东江分公司计费系统",
      sp.work_df["客户名称"].iloc[0])
check("排序后勾选的列仍是「合同金额」", sp._checked(sp.list_cols) == ["合同金额"],
      str(sp._checked(sp.list_cols)))

title("10. 界面：检索标黄 + 下一处")
sp.ed_search.setText("华东")
sp.do_search()
check("检索到 3 处", len(sp._matches) == 3, str(sp._matches))
check("提示显示第 1 处", sp.lbl_match.text() == "3 处 · 第 1 处", sp.lbl_match.text())
check("命中单元格标黄",
      sp.model.data(sp.model.index(2, 5), Qt.BackgroundRole).name() == st.HL_CELL.lower(),
      sp.model.data(sp.model.index(2, 5), Qt.BackgroundRole).name())
check("当前这一处用深黄",
      sp.model.data(sp.model.index(2, 1), Qt.BackgroundRole).name() == st.HL_CUR.lower(),
      sp.model.data(sp.model.index(2, 1), Qt.BackgroundRole).name())
sp.jump(1)
check("下一处 → 第 2 处", sp._match_i == 1 and sp.lbl_match.text() == "3 处 · 第 2 处",
      sp.lbl_match.text())
check("当前高亮跟着移动",
      sp.model.data(sp.model.index(2, 5), Qt.BackgroundRole).name() == st.HL_CUR.lower(),
      sp.model.data(sp.model.index(2, 5), Qt.BackgroundRole).name())
sp.jump(1); sp.jump(1)
check("走到末尾会回到第 1 处", sp._match_i == 0, str(sp._match_i))
sp.ed_search.setText("不存在的词"); sp.do_search()
check("没找到时给出提示、按钮禁用",
      sp.lbl_match.text() == "没有找到" and not sp.btn_next.isEnabled(), sp.lbl_match.text())

title("11. 界面：替换与撤销")
sp.ed_find.setText("华信通信")
sp.ed_repl.setText("华信通信集团")
sp.do_replace()
check("替换 2 个单元格", sp.lbl_replace.text().startswith("已替换 2 个单元格"), sp.lbl_replace.text())
check("表里的值已变（行序已重排，按内容找）",
      "华信通信集团华南分公司业务平台" in sp.work_df["客户名称"].tolist(),
      str(sp.work_df["客户名称"].tolist()))
check("撤销按钮可用", sp.btn_undo.isEnabled())
sp.undo_replace()
check("撤销后恢复原值",
      "华信通信华南分公司业务平台" in sp.work_df["客户名称"].tolist(),
      str(sp.work_df["客户名称"].tolist()))
check("撤销后按钮变灰", not sp.btn_undo.isEnabled())

title("12. 界面：恢复原表")
sp.reset_table()
check("恢复后没有排名列", "合同金额排名" not in sp.work_df.columns, str(list(sp.work_df.columns)))
check("恢复后行数列数与原表一致", sp.work_df.shape == DF.shape, str(sp.work_df.shape))
check("恢复后不再显示已改动", not sp._dirty and not sp.btn_reset.isEnabled())

title("13. 界面：透视表")
sp._check_all(sp.list_rows, False)
for i in range(sp.list_rows.count()):
    it = sp.list_rows.item(i)
    it.setCheckState(Qt.Checked if it.text() == "地区" else Qt.Unchecked)
sp.cmb_pcol.setCurrentText(st.NONE_TXT)
sp.cmb_pagg.setCurrentText("求和")
piv, desc = sp._make_pivot()
check("界面透视：2 行", len(piv) == 2, str(piv.to_dict("records")))
check("描述里带字段信息", "行：地区" in desc and "求和" in desc, desc)
dlg = st.PivotDialog(piv, desc)
check("透视结果窗口能建出来", dlg.model.rowCount() == 2 and dlg.df.shape == piv.shape,
      f"{dlg.model.rowCount()}×{dlg.model.columnCount()}")
dlg.close()

sp.cmb_pval.setCurrentText("客户名称")
sp.cmb_pagg.setCurrentText("平均值")
try:
    sp._make_pivot()
    check("非数值列做平均值要给出明确错误", False)
except ValueError as e:
    check("非数值列做平均值要给出明确错误", "不是数值列" in str(e), str(e))

title("14. 切回横向合并，状态不丢")
sp.tool_switch.set_current(2)
app.processEvents()
w.module_bar.set_current(ui_main.PAGE_MERGE)
app.processEvents()
check("回到横向合并页", w.stack.currentIndex() == ui_main.PAGE_MERGE)
check("合并动作重新出现", all(a.isVisible() for a in w._merge_actions))
check("单表页数据仍在", sp.model.rowCount() == 4, str(sp.model.rowCount()))
w.module_bar.set_current(ui_main.PAGE_SINGLE)
app.processEvents()
check("再切回单表页，页签仍是透视表", sp.tool_stack.currentIndex() == 2,
      str(sp.tool_stack.currentIndex()))

title("15. 上传文件：空首表自动跳过、Sheet 切换")
book = tmp / "多表.xlsx"
with pd.ExcelWriter(book) as xw:
    pd.DataFrame().to_excel(xw, sheet_name="封面", index=False)
    pd.DataFrame({"客户": ["甲", "乙"], "金额": [1, 2]}).to_excel(xw, sheet_name="数据", index=False)
st.QFileDialog.getOpenFileName = staticmethod(lambda *a, **k: (str(book), ""))
sp.upload()
check("自动跳到有数据的 Sheet", sp._sheet_cur == "数据" and sp.model.rowCount() == 2,
      f"sheet={sp._sheet_cur} rows={sp.model.rowCount()}")
check("文件名带 Sheet 名", sp.lbl_file.text().endswith("· 数据"), sp.lbl_file.text())
sp.cmb_sheet.setCurrentText("封面")
check("切到空表时保持原表并退回原 Sheet",
      sp.model.rowCount() == 2 and sp.cmb_sheet.currentText() == "数据",
      f"rows={sp.model.rowCount()} combo={sp.cmb_sheet.currentText()}")
w.close()

print("\n" + "=" * 70)
print("结论:", "全部通过" if ok else "存在失败")
sys.exit(0 if ok else 1)
