"""多表纵向合并界面：表头一致的多张表按顺序往下摞，行号 / 序号跨表连续。

五个步骤（彩色编号 chip + 卡片徽标）：
  ① 导入表格 → ② 排列顺序 → ③ 追加设置 → ④ 生成预览 → ⑤ 导出结果

与「多表横向合并」不同：这里不做键关联，只把列一样的表往下摞；
序号是「表1 1–50、表2 51–80、表3 81–100」这种跨表连续的编号。
"""
from __future__ import annotations

import os

import pandas as pd
from PyQt5.QtCore import Qt, pyqtSignal
from PyQt5.QtGui import QColor
from PyQt5.QtWidgets import (QAbstractItemView, QApplication, QCheckBox, QFileDialog,
                             QFrame, QHBoxLayout, QHeaderView, QLabel, QLineEdit,
                             QMessageBox, QPushButton, QSizePolicy, QSpinBox,
                             QSplitter, QTableView, QTableWidget, QTableWidgetItem,
                             QVBoxLayout, QWidget)

import append_ops as ops
import excel_io
from single_table import GridModel
from ui_common import StepBar

APPEND_STEPS = [("1", "导入表格"), ("2", "排列顺序"), ("3", "追加设置"),
                ("4", "生成预览"), ("5", "导出结果")]

C_OK = "#17784A"      # 表头一致
C_ORDER = "#B26A00"   # 列名同、顺序不同
C_BAD = "#C0392B"     # 缺列 / 多列
C_GREY = "#9AA8BC"    # 空表


class AppendPage(QWidget):
    message = pyqtSignal(str)      # 交给主窗口状态栏

    def __init__(self, parent=None):
        super().__init__(parent)
        self.tables: list[dict] = []       # {title, df, path, sheet}，顺序即追加次序
        self.result = pd.DataFrame()
        self.ranges: list[dict] = []
        self._checks: list[dict] = []
        self._exported = False
        self._exported_path = ""
        self._rebuilding = False
        self._loading = False
        self.model = GridModel()
        self._build()
        self._sync()

    # ------------------------------------------------------------ 卡片
    def _card(self, num: str, title: str, subtitle: str = "",
              right: list[QWidget] | None = None) -> tuple[QFrame, QVBoxLayout]:
        frame = QFrame()
        frame.setObjectName("card")
        lay = QVBoxLayout(frame)
        lay.setContentsMargins(13, 10, 13, 11)
        lay.setSpacing(8)

        head = QHBoxLayout()
        head.setSpacing(9)
        if num:
            badge = QLabel(num)
            badge.setObjectName("cardNum")
            badge.setFixedSize(22, 22)
            badge.setAlignment(Qt.AlignCenter)
            badge.setToolTip(f"步骤 {num}：{title}")
            head.addWidget(badge)
        t = QLabel(title)
        t.setObjectName("cardTitle")
        head.addWidget(t)
        if subtitle:
            sub = QLabel(subtitle)
            sub.setObjectName("cardSub")
            sub.setWordWrap(True)
            sub.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
            head.addWidget(sub, 1)
        else:
            head.addStretch(1)
        for w in (right or []):
            head.addWidget(w)
        lay.addLayout(head)
        return frame, lay

    def _tiny(self, text: str, tip: str = "") -> QPushButton:
        b = QPushButton(text)
        b.setProperty("class", "ghost")
        b.setStyleSheet("QPushButton { padding: 2px 9px; font-size: 12px; }")
        if tip:
            b.setToolTip(tip)
        return b

    # ------------------------------------------------------------ UI
    def _build(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(10)

        self.steps = StepBar(APPEND_STEPS)
        root.addWidget(self.steps)

        split = QSplitter(Qt.Horizontal)
        split.setHandleWidth(10)
        split.setChildrenCollapsible(False)
        split.addWidget(self._left_col())
        split.addWidget(self._right_col())
        split.setSizes([520, 780])
        self.split = split
        root.addWidget(split, 1)

    def _left_col(self) -> QWidget:
        host = QWidget()
        lay = QVBoxLayout(host)
        lay.setContentsMargins(2, 2, 4, 2)
        lay.setSpacing(10)

        # ---- ① 导入表格
        self.btn_add = QPushButton("＋ 添加表格")
        self.btn_add.setProperty("class", "primary")
        self.btn_add.setToolTip("选择一个或多个表格；每个 Sheet 单独列出，表头一致才能追加")
        self.btn_add.clicked.connect(self.add_files)

        self.btn_folder = QPushButton("导入文件夹")
        self.btn_folder.setProperty("class", "ghost")
        self.btn_folder.setToolTip("递归导入文件夹里的全部表格（xlsx / xls / csv / html）")
        self.btn_folder.clicked.connect(self.import_folder)

        self.btn_clear = QPushButton("清空全部")
        self.btn_clear.setProperty("class", "danger")
        self.btn_clear.setToolTip("清空已添加的表与预览结果（不动磁盘原文件）")
        self.btn_clear.clicked.connect(self.clear_all)

        box, bl = self._card("1", "导入表格",
                             "同一文件的多个 Sheet 会分别列出；表头一致才能追加")
        row = QHBoxLayout()
        row.setSpacing(8)
        row.addWidget(self.btn_add)
        row.addWidget(self.btn_folder)
        row.addWidget(self.btn_clear)
        row.addStretch(1)
        bl.addLayout(row)

        self.lbl_sum = QLabel("尚未添加表格")
        self.lbl_sum.setObjectName("statText")
        bl.addWidget(self.lbl_sum)

        self.lbl_head = QLabel("添加后自动检查表头是否一致")
        self.lbl_head.setObjectName("hint")
        self.lbl_head.setWordWrap(True)
        bl.addWidget(self.lbl_head)
        lay.addWidget(box)

        # ---- ② 排列顺序
        self.btn_up = self._tiny("↑ 上移", "把选中的表往前挪一位（更早追加）")
        self.btn_down = self._tiny("↓ 下移", "把选中的表往后挪一位")
        self.btn_top = self._tiny("置顶", "把选中的表放到第 1 位")
        self.btn_bottom = self._tiny("置底", "把选中的表放到最后一位")
        self.btn_del = self._tiny("移除", "从追加清单里去掉选中的表")
        self.btn_up.clicked.connect(lambda: self._move(-1))
        self.btn_down.clicked.connect(lambda: self.move(1))
        self.btn_top.clicked.connect(lambda: self._move_edge(False))
        self.btn_bottom.clicked.connect(lambda: self._move_edge(True))
        self.btn_del.clicked.connect(self.remove_current)

        box2, bl2 = self._card("2", "排列顺序",
                               "序号就是追加次序；双击「序号」可直接改成想要的位次")
        self.tbl = QTableWidget(0, 5)
        self.tbl.setHorizontalHeaderLabels(["序号", "表格", "行数", "序号区间", "表头"])
        self.tbl.verticalHeader().setVisible(False)
        self.tbl.setAlternatingRowColors(True)
        self.tbl.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tbl.setSelectionMode(QAbstractItemView.SingleSelection)
        self.tbl.setEditTriggers(QAbstractItemView.DoubleClicked
                                 | QAbstractItemView.EditKeyPressed)
        hh = self.tbl.horizontalHeader()
        hh.setSectionResizeMode(QHeaderView.Interactive)
        hh.setSectionResizeMode(1, QHeaderView.Stretch)
        for c, w in ((0, 46), (2, 56), (3, 116), (4, 86)):
            self.tbl.setColumnWidth(c, w)
        self.tbl.verticalHeader().setDefaultSectionSize(26)
        self.tbl.itemChanged.connect(self._on_item_changed)
        self.tbl.itemSelectionChanged.connect(self._sync)
        bl2.addWidget(self.tbl, 1)

        row2 = QHBoxLayout()
        row2.setSpacing(6)
        for b in (self.btn_up, self.btn_down, self.btn_top, self.btn_bottom):
            row2.addWidget(b)
        row2.addStretch(1)
        row2.addWidget(self.btn_del)
        bl2.addLayout(row2)

        self.lbl_order = QLabel("追加次序：—")
        self.lbl_order.setObjectName("hint")
        self.lbl_order.setWordWrap(True)
        bl2.addWidget(self.lbl_order)
        lay.addWidget(box2, 1)
        return host

    def _right_col(self) -> QWidget:
        host = QWidget()
        lay = QVBoxLayout(host)
        lay.setContentsMargins(0, 2, 2, 2)
        lay.setSpacing(10)

        # ---- ③ 追加设置
        self.chk_source = QCheckBox("添加「来源表」列")
        self.chk_source.setChecked(True)
        self.chk_source.setToolTip("每行标注它来自哪张表，方便后续筛选与核对")
        self.ed_source = QLineEdit(ops.DEFAULT_SOURCE)
        self.ed_source.setFixedWidth(112)
        self.ed_source.setToolTip("来源列的列名")
        self.chk_source.toggled.connect(self._refresh)

        self.chk_seq = QCheckBox("添加连续序号")
        self.chk_seq.setChecked(True)
        self.chk_seq.setToolTip("从起始号开始，跨表连续往下编号；不改原表数据")
        self.ed_seq = QLineEdit(ops.DEFAULT_SEQ)
        self.ed_seq.setFixedWidth(88)
        self.ed_seq.setToolTip("序号列的列名")
        self.sp_start = QSpinBox()
        self.sp_start.setRange(1, 9_999_999)
        self.sp_start.setValue(1)
        self.sp_start.setFixedWidth(92)
        self.sp_start.setToolTip("第 1 张表的第一行从几号开始")
        self.sp_step = QSpinBox()
        self.sp_step.setRange(1, 9999)
        self.sp_step.setValue(1)
        self.sp_step.setFixedWidth(66)
        self.sp_step.setToolTip("每往下一行加几（默认 1）")
        self.chk_seq.toggled.connect(self._refresh)
        self.sp_start.valueChanged.connect(self._refresh)
        self.sp_step.valueChanged.connect(self._refresh)
        for ed in (self.ed_source, self.ed_seq):
            ed.editingFinished.connect(self._refresh)

        self.chk_loose = QCheckBox("列名相同即可（顺序不同时按基准表列序对齐）")
        self.chk_loose.setToolTip("不勾：列名与顺序都必须完全一致\n"
                                  "勾选：列名集合相同就允许追加，按第 1 张表的列顺序对齐")
        self.chk_loose.toggled.connect(self._refresh)

        box, bl = self._card("3", "追加设置",
                             "50 + 30 + 20 行 → 序号 1 ~ 100，跨表连续")
        r1 = QHBoxLayout()
        r1.setSpacing(8)
        r1.addWidget(self.chk_source)
        r1.addWidget(self.ed_source)
        r1.addStretch(1)
        bl.addLayout(r1)

        r2 = QHBoxLayout()
        r2.setSpacing(8)
        r2.addWidget(self.chk_seq)
        r2.addWidget(self.ed_seq)
        lab1 = QLabel("起始")
        lab1.setObjectName("hint")
        r2.addWidget(lab1)
        r2.addWidget(self.sp_start)
        lab2 = QLabel("步长")
        lab2.setObjectName("hint")
        r2.addWidget(lab2)
        r2.addWidget(self.sp_step)
        r2.addStretch(1)
        bl.addLayout(r2)

        bl.addWidget(self.chk_loose)
        lay.addWidget(box)

        # ---- ④ 生成预览
        self.btn_build = QPushButton("生成预览")
        self.btn_build.setProperty("class", "primary")
        self.btn_build.setToolTip("按当前顺序与设置重新拼一次（改设置后也会自动重算）")
        self.btn_build.clicked.connect(self.rebuild)

        box2, bl2 = self._card("4", "生成预览", "", right=[self.btn_build])
        self.lbl_stat = QLabel("—")
        self.lbl_stat.setObjectName("statText")
        bl2.addWidget(self.lbl_stat)

        self.lbl_ranges = QLabel("追加次序：—")
        self.lbl_ranges.setObjectName("hint")
        self.lbl_ranges.setWordWrap(True)
        bl2.addWidget(self.lbl_ranges)

        self.view = QTableView()
        self.view.setModel(self.model)
        self.view.setSortingEnabled(False)
        self.view.setAlternatingRowColors(True)
        self.view.setWordWrap(False)
        self.view.setSelectionBehavior(QAbstractItemView.SelectItems)
        self.view.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.view.horizontalHeader().setDefaultSectionSize(116)
        self.view.verticalHeader().setDefaultSectionSize(24)
        bl2.addWidget(self.view, 1)

        tip = QLabel("「序号」跨表连续；纵向表头 = 追加后的行号（第 1 行 = 表 1 第一行）")
        tip.setObjectName("hint")
        tip.setWordWrap(True)
        bl2.addWidget(tip)
        lay.addWidget(box2, 1)

        # ---- ⑤ 导出结果
        self.btn_export = QPushButton("导出结果")
        self.btn_export.setProperty("class", "primary")
        self.btn_export.setToolTip("导出 xlsx / csv；xlsx 样式与多表横向合并一致")
        self.btn_export.clicked.connect(self.export_result)

        box3, bl3 = self._card("5", "导出结果")
        r3 = QHBoxLayout()
        r3.setSpacing(10)
        r3.addWidget(self.btn_export)
        self.lbl_export = QLabel("与多表横向合并同一套渲染：蓝底表头、全表边框、冻结首行；"
                                 "导出完整结果（预览只显示前 2000 行）")
        self.lbl_export.setObjectName("hint")
        self.lbl_export.setWordWrap(True)
        r3.addWidget(self.lbl_export, 1)
        bl3.addLayout(r3)
        lay.addWidget(box3)
        return host

    # ------------------------------------------------------------ 状态同步
    def msg(self, text: str):
        """发给主窗口状态栏。"""
        self.message.emit(text)

    def _cur_index(self) -> int:
        r = self.tbl.currentRow()
        return r if 0 <= r < len(self.tables) else -1

    def _sync_inputs(self):
        on_src = self.chk_source.isChecked()
        on_seq = self.chk_seq.isChecked()
        self.ed_source.setEnabled(on_src)
        self.ed_seq.setEnabled(on_seq)
        self.sp_start.setEnabled(on_seq)
        self.sp_step.setEnabled(on_seq)
        if on_seq:
            self.sp_start.setToolTip(f"第 1 张表的第一行从几号开始（当前结果 "
                                     f"{len(self.result):,} 行）")
            self.sp_step.setToolTip("每往下一行加几")
        else:
            self.sp_start.setToolTip("勾选「添加连续序号」后才能设置起始号")

    def _sync_steps(self):
        n = len(self.tables)
        built = not self.result.empty
        if self._exported and built:
            st = ["done"] * 5
        elif built:
            st = ["done", "done", "done", "done", "active"]
        elif n:
            st = ["done", "done", "active", "todo", "todo"]
        else:
            st = ["active", "todo", "todo", "todo", "todo"]
        self.steps.set_states(st)

    def _sync(self):
        n = len(self.tables)
        i = self._cur_index()
        self.btn_clear.setEnabled(bool(n))
        self.btn_build.setEnabled(bool(n))
        self.btn_up.setEnabled(i > 0)
        self.btn_top.setEnabled(i > 0)
        self.btn_down.setEnabled(0 <= i < n - 1)
        self.btn_bottom.setEnabled(0 <= i < n - 1)
        self.btn_del.setEnabled(i >= 0)
        self.btn_export.setEnabled(not self.result.empty)
        self._sync_inputs()
        self._sync_steps()

    # ------------------------------------------------------------ 生成
    def _refresh(self, *_):
        """设置变化：先同步控件状态，再重算预览。"""
        if self._loading:
            return
        self.rebuild()

    def rebuild(self):
        if self._loading:
            return
        mode = ops.MODE_NAME if self.chk_loose.isChecked() else ops.MODE_STRICT
        self._checks = ops.check_all(self.tables, mode)

        src = self.ed_source.text().strip() if self.chk_source.isChecked() else ""
        seq = self.ed_seq.text().strip() if self.chk_seq.isChecked() else ""
        self._exported = False

        try:
            df, ranges, skipped = ops.append_tables(
                self.tables, mode=mode,
                source_col=src or None, seq_col=seq or None,
                seq_start=self.sp_start.value(), seq_step=self.sp_step.value())
        except ValueError as e:
            self.result, self.ranges = pd.DataFrame(), []
            self.model.set_df(self.result)
            self._fill_order()
            self.lbl_stat.setText("设置有问题，暂时无法生成")
            self.lbl_ranges.setText(str(e))
            self._update_head_label(skipped=[])
            self._sync()
            self.msg(str(e))
            return
        except Exception as e:     # 数据异常也不能把界面卡在半截
            self.result, self.ranges = pd.DataFrame(), []
            self.model.set_df(self.result)
            self._fill_order()
            self.lbl_stat.setText("生成失败")
            self.lbl_ranges.setText(f"{type(e).__name__}: {e}")
            self._sync()
            self.msg(f"生成失败：{e}")
            return

        self.result, self.ranges = df, ranges
        shown = df.head(ops.MAX_PREVIEW) if len(df) > ops.MAX_PREVIEW else df
        self.model.set_df(shown)
        self._fill_order()
        self._update_head_label(skipped)

        if df.empty:
            self.lbl_stat.setText("还没有可追加的数据")
            self.lbl_ranges.setText("请添加表头一致的表格；不一致的表不会进入结果。")
        else:
            extra = f"（预览前 {ops.MAX_PREVIEW} 行）" if len(df) > ops.MAX_PREVIEW else ""
            self.lbl_stat.setText(f"{len(ranges)} 张表 · {ops.fmt_dim(len(df), df.shape[1])}{extra}")
            self.lbl_ranges.setText(
                ("序号区间：" if seq else "行区间：") + ops.ranges_text(ranges, bool(seq)))
        self._sync()
        if not df.empty:
            self.msg(f"已追加 {len(ranges)} 张表，共 {len(df):,} 行")

    def _update_head_label(self, skipped: list[tuple[str, str]]):
        n = len(self.tables)
        if not n:
            self.lbl_sum.setText("尚未添加表格")
            self.lbl_head.setText("添加后自动检查表头是否一致")
            self.lbl_head.setStyleSheet("")
            self.lbl_order.setText("追加次序：—")
            return
        rows = sum(len(t["df"]) for t in self.tables if t.get("df") is not None)
        self.lbl_sum.setText(f"已添加 {n} 张表 · 合计 {rows:,} 行")

        bad = [c for c in self._checks if not c["usable"]]
        if not bad:
            self.lbl_head.setText(f"表头检查：{n} 张表全部一致，可以按顺序追加")
            self.lbl_head.setStyleSheet(f"color: {C_OK}; font-size: 12px;")
        else:
            names = "、".join(t["title"] for t, c in zip(self.tables, self._checks)
                              if not c["usable"])[:80]
            self.lbl_head.setText(
                f"表头检查：{len(bad)} 张表不一致，不会参与追加 → {names}")
            self.lbl_head.setStyleSheet(f"color: {C_BAD}; font-size: 12px;")

        parts = []
        for k, t in enumerate(self.tables[:4], 1):
            parts.append(f"表{k} {t['title']}")
        tail = " → ".join(parts)
        if n > 4:
            tail += f" → … 共 {n} 张"
        self.lbl_order.setText("追加次序：" + tail)
        if skipped:
            self.lbl_order.setToolTip(
                "已跳过：\n" + "\n".join(f"{t}（{r}）" for t, r in skipped[:10]))

    def _fill_order(self):
        t = self.tbl
        self._rebuilding = True
        t.blockSignals(True)
        t.setRowCount(len(self.tables))
        rg = {r["index"]: r for r in self.ranges}
        use_seq = self.chk_seq.isChecked()

        for i, tb in enumerate(self.tables):
            chk = self._checks[i] if i < len(self._checks) else {
                "state": "diff", "text": "未知", "usable": False, "tip": ""}
            df = tb.get("df")

            it0 = QTableWidgetItem(str(i + 1))
            it0.setTextAlignment(int(Qt.AlignCenter))
            it0.setFlags(it0.flags() | Qt.ItemIsEditable)
            it0.setToolTip("双击可直接改成想要的位次（1 = 最先追加）")
            t.setItem(i, 0, it0)

            it1 = QTableWidgetItem(str(tb.get("title", "")))
            it1.setToolTip(f"{tb.get('path') or '内存表'}\nSheet：{tb.get('sheet') or '—'}")
            it1.setFlags(it1.flags() & ~Qt.ItemIsEditable)
            t.setItem(i, 1, it1)

            it2 = QTableWidgetItem(f"{len(df):,}" if df is not None else "0")
            it2.setTextAlignment(int(Qt.AlignRight | Qt.AlignVCenter))
            it2.setFlags(it2.flags() & ~Qt.ItemIsEditable)
            t.setItem(i, 2, it2)

            r = rg.get(i)
            it3 = QTableWidgetItem(ops.seq_range_of(r, use_seq) if r else "不参与")
            it3.setTextAlignment(int(Qt.AlignCenter))
            it3.setFlags(it3.flags() & ~Qt.ItemIsEditable)
            it3.setToolTip("追加后这张表占据的序号区间" if use_seq else "追加后这张表占据的行区间")
            t.setItem(i, 3, it3)

            it4 = QTableWidgetItem(chk["text"])
            it4.setToolTip(chk.get("tip", ""))
            it4.setFlags(it4.flags() & ~Qt.ItemIsEditable)
            color = {"ok": C_OK, "order": C_ORDER, "diff": C_BAD,
                     "empty": C_GREY}.get(chk["state"], C_GREY)
            it4.setForeground(QColor(color))
            t.setItem(i, 4, it4)

        t.blockSignals(False)
        self._rebuilding = False

    # ------------------------------------------------------------ 顺序调整
    def _reorder(self, idx: int, target: int):
        n = len(self.tables)
        if not (0 <= idx < n):
            return
        target = max(0, min(target, n - 1))
        if target == idx:
            return
        tb = self.tables.pop(idx)
        self.tables.insert(target, tb)
        self._exported = False
        self.rebuild()
        self.tbl.selectRow(max(0, min(target, len(self.tables) - 1)))
        self.msg(f"已把「{tb.get('title', '')}」调到第 {target + 1} 位")

    def _move(self, delta: int):
        i = self._cur_index()
        if i >= 0:
            self._reorder(i, i + delta)

    def _move_edge(self, to_end: bool):
        i = self._cur_index()
        if i >= 0:
            self._reorder(i, len(self.tables) - 1 if to_end else 0)

    def move(self, delta: int):
        self._move(delta)

    def _on_item_changed(self, it: QTableWidgetItem):
        if self._rebuilding or it is None or it.column() != 0:
            return
        txt = it.text().strip()
        n = len(self.tables)
        if not txt.isdigit() or not (1 <= int(txt) <= n):
            self.msg(f"序号只能填 1 ~ {n}，已还原")
            self.rebuild()
            return
        row, want = it.row(), int(txt) - 1
        if row != want:
            self._reorder(row, want)
        else:
            self.rebuild()

    def remove_current(self):
        i = self._cur_index()
        if i < 0:
            return
        tb = self.tables.pop(i)
        self._exported = False
        self.rebuild()
        self.msg(f"已移除「{tb.get('title', '')}」")

    def clear_all(self):
        if not self.tables:
            return
        if QMessageBox.question(self, "清空全部",
                                "确定清空已添加的表格和预览结果吗？\n（磁盘上的原文件不受影响）",
                                QMessageBox.Yes | QMessageBox.No,
                                QMessageBox.No) != QMessageBox.Yes:
            return
        self.tables = []
        self.result = pd.DataFrame()
        self.ranges = []
        self._checks = []
        self._exported = False
        self.model.set_df(pd.DataFrame())
        self._fill_order()
        self._update_head_label([])
        self.lbl_stat.setText("—")
        self.lbl_ranges.setText("追加次序：—")
        self._sync()
        self.msg("已清空")

    # ------------------------------------------------------------ 导入
    def add_files(self):
        paths, _ = QFileDialog.getOpenFileNames(
            self, "添加表格（可多选）", "",
            "表格文件 (*.xlsx *.xlsm *.xls *.xlsb *.csv *.htm *.html *.xml)")
        if paths:
            self.load_paths(paths)

    def import_folder(self):
        d = QFileDialog.getExistingDirectory(self, "选择文件夹（递归导入全部表格）")
        if not d:
            return
        files = excel_io.iter_table_files(d)
        if not files:
            QMessageBox.information(self, "没有表格", "这个文件夹里没有找到可导入的表格。")
            return
        self.load_paths(files)

    def load_paths(self, paths: list[str]):
        """逐个文件读入全部非空 Sheet；同一文件的不同 Sheet 各占一行。"""
        seen = {(t.get("path"), t.get("sheet")) for t in self.tables}
        added = dup = 0
        errs: list[str] = []
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            for p in paths:
                try:
                    fmt = excel_io.probe_format(p)
                    sheets = excel_io.list_sheets(p, fmt)
                except Exception as e:
                    errs.append(f"{os.path.basename(p)}：{e}")
                    continue
                for sh in sheets:
                    if (p, sh) in seen:
                        dup += 1
                        continue
                    try:
                        df = excel_io.read_sheet(p, sh, True, fmt)
                    except Exception as e:
                        errs.append(f"{os.path.basename(p)} · {sh}：{e}")
                        continue
                    if df is None or df.empty:
                        continue
                    name = os.path.basename(p)
                    title = name if len(sheets) == 1 else f"{name} · {sh}"
                    self.tables.append({"title": title, "df": df,
                                        "path": p, "sheet": sh})
                    seen.add((p, sh))
                    added += 1
        finally:
            QApplication.restoreOverrideCursor()

        self._exported = False
        self.rebuild()
        if added:
            self.msg(f"已添加 {added} 张表" + (f"，跳过 {dup} 张重复" if dup else ""))
        if errs:
            QMessageBox.warning(
                self, "部分表格没读进来",
                "以下表格读取失败（其余已正常加入）：\n\n" + "\n".join(errs[:8]))
        elif not added:
            QMessageBox.information(
                self, "没有新增表格",
                "没有读到可用的数据（可能是空表，或与已添加的表重复）。")

    def load_frames(self, frames: list[tuple[str, pd.DataFrame]]):
        """测试 / 自检用：直接给 (标题, DataFrame) 列表，跳过文件对话框。"""
        self.tables = [{"title": t, "df": df, "path": "", "sheet": ""}
                       for t, df in frames]
        self._exported = False
        self.rebuild()

    # ------------------------------------------------------------ 导出
    def export_result(self):
        if self.result.empty:
            QMessageBox.information(self, "还没有结果",
                                    "请先添加表头一致的表格，让预览里出现数据。")
            return
        stem = ops.suggest_name(self.tables)
        path, _ = QFileDialog.getSaveFileName(
            self, "导出纵向合并结果", f"{stem}_纵向合并.xlsx",
            "Excel 文件 (*.xlsx);;CSV 文件 (*.csv)")
        if not path:
            return
        if not os.path.splitext(path)[1]:
            path += ".xlsx"
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            ops.export_result(self.result, path)
        except Exception as e:
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, "导出失败", str(e))
            return
        QApplication.restoreOverrideCursor()

        self._exported = True
        self._exported_path = path
        self._sync()
        self.lbl_export.setText(f"已导出 {len(self.result):,} 行 → {os.path.basename(path)}")
        self.msg(f"已导出纵向合并结果：{len(self.result):,} 行 × "
                 f"{self.result.shape[1]} 列")
        QMessageBox.information(
            self, "导出成功",
            f"已导出 {len(self.result):,} 行 × {self.result.shape[1]} 列\n"
            f"{len(self.ranges)} 张表按顺序追加\n\n{path}")
