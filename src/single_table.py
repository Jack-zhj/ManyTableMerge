"""单表处置界面：上传一张表，做列运算 / 全局替换 / 检索 / 透视。

和「多表横向合并」「多表纵向合并」平行，由主界面的切换条控制显示哪一页。
所有计算都走 table_ops，界面只负责取值和展示。
"""
from __future__ import annotations

import numbers
import os

import pandas as pd
from PyQt5.QtCore import QAbstractTableModel, QModelIndex, Qt, pyqtSignal
from PyQt5.QtGui import QColor, QPainter, QPen
from PyQt5.QtWidgets import (QAbstractItemView, QApplication, QCheckBox, QComboBox,
                             QDialog, QFileDialog, QFormLayout, QFrame, QHBoxLayout,
                             QHeaderView, QLabel, QLineEdit, QListWidget,
                             QListWidgetItem, QMessageBox, QPushButton, QRadioButton,
                             QSizePolicy, QSplitter, QStackedWidget, QTableView,
                             QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget)

import excel_io
import exporter
import table_ops as ops

NONE_TXT = "（不设）"
HL_CELL = "#FFF3B0"      # 命中的单元格：浅黄
HL_CUR = "#FFC53D"       # 当前这一处：深一点的黄，方便一眼看到
HL_TEXT = "#5A3E00"


# ---------------------------------------------------------------- 表格模型

class GridModel(QAbstractTableModel):
    """单表预览模型：支持全表检索的按格标黄，以及点表头排序。"""

    sorted_out = pyqtSignal()      # 排序后行序变了，界面要重新定位高亮

    def __init__(self, df: pd.DataFrame | None = None, parent=None):
        super().__init__(parent)
        self._df = df if df is not None else pd.DataFrame()
        self._hl: set[tuple[int, int]] = set()
        self._cur: tuple[int, int] | None = None

    @property
    def df(self) -> pd.DataFrame:
        return self._df

    def set_df(self, df: pd.DataFrame):
        self.beginResetModel()
        self._df = df if df is not None else pd.DataFrame()
        self.endResetModel()

    def set_highlights(self, cells, current=None):
        self._hl = set(cells or ())
        self._cur = current
        if self._df.empty:
            return
        top = self.index(0, 0)
        bottom = self.index(len(self._df) - 1, max(0, self._df.shape[1] - 1))
        self.dataChanged.emit(top, bottom, [Qt.BackgroundRole, Qt.ForegroundRole])

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self._df)

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else self._df.shape[1]

    def data(self, index, role=Qt.DisplayRole):
        if not index.isValid():
            return None
        r, c = index.row(), index.column()
        if role in (Qt.DisplayRole, Qt.ToolTipRole):
            v = self._df.iat[r, c]
            if v is None or (isinstance(v, float) and v != v) or v is pd.NA:
                return "" if role == Qt.DisplayRole else None
            if isinstance(v, float):
                return f"{v:g}"
            return str(v)
        if role == Qt.BackgroundRole:
            if (r, c) == self._cur:
                return QColor(HL_CUR)
            if (r, c) in self._hl:
                return QColor(HL_CELL)
            return None
        if role == Qt.ForegroundRole:
            if (r, c) == self._cur:
                return QColor(HL_TEXT)
            return None
        if role == Qt.TextAlignmentRole:
            v = self._df.iat[r, c]
            if isinstance(v, numbers.Number) and not isinstance(v, bool):
                return int(Qt.AlignRight | Qt.AlignVCenter)
            return int(Qt.AlignLeft | Qt.AlignVCenter)
        return None

    def headerData(self, section, orientation, role=Qt.DisplayRole):
        if role != Qt.DisplayRole:
            return None
        if orientation == Qt.Horizontal:
            return str(self._df.columns[section])
        return str(section + 1)

    def sort(self, column: int, order=Qt.AscendingOrder):
        if self._df.empty or not (0 <= column < self._df.shape[1]):
            return
        col = self._df.columns[column]
        self.layoutAboutToBeChanged.emit()
        try:
            # 点表头排序也走同一套规则：整行一起移动，数值列按数值、文本列按拼音
            df, _ = ops.sort_table(self._df, [col], order == Qt.AscendingOrder)
        except (ValueError, KeyError):
            df = self._df
        self._df = df.reset_index(drop=True)
        self._hl.clear()
        self._cur = None
        self.layoutChanged.emit()
        self.sorted_out.emit()


class ArrowCombo(QComboBox):
    """QSS 接管后原生下拉箭头会消失，这里补一个淡色 V 形箭头。"""

    def paintEvent(self, e):
        super().paintEvent(e)
        if not self.count():
            return
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        p.setPen(QPen(QColor("#5B7CA6" if self.isEnabled() else "#C2CDDC"),
                      1.5, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
        cx = self.width() - 12
        cy = int(self.height() / 2) - 1
        p.drawLine(cx - 4, cy - 2, cx, cy + 3)
        p.drawLine(cx, cy + 3, cx + 4, cy - 2)
        p.end()


class MiniSwitch(QWidget):
    """工具页签：② 列运算 / ③ 全局替换 / ④ 透视表，点一下就换一页。

    比模块切换条小一号；三组工具都占满高度，窄屏也不会看不到下面的功能。
    """

    changed = pyqtSignal(int)

    def __init__(self, labels, parent=None):
        super().__init__(parent)
        self.setObjectName("toolSwitch")
        self.setSizePolicy(QSizePolicy.Maximum, QSizePolicy.Fixed)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(4, 4, 4, 4)
        lay.setSpacing(4)
        self._btns: list[QPushButton] = []
        for i, text in enumerate(labels):
            b = QPushButton(text)
            b.setObjectName("toolSeg")
            b.setCheckable(True)
            b.setCursor(Qt.PointingHandCursor)
            b.setProperty("state", "")
            b.clicked.connect(lambda _c=False, i=i: self.set_current(i))
            lay.addWidget(b)
            self._btns.append(b)
        self._index = 0
        self.set_current(0, emit=False)

    def set_current(self, i: int, emit: bool = True):
        i = max(0, min(int(i), len(self._btns) - 1))
        self._index = i
        for k, b in enumerate(self._btns):
            on = k == i
            b.setChecked(on)
            b.setProperty("state", "on" if on else "")
            b.style().unpolish(b)
            b.style().polish(b)
            b.update()
        if emit:
            self.changed.emit(i)

    def current(self) -> int:
        return self._index


# ---------------------------------------------------------------- 透视表结果

class PivotDialog(QDialog):
    def __init__(self, df: pd.DataFrame, desc: str, parent=None):
        super().__init__(parent)
        self.setWindowTitle("透视表结果")
        self.resize(940, 600)
        self.df = df

        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 14, 16, 14)
        lay.setSpacing(10)

        head = QHBoxLayout()
        t = QLabel("透视表结果")
        t.setObjectName("pageTitle")
        head.addWidget(t)
        stat = QLabel(f"{len(df)} 行 × {df.shape[1]} 列　|　{desc}")
        stat.setObjectName("statText")
        head.addWidget(stat)
        head.addStretch(1)
        lay.addLayout(head)

        self.model = GridModel(df)
        self.view = QTableView()
        self.view.setModel(self.model)
        self.view.setSortingEnabled(True)
        self.view.horizontalHeader().setSortIndicator(-1, Qt.AscendingOrder)
        self.view.setAlternatingRowColors(True)
        self.view.setWordWrap(False)
        self.view.verticalHeader().setDefaultSectionSize(25)
        self.view.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        lay.addWidget(self.view, 1)

        row = QHBoxLayout()
        row.addStretch(1)
        b_x = QPushButton("导出 Excel")
        b_x.setProperty("class", "primary")
        b_x.clicked.connect(lambda: self._export(".xlsx"))
        b_c = QPushButton("导出 CSV")
        b_c.setProperty("class", "ghost")
        b_c.clicked.connect(lambda: self._export(".csv"))
        b_close = QPushButton("关闭")
        b_close.clicked.connect(self.accept)
        for b in (b_x, b_c, b_close):
            row.addWidget(b)
        lay.addLayout(row)
        self._fitted = False

    def showEvent(self, e):
        super().showEvent(e)
        if not self._fitted:
            self._fitted = True
            self.view.resizeColumnsToContents()
            for i in range(self.view.horizontalHeader().count()):
                if self.view.columnWidth(i) > 260:
                    self.view.setColumnWidth(i, 260)

    def _export(self, ext: str):
        path, _ = QFileDialog.getSaveFileName(
            self, "导出透视表", f"透视表{ext}",
            "Excel 文件 (*.xlsx)" if ext == ".xlsx" else "CSV 文件 (*.csv)")
        if not path:
            return
        if not os.path.splitext(path)[1]:
            path += ext
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            if path.lower().endswith(".csv"):
                exporter.export_csv(self.df, path)
            else:
                exporter.export_xlsx(self.df, path, sheet_name="透视表")
        except Exception as e:
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, "导出失败", str(e))
            return
        QApplication.restoreOverrideCursor()
        QMessageBox.information(self, "导出成功", f"已导出 {len(self.df)} 行\n\n{path}")


# ---------------------------------------------------------------- 单表页

class SingleTablePage(QWidget):
    message = pyqtSignal(str)      # 交给主窗口状态栏显示

    def __init__(self, parent=None):
        super().__init__(parent)
        self.orig_df: pd.DataFrame | None = None
        self.work_df = pd.DataFrame()
        self._undo: list[pd.DataFrame] = []
        self._matches: list[tuple[int, int]] = []
        self._match_i = -1
        self._dirty = False
        self._sorted = False       # 行序被重排过（排序 / 排名），「恢复原表」要能还原
        self._path = ""
        self._fmt = ""
        self._sheets: list[str] = []
        self._sheet_cur = ""
        self._loading = False
        self.model = GridModel()
        self._build()
        self._sync_buttons()

    # ------------------------------------------------------------ 卡片
    def _card(self, num: str, title: str, subtitle: str = "",
              tag: str = "") -> tuple[QFrame, QVBoxLayout]:
        frame = QFrame()
        frame.setObjectName("card")
        lay = QVBoxLayout(frame)
        lay.setContentsMargins(13, 10, 13, 11)
        lay.setSpacing(8)

        head = QHBoxLayout()
        head.setSpacing(9)
        if tag:
            chip = QLabel(tag)
            chip.setObjectName("cardTag")
            chip.setAlignment(Qt.AlignCenter)
            head.addWidget(chip)
        elif num:
            badge = QLabel(num)
            badge.setObjectName("cardNum")
            badge.setFixedSize(22, 22)
            badge.setAlignment(Qt.AlignCenter)
            head.addWidget(badge)
        if title:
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
        lay.addLayout(head)
        return frame, lay

    def _tiny(self, text: str, tip: str = "") -> QPushButton:
        b = QPushButton(text)
        b.setProperty("class", "ghost")
        b.setStyleSheet("QPushButton { padding: 2px 8px; font-size: 12px; }")
        if tip:
            b.setToolTip(tip)
        return b

    # ------------------------------------------------------------ UI
    def _build(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(10)

        # ---- ① 上传表格
        self.btn_upload = QPushButton("＋ 上传表格")
        self.btn_upload.setProperty("class", "primary")
        self.btn_upload.setToolTip("选择一张表格（xlsx / xls / csv / html），多个 Sheet 可切换")
        self.btn_upload.clicked.connect(self.upload)

        self.btn_reset = QPushButton("恢复原表")
        self.btn_reset.setToolTip("丢掉替换与排名列，恢复成刚上传时的表")
        self.btn_reset.clicked.connect(self.reset_table)

        self.btn_export = QPushButton("导出当前表")
        self.btn_export.setToolTip("把现在看到的表另存为 Excel / CSV")
        self.btn_export.clicked.connect(self.export_table)

        box, bl = self._card("1", "上传表格",
                             "选一张表做处置；替换与排名只改内存，不影响磁盘原文件")
        row = QHBoxLayout()
        row.setSpacing(9)
        self.lbl_file = QLabel("尚未选择文件")
        self.lbl_file.setObjectName("statText")
        row.addWidget(self.lbl_file)
        self.cmb_sheet = ArrowCombo()
        self.cmb_sheet.setFixedWidth(140)
        self.cmb_sheet.setToolTip("选择工作表")
        self.cmb_sheet.currentTextChanged.connect(self._on_sheet_changed)
        self.cmb_sheet.setVisible(False)
        row.addWidget(self.cmb_sheet)
        self.lbl_dim = QLabel("— 行 × — 列")
        self.lbl_dim.setObjectName("hint")
        row.addWidget(self.lbl_dim)
        row.addStretch(1)
        for b in (self.btn_upload, self.btn_reset, self.btn_export):
            row.addWidget(b)
        bl.addLayout(row)
        root.addWidget(box)

        # ---- 预览 + 工具面板
        split = QSplitter(Qt.Horizontal)
        split.setHandleWidth(10)
        split.addWidget(self._preview_panel())
        split.addWidget(self._tools_panel())
        split.setStretchFactor(0, 1)
        split.setStretchFactor(1, 0)
        split.setSizes([760, 470])
        split.setChildrenCollapsible(False)
        self.split = split
        root.addWidget(split, 1)

    def _preview_panel(self) -> QWidget:
        box, bl = self._card("", "表格预览", "", tag="预览")

        srow = QHBoxLayout()
        srow.setSpacing(7)
        self.ed_search = QLineEdit()
        self.ed_search.setPlaceholderText("输入关键字，全表检索（回车）")
        self.ed_search.returnPressed.connect(self.do_search)
        srow.addWidget(self.ed_search, 1)

        self.chk_case = QCheckBox("Aa")
        self.chk_case.setToolTip("区分大小写")
        self.chk_case.setStyleSheet("QCheckBox { spacing: 3px; }")
        srow.addWidget(self.chk_case)

        self.btn_search = QPushButton("检索")
        self.btn_search.setProperty("class", "primary")
        self.btn_search.clicked.connect(self.do_search)
        srow.addWidget(self.btn_search)

        self.btn_prev = self._tiny("↑ 上一处", "跳到上一个命中的单元格")
        self.btn_prev.clicked.connect(lambda: self.jump(-1))
        self.btn_next = self._tiny("↓ 下一处", "跳到下一个命中的单元格")
        self.btn_next.clicked.connect(lambda: self.jump(1))
        srow.addWidget(self.btn_prev)
        srow.addWidget(self.btn_next)

        self.lbl_match = QLabel("输入关键字开始检索")
        self.lbl_match.setObjectName("hint")
        self.lbl_match.setMinimumWidth(118)
        srow.addWidget(self.lbl_match)
        bl.addLayout(srow)

        self.view = QTableView()
        self.view.setModel(self.model)
        self.view.setSortingEnabled(True)
        self.view.horizontalHeader().setSortIndicator(-1, Qt.AscendingOrder)
        self.view.setAlternatingRowColors(True)
        self.view.setWordWrap(False)
        self.view.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.view.setSelectionBehavior(QAbstractItemView.SelectItems)
        self.view.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.view.horizontalHeader().setDefaultSectionSize(128)
        self.view.verticalHeader().setDefaultSectionSize(25)
        self.model.sorted_out.connect(self._on_sorted)
        bl.addWidget(self.view, 1)

        tip = QLabel("黄色 = 命中的单元格，深黄 = 当前这一处；点表头可对当前表排序")
        tip.setObjectName("hint")
        tip.setWordWrap(True)
        bl.addWidget(tip)
        return box

    def _tools_panel(self) -> QWidget:
        host = QWidget()
        lay = QVBoxLayout(host)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(8)

        self.tool_switch = MiniSwitch(["② 列运算", "③ 全局替换", "④ 透视表"])
        lay.addWidget(self.tool_switch)

        self.tool_stack = QStackedWidget()
        for card in (self._calc_card(), self._replace_card(), self._pivot_card()):
            self.tool_stack.addWidget(card)
        lay.addWidget(self.tool_stack, 1)
        self.tool_switch.changed.connect(self.tool_stack.setCurrentIndex)
        host.setMinimumWidth(410)
        return host

    def _calc_card(self) -> QWidget:
        box, bl = self._card("", "", "求和 / 平均值 / 中位数 / 最大差值，也可以按列排序或排名")

        row = QHBoxLayout()
        row.setSpacing(8)
        lab = QLabel("运算")
        lab.setObjectName("hint")
        row.addWidget(lab)
        self.cmb_op = ArrowCombo()
        self.cmb_op.addItems(ops.CALC_OPS)
        self.cmb_op.setToolTip("排名：按列值给每行编名次，可升序或降序")
        self.cmb_op.currentTextChanged.connect(self._on_op_changed)
        row.addWidget(self.cmb_op, 1)
        bl.addLayout(row)

        row2 = QHBoxLayout()
        row2.setSpacing(6)
        lab2 = QLabel("参与列")
        lab2.setObjectName("hint")
        row2.addWidget(lab2)
        row2.addStretch(1)
        for text, tip, fn in (
                ("全选", "勾选所有列", lambda: self._check_all(self.list_cols, True)),
                ("清空", "取消所有勾选", lambda: self._check_all(self.list_cols, False)),
                ("数值列", "只勾选能参与计算的数值列", self._check_numeric)):
            b = self._tiny(text, tip)
            b.clicked.connect(fn)
            row2.addWidget(b)
        bl.addLayout(row2)

        self.list_cols = QListWidget()
        self.list_cols.setMinimumHeight(100)
        self.list_cols.setMaximumHeight(160)
        self.list_cols.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.list_cols.setToolTip("可多选：Ctrl / Shift 点选，或直接勾选前面的方框")
        bl.addWidget(self.list_cols)

        srow = QHBoxLayout()
        srow.setSpacing(12)
        self.rb_sel = QRadioButton("只算勾选的列")
        self.rb_all = QRadioButton("全表所有数值列")
        self.rb_sel.setChecked(True)
        self.rb_sel.setToolTip("只处理上面勾选的列")
        self.rb_all.setToolTip("把整张表里所有能算数的列都算一遍")
        srow.addWidget(self.rb_sel)
        srow.addWidget(self.rb_all)
        srow.addStretch(1)
        bl.addLayout(srow)

        brow = QHBoxLayout()
        brow.setSpacing(8)
        self.btn_calc = QPushButton("执行运算")
        self.btn_calc.setProperty("class", "primary")
        self.btn_calc.clicked.connect(self.do_calc)
        brow.addWidget(self.btn_calc)
        self.lbl_calc = QLabel("")
        self.lbl_calc.setObjectName("hint")
        self.lbl_calc.setWordWrap(True)
        brow.addWidget(self.lbl_calc, 1)
        bl.addLayout(brow)

        self.tbl_result = QTableWidget(0, 3)
        self.tbl_result.setHorizontalHeaderLabels(["列名", "运算", "结果"])
        self.tbl_result.verticalHeader().setVisible(False)
        self.tbl_result.verticalHeader().setDefaultSectionSize(24)
        self.tbl_result.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.tbl_result.setSelectionMode(QAbstractItemView.NoSelection)
        self.tbl_result.setMinimumHeight(112)
        hh = self.tbl_result.horizontalHeader()
        hh.setSectionResizeMode(QHeaderView.Interactive)
        hh.setSectionResizeMode(0, QHeaderView.Stretch)
        self.tbl_result.setColumnWidth(1, 96)
        self.tbl_result.setColumnWidth(2, 90)
        bl.addWidget(self.tbl_result)
        self._on_op_changed(self.cmb_op.currentText())
        return box

    def _replace_card(self) -> QWidget:
        box, bl = self._card("", "", "只替换命中的内容，其余文字与单元格原样保留")

        form = QFormLayout()
        form.setContentsMargins(0, 0, 0, 0)
        form.setSpacing(8)
        form.setLabelAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.ed_find = QLineEdit()
        self.ed_find.setPlaceholderText("要查找的内容")
        self.ed_repl = QLineEdit()
        self.ed_repl.setPlaceholderText("替换成（留空 = 删除命中的内容）")
        form.addRow("查找", self.ed_find)
        form.addRow("替换为", self.ed_repl)
        bl.addLayout(form)

        opt = QHBoxLayout()
        opt.setSpacing(12)
        self.chk_case_rep = QCheckBox("区分大小写")
        self.chk_whole = QCheckBox("整格匹配")
        self.chk_whole.setToolTip("只有整个单元格与查找内容完全相同才替换；默认按子串替换")
        opt.addWidget(self.chk_case_rep)
        opt.addWidget(self.chk_whole)
        opt.addStretch(1)
        bl.addLayout(opt)

        self.chk_scope = QCheckBox("只处理第 2 步勾选的列")
        self.chk_scope.setToolTip("不勾选时对整个表的每一列生效")
        bl.addWidget(self.chk_scope)

        brow = QHBoxLayout()
        brow.setSpacing(8)
        self.btn_replace = QPushButton("替换全部")
        self.btn_replace.setProperty("class", "primary")
        self.btn_replace.clicked.connect(self.do_replace)
        self.btn_undo = QPushButton("撤销上一次")
        self.btn_undo.setProperty("class", "ghost")
        self.btn_undo.setToolTip("撤销最近一次替换（最多 10 次）")
        self.btn_undo.clicked.connect(self.undo_replace)
        brow.addWidget(self.btn_replace)
        brow.addWidget(self.btn_undo)
        brow.addStretch(1)
        bl.addLayout(brow)

        self.lbl_replace = QLabel("")
        self.lbl_replace.setObjectName("hint")
        self.lbl_replace.setWordWrap(True)
        bl.addWidget(self.lbl_replace)
        bl.addStretch(1)
        return box

    def _pivot_card(self) -> QWidget:
        box, bl = self._card("", "", "按行 / 列分组，对值字段做汇总，生成后可导出")

        lab = QLabel("行字段（可多选）")
        lab.setObjectName("hint")
        bl.addWidget(lab)
        self.list_rows = QListWidget()
        self.list_rows.setMinimumHeight(86)
        self.list_rows.setMaximumHeight(160)
        self.list_rows.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        bl.addWidget(self.list_rows)

        form = QFormLayout()
        form.setContentsMargins(0, 0, 0, 0)
        form.setSpacing(8)
        form.setLabelAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.cmb_pcol = ArrowCombo()
        self.cmb_pcol.setToolTip("可留「（不设）」，只按行字段分组")
        form.addRow("列字段", self.cmb_pcol)
        self.cmb_pval = ArrowCombo()
        form.addRow("值字段", self.cmb_pval)
        self.cmb_pagg = ArrowCombo()
        self.cmb_pagg.addItems(ops.PIVOT_AGGS)
        form.addRow("汇总方式", self.cmb_pagg)
        bl.addLayout(form)

        brow = QHBoxLayout()
        brow.setSpacing(8)
        self.btn_pivot = QPushButton("生成透视表")
        self.btn_pivot.setProperty("class", "primary")
        self.btn_pivot.clicked.connect(self.open_pivot)
        brow.addWidget(self.btn_pivot)
        self.lbl_pivot = QLabel("")
        self.lbl_pivot.setObjectName("hint")
        self.lbl_pivot.setWordWrap(True)
        brow.addWidget(self.lbl_pivot, 1)
        bl.addLayout(brow)
        bl.addStretch(1)
        return box

    # ------------------------------------------------------------ 状态
    def _sync_buttons(self):
        has = self.orig_df is not None and not self.orig_df.empty
        self.btn_reset.setEnabled(has and self._dirty)
        self.btn_export.setEnabled(has)
        self.btn_calc.setEnabled(has)
        self.btn_replace.setEnabled(has)
        self.btn_pivot.setEnabled(has)
        self.btn_undo.setEnabled(bool(self._undo))
        self.btn_prev.setEnabled(bool(self._matches))
        self.btn_next.setEnabled(bool(self._matches))

    def _warn(self, text: str):
        QMessageBox.information(self, "提示", text)

    def _on_op_changed(self, text: str):
        tips = {
            ops.AGG_SUM: "把这一列的所有数值加起来（空值、文字自动跳过）",
            ops.AGG_MEAN: "合计 ÷ 数值个数",
            ops.AGG_MEDIAN: "从小到大排序后取中间那个；偶数个取中间两个的平均",
            ops.AGG_RANGE: "最大值 − 最小值（极差），用来衡量这一列的跨度",
            ops.SORT_ASC: "整张表按这一列从小到大重排：同一行的所有列一起移动，不会错位",
            ops.SORT_DESC: "整张表按这一列从大到小重排：同一行的所有列一起移动，不会错位",
            ops.RANK_ASC: "新增名次列（1 = 最小值），并把整张表按这一列从小到大排好",
            ops.RANK_DESC: "新增名次列（1 = 最大值），并把整张表按这一列从大到小排好",
        }
        self.cmb_op.setToolTip(tips.get(text, ""))
        rank = text in (ops.RANK_ASC, ops.RANK_DESC)
        sort = text in (ops.SORT_ASC, ops.SORT_DESC)
        # 排序是「按勾选的列重排整表」，全表每个数值列一起排没有意义，这里收起来
        self.rb_all.setEnabled(not sort)
        if sort and self.rb_all.isChecked():
            self.rb_sel.setChecked(True)
        if rank:
            self.rb_all.setText("全表每个数值列都加排名")
        else:
            self.rb_all.setText("全表所有数值列")
        if rank:
            self.lbl_calc.setText("排名会新增「XX排名」列，并按这一列把整张表排好")
        elif sort:
            self.lbl_calc.setText("整表按勾选的列重排，同一行的所有列一起移动")
        else:
            self.lbl_calc.setText("")
        self.rb_all.setToolTip("对每个能算数的列都做一遍" if not rank
                               else "全表每个数值列各加一列排名")

    def _check_all(self, lst: QListWidget, on: bool):
        for i in range(lst.count()):
            lst.item(i).setCheckState(Qt.Checked if on else Qt.Unchecked)

    def _check_numeric(self):
        nums = set(ops.numeric_columns(self.work_df))
        for i in range(self.list_cols.count()):
            it = self.list_cols.item(i)
            it.setCheckState(Qt.Checked if it.data(Qt.UserRole) in nums else Qt.Unchecked)

    def _checked(self, lst: QListWidget) -> list[str]:
        out = []
        for i in range(lst.count()):
            it = lst.item(i)
            if it.checkState() == Qt.Checked:
                out.append(it.data(Qt.UserRole))
        return out

    # ------------------------------------------------------------ 载入
    def upload(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "选择要处置的表格", "",
            "表格文件 (*.xlsx *.xlsm *.xls *.xlsb *.csv *.htm *.html *.xml);;所有文件 (*.*)")
        if not path:
            return
        if self._dirty and not self._confirm_discard("换一张表"):
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            fmt = excel_io.probe_format(path)
            sheets = excel_io.list_sheets(path, fmt)
        except Exception as e:
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, "读取失败", f"{os.path.basename(path)}\n\n{e}")
            return
        QApplication.restoreOverrideCursor()

        self._path, self._fmt, self._sheets = path, fmt, sheets
        self._loading = True
        self.cmb_sheet.blockSignals(True)
        self.cmb_sheet.clear()
        self.cmb_sheet.addItems(sheets)
        self.cmb_sheet.blockSignals(False)
        self.cmb_sheet.setVisible(len(sheets) > 1)
        self._loading = False
        self._sheet_cur = ""

        # 工作簿第一张常是封面/说明页，自动跳到第一张有数据的表
        for i, sh in enumerate(sheets):
            if self._load_sheet(sh, quiet=True):
                self._sheet_cur = sh
                self._loading = True
                self.cmb_sheet.blockSignals(True)
                self.cmb_sheet.setCurrentIndex(i)
                self.cmb_sheet.blockSignals(False)
                self._loading = False
                return
        QMessageBox.information(self, "空表", "这个文件里的工作表都没有可用的数据。")

    def _load_sheet(self, sheet: str, quiet: bool = False) -> bool:
        if not self._path:
            return False
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            df = excel_io.read_sheet(self._path, sheet, True, self._fmt)
        except Exception as e:
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, "读取失败", f"工作表「{sheet}」读取失败\n\n{e}")
            return False
        QApplication.restoreOverrideCursor()
        if df is None or df.empty:
            if not quiet:
                QMessageBox.information(self, "空表", f"工作表「{sheet}」里没有可用的数据。")
            return False
        name = os.path.basename(self._path)
        if len(self._sheets) > 1:
            name = f"{name} · {sheet}"
        self.set_frame(df, name)
        return True

    def _on_sheet_changed(self, sheet: str):
        if self._loading or not sheet or sheet == self._sheet_cur:
            return
        if self._dirty and not self._confirm_discard("切换工作表"):
            self._revert_sheet_combo()
            return
        if not self._load_sheet(sheet):
            self._revert_sheet_combo()
            return
        self._sheet_cur = sheet

    def _revert_sheet_combo(self):
        self._loading = True
        self.cmb_sheet.blockSignals(True)
        self.cmb_sheet.setCurrentText(self._sheet_cur)
        self.cmb_sheet.blockSignals(False)
        self._loading = False

    def _confirm_discard(self, action: str) -> bool:
        ret = QMessageBox.question(
            self, action,
            f"{action}会丢弃当前的替换和排名结果，恢复成原表。继续吗？",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        return ret == QMessageBox.Yes

    def set_frame(self, df: pd.DataFrame, name: str = "内存表"):
        """把一张表放进单表页（也供测试直接调用，不走文件对话框）。"""
        df = df.copy()
        df.columns = [str(c) for c in df.columns]
        self.orig_df = df.reset_index(drop=True)
        self.work_df = self.orig_df.copy()
        self._undo.clear()
        self._dirty = False
        self._sorted = False
        self._matches = []
        self._match_i = -1
        self.ed_search.clear()
        self.lbl_match.setText("输入关键字开始检索")
        self.lbl_replace.setText("")
        self.lbl_file.setText(name)
        self._rebuild_columns()
        self._refresh_view()
        self.msg(f"已载入 {name}：{len(self.work_df)} 行 × {self.work_df.shape[1]} 列")

    def msg(self, text: str):
        self.message.emit(text)

    def _rebuild_columns(self):
        keep = set(self._checked(self.list_cols))
        nums = ops.numeric_columns(self.work_df)
        self.list_cols.blockSignals(True)
        self.list_cols.clear()
        for c in self.work_df.columns:
            it = QListWidgetItem(str(c))
            it.setData(Qt.UserRole, str(c))
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            on = (str(c) in keep) if keep else (str(c) == (nums[0] if nums else ""))
            it.setCheckState(Qt.Checked if on else Qt.Unchecked)
            self.list_cols.addItem(it)
        self.list_cols.blockSignals(False)

        prev_rows = set(self._checked(self.list_rows))
        self.list_rows.blockSignals(True)
        self.list_rows.clear()
        default_row = ""
        for c in self.work_df.columns:
            if str(c) not in nums:
                default_row = str(c)
                break
        for c in self.work_df.columns:
            it = QListWidgetItem(str(c))
            it.setData(Qt.UserRole, str(c))
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            on = (str(c) in prev_rows) if prev_rows else (str(c) == default_row)
            it.setCheckState(Qt.Checked if on else Qt.Unchecked)
            self.list_rows.addItem(it)
        self.list_rows.blockSignals(False)

        self.cmb_pcol.blockSignals(True)
        cur_col = self.cmb_pcol.currentText()
        self.cmb_pcol.clear()
        self.cmb_pcol.addItems([NONE_TXT] + [str(c) for c in self.work_df.columns])
        if cur_col in [NONE_TXT] + [str(c) for c in self.work_df.columns]:
            self.cmb_pcol.setCurrentText(cur_col)
        self.cmb_pcol.blockSignals(False)

        self.cmb_pval.blockSignals(True)
        cur_val = self.cmb_pval.currentText()
        self.cmb_pval.clear()
        self.cmb_pval.addItems([str(c) for c in self.work_df.columns])
        if cur_val and cur_val in [str(c) for c in self.work_df.columns]:
            self.cmb_pval.setCurrentText(cur_val)
        elif nums:
            self.cmb_pval.setCurrentText(nums[0])
        self.cmb_pval.blockSignals(False)

    def _refresh_view(self):
        self.view.setSortingEnabled(False)
        self.view.horizontalHeader().setSortIndicator(-1, Qt.AscendingOrder)
        self.model.set_df(self.work_df)
        self.view.setSortingEnabled(True)
        n, m = self.work_df.shape
        self.lbl_dim.setText(f"{n} 行 × {m} 列" if n else "— 行 × — 列")
        self._fit_preview()
        self._sync_buttons()
        # 表内容变了，原来标黄的位置要重算
        if self.ed_search.text().strip():
            self.do_search(silent=True)
        else:
            self.model.set_highlights(set(), None)

    def _fit_preview(self):
        n, m = self.work_df.shape
        if not n or not m:
            return
        if n <= 2000 and m <= 40:
            self.view.resizeColumnsToContents()
            for i in range(m):
                w = self.view.columnWidth(i)
                if w > 240:
                    self.view.setColumnWidth(i, 240)
                elif w < 78:
                    self.view.setColumnWidth(i, 78)
        else:
            self.view.horizontalHeader().setDefaultSectionSize(128)

    def _on_sorted(self):
        # 点表头排序 = 真正把当前表排序；行序变了，标黄位置重算
        self.work_df = self.model.df.reset_index(drop=True)
        self._sorted = True
        self._dirty = True
        self._sync_buttons()
        if self.ed_search.text().strip():
            self.do_search(silent=True)
        self.msg("已按表头排序（整行一起移动）")

    def _mark_sorted(self, col_name, ascending: bool = True):
        """把表头的小三角标到刚排过的那一列上（不触发再次排序）。"""
        names = [str(c) for c in self.work_df.columns]
        if str(col_name) not in names:
            return
        hh = self.view.horizontalHeader()
        hh.blockSignals(True)
        hh.setSortIndicator(names.index(str(col_name)),
                            Qt.AscendingOrder if ascending else Qt.DescendingOrder)
        hh.blockSignals(False)

    # ------------------------------------------------------------ 检索
    def do_search(self, silent: bool = False):
        kw = self.ed_search.text().strip()
        if not kw:
            self._matches = []
            self._match_i = -1
            self.model.set_highlights(set(), None)
            self.lbl_match.setText("输入关键字开始检索")
            self._sync_buttons()
            return
        if self.work_df.empty:
            return
        self._matches = ops.search_cells(self.work_df, kw, case=self.chk_case.isChecked())
        if not self._matches:
            self._match_i = -1
            self.model.set_highlights(set(), None)
            self.lbl_match.setText("没有找到")
            self._sync_buttons()
            if not silent:
                self.msg(f"全表检索「{kw}」：没有找到")
            return
        self._match_i = 0
        self._apply_highlights()
        if not silent:
            self.msg(f"全表检索「{kw}」：{len(self._matches)} 处")

    def _apply_highlights(self):
        if not self._matches:
            self.model.set_highlights(set(), None)
            self.lbl_match.setText("没有找到")
            self._sync_buttons()
            return
        self._match_i %= len(self._matches)
        cur = self._matches[self._match_i]
        self.model.set_highlights(set(self._matches), cur)
        self.lbl_match.setText(f"{len(self._matches)} 处 · 第 {self._match_i + 1} 处")
        idx = self.model.index(cur[0], cur[1])
        self.view.scrollTo(idx, QAbstractItemView.PositionAtCenter)
        self._sync_buttons()

    def jump(self, step: int):
        if not self._matches:
            return
        self._match_i = (self._match_i + step) % len(self._matches)
        self._apply_highlights()

    # ------------------------------------------------------------ 列运算
    def _calc_columns(self) -> list[str]:
        if self.rb_all.isChecked():
            return ops.numeric_columns(self.work_df)
        return self._checked(self.list_cols)

    def do_calc(self):
        if self.work_df.empty:
            self._warn("请先上传一张表格。")
            return
        op = self.cmb_op.currentText()
        cols = self._calc_columns()
        if not cols:
            self._warn("还没有选择列。\n\n先在左侧列表里勾选要处理的列"
                       + ("" if op in (ops.SORT_ASC, ops.SORT_DESC) else "，或选「全表所有数值列」")
                       + "。")
            return

        if op in ops.AGG_OPS:
            rows = ops.column_stats(self.work_df, cols, [op])
            if not rows:
                self._warn("选中的列没有可用数值。")
                return
            self._fill_result(rows)
            empty = sum(1 for r in rows if r["结果"] is None)
            self.lbl_calc.setText(f"{len(rows)} 个结果"
                                  + (f"，其中 {empty} 列没有数值" if empty else ""))
            self.msg(f"{op}：已计算 {len(rows)} 列")
            return

        if op in (ops.SORT_ASC, ops.SORT_DESC):
            asc = op == ops.SORT_ASC
            try:
                new_df, note = ops.sort_table(self.work_df, cols, asc)
            except ValueError as e:
                self._warn(str(e))
                return
            self.work_df = new_df
            self._dirty = True
            self._sorted = True
            self._refresh_view()
            self._mark_sorted(cols[0], asc)
            self.view.scrollToTop()      # 排完回第一行，一眼看到结果
            self._fill_result([{"列名": c, "操作": op, "结果": "已重排", "说明": note}
                               for c in cols])
            self.lbl_calc.setText(note)
            self.msg(f"{op}：「{'、'.join(cols)}」整表已重排")
            return

        asc = op == ops.RANK_ASC
        # 已经生成过的「XX排名」列不再参与排名，避免出现「金额排名排名」
        cols = [c for c in cols if not str(c).endswith("排名")]
        if not cols:
            self._warn("选中的都是已经生成过的排名列，不用再排名了。")
            return
        new_df, added = ops.apply_rank(self.work_df, cols, asc)
        if not added:
            self._warn("选中的列没有可用数值，无法排名。")
            return
        # 排名后按同一列把整张表排好：第 1 名在最上面，其余列跟着一起走，不会错位
        try:
            new_df, note = ops.sort_table(new_df, cols, asc)
        except ValueError:
            pass
        self.work_df = new_df
        self._dirty = True
        self._sorted = True
        self._rebuild_columns()
        self._refresh_view()
        self._mark_sorted(cols[0], asc)
        self.view.scrollToTop()
        rows = [{"列名": n, "操作": op, "结果": "已新增", "说明":
                 ("按从小到大排，最小 = 第 1 名" if asc else
                  "按从大到小排，最大 = 第 1 名") + "；并列同名次；整表已按此列重排"}
                for n in added]
        self._fill_result(rows)
        self.lbl_calc.setText(f"已新增 {len(added)} 个排名列，" + note)
        self.msg(f"{op}：新增 {len(added)} 个排名列，并已重排整表")

    def _fill_result(self, rows: list[dict]):
        t = self.tbl_result
        t.setRowCount(len(rows))
        for i, r in enumerate(rows):
            raw = r.get("结果", "")
            shown = "—" if raw is None else (raw if isinstance(raw, str) else ops.fmt_num(raw))
            for j, v in enumerate((r.get("列名", ""), r.get("操作", ""), shown)):
                it = QTableWidgetItem(str(v))
                if j == 2:
                    it.setTextAlignment(int(Qt.AlignRight | Qt.AlignVCenter))
                it.setToolTip(r.get("说明", ""))
                t.setItem(i, j, it)

    # ------------------------------------------------------------ 替换
    def do_replace(self):
        if self.work_df.empty:
            self._warn("请先上传一张表格。")
            return
        find = self.ed_find.text()
        if not find:
            self._warn("请先填写「查找」内容。")
            return
        repl = self.ed_repl.text()
        cols = None
        if self.chk_scope.isChecked():
            cols = self._checked(self.list_cols)
            if not cols:
                self._warn("勾了「只处理第 2 步勾选的列」，但第 2 步一列都没勾。")
                return
        new_df, cells, hits = ops.replace_cells(
            self.work_df, find, repl, whole=self.chk_whole.isChecked(),
            case=self.chk_case_rep.isChecked(), columns=cols)
        if not cells:
            self.lbl_replace.setText(f"没有找到「{find}」，表格未改动")
            self.msg(f"替换：没有找到「{find}」")
            return
        self._undo.append(self.work_df)
        if len(self._undo) > 10:
            self._undo.pop(0)
        self.work_df = new_df
        self._dirty = True
        self._refresh_view()
        extra = "" if self.chk_whole.isChecked() or hits == cells else f"，共 {hits} 处"
        self.lbl_replace.setText(f"已替换 {cells} 个单元格{extra}；可点「撤销上一次」还原")
        self.msg(f"替换「{find}」→「{repl}」：{cells} 个单元格")

    def _is_dirty(self) -> bool:
        """有没有做过替换 / 排名：列变了、行数变了、或有替换可撤销。"""
        if self.orig_df is None:
            return False
        if list(self.work_df.columns) != list(self.orig_df.columns):
            return True
        if self.work_df.shape != self.orig_df.shape:
            return True
        return bool(self._undo) or self._sorted

    def undo_replace(self):
        if not self._undo:
            return
        self.work_df = self._undo.pop()
        self._dirty = self._is_dirty()
        self._refresh_view()
        self.lbl_replace.setText("已撤销最近一次替换")
        self.msg("已撤销上一次替换")

    def reset_table(self):
        if self.orig_df is None:
            return
        if self._dirty and not self._confirm_discard("恢复原表"):
            return
        self.work_df = self.orig_df.copy()
        self._undo.clear()
        self._dirty = False
        self._sorted = False
        self.lbl_replace.setText("")
        self.lbl_calc.setText("")
        self._rebuild_columns()
        self._refresh_view()
        self.msg("已恢复成刚上传时的表")

    def export_table(self):
        if self.orig_df is None or self.work_df.empty:
            return
        stem = os.path.splitext(os.path.basename(self._path))[0] if self._path else "单表处置"
        path, _ = QFileDialog.getSaveFileName(
            self, "导出当前表", f"{stem}_处置结果.xlsx",
            "Excel 文件 (*.xlsx);;CSV 文件 (*.csv)")
        if not path:
            return
        if not os.path.splitext(path)[1]:
            path += ".xlsx"
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            if path.lower().endswith(".csv"):
                exporter.export_csv(self.work_df, path)
            else:
                exporter.export_xlsx(self.work_df, path, sheet_name="单表处置")
        except Exception as e:
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, "导出失败", str(e))
            return
        QApplication.restoreOverrideCursor()
        self.msg(f"已导出当前表：{len(self.work_df)} 行 × {self.work_df.shape[1]} 列")
        QMessageBox.information(self, "导出成功",
                                f"已导出 {len(self.work_df)} 行 × "
                                f"{self.work_df.shape[1]} 列\n\n{path}")

    # ------------------------------------------------------------ 透视
    def _make_pivot(self) -> tuple[pd.DataFrame, str]:
        rows = self._checked(self.list_rows)
        col = self.cmb_pcol.currentText()
        col = None if col in ("", NONE_TXT) else col
        val = self.cmb_pval.currentText()
        agg = self.cmb_pagg.currentText()
        if val and agg not in ("计数", "去重计数") and not ops.numeric_like(self.work_df[val]):
            raise ValueError(f"「{val}」不是数值列，只能用「计数」或「去重计数」汇总。")
        df = ops.build_pivot(self.work_df, rows, col, [val] if val else [], agg)
        desc = f"行：{'、'.join(rows)}"
        if col:
            desc += f"　列：{col}"
        desc += f"　值：{val or '—'}（{agg}）"
        return df, desc

    def open_pivot(self):
        if self.work_df.empty:
            self._warn("请先上传一张表格。")
            return
        try:
            df, desc = self._make_pivot()
        except ValueError as e:
            QMessageBox.warning(self, "无法生成透视表", str(e))
            return
        self.lbl_pivot.setText(f"{len(df)} 行 × {df.shape[1]} 列")
        self.msg(f"透视表：{len(df)} 行 × {df.shape[1]} 列")
        PivotDialog(df, desc, self).exec_()
