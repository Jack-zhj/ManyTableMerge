"""多表合成工具 v3.2 —— 界面层

界面按「标准步骤」组织，编号与顶部步骤条一一对应：
    ① 导入数据（文件 / 文件夹）
    ② 合并方式（按基准表 / 仅共同行、重复行、忽略词、归一化选项）
    ③ 关联条件（逐表配字段）
    ④ 匹配方式（精确匹配 / 模糊匹配）
    ⑤ 设置精度（仅模糊匹配时出现，出现后后续步骤序号顺延 +1）
    ⑥ 自动合并（按钮，执行合并）
    ⑦ 导出结果（按钮，把结果存成 Excel / CSV）

「合并结果」是输出区、不是步骤，所以不带序号，用「输出」标签区分。
"""
from __future__ import annotations

import os
import re
from pathlib import Path
import sys
import traceback

import pandas as pd
from PyQt5.QtCore import (QAbstractTableModel, QEvent, QModelIndex, QSize, Qt,
                          QThread, QTimer, pyqtSignal)
from PyQt5.QtGui import QColor, QFont, QIcon, QPainter, QPen
from PyQt5.QtWidgets import (QAbstractItemView, QAction, QApplication, QCheckBox,
                             QComboBox, QDialog, QDialogButtonBox, QFileDialog,
                             QFormLayout, QFrame, QHBoxLayout, QHeaderView,
                             QLabel, QLineEdit, QMainWindow, QMessageBox,
                             QProgressBar, QPushButton, QRadioButton,
                             QSizePolicy, QSplitter, QStackedWidget, QTableWidget,
                             QTableView, QToolTip, QTreeWidget, QTreeWidgetItem,
                             QVBoxLayout, QWidget)

import append_ui
import excel_io
import exporter
import single_table
from merge_core import Condition, merge_tables, suggest_conditions
from ui_common import StepBar

APP_TITLE = "多表合成工具 v3.2"
APP_VERSION = "v3.2"


def app_icon() -> QIcon:
    """程序图标：打包后在 _MEIPASS/assets，源码运行时在项目 assets/。"""
    base = getattr(sys, "_MEIPASS", None)
    if base:
        p = Path(base) / "assets" / "app.ico"
    else:
        p = Path(__file__).resolve().parent.parent / "assets" / "app.ico"
    return QIcon(str(p)) if p.exists() else QIcon()
NONE_TXT = "（无）"   # 第二列留空；完整说明放在 tooltip 里

# 精度设置：1 级 = 连续 2 个字相同，10 级 = 连续 11 个字相同
PRECISION_ITEMS = [f"{i} 级 · 连 {i + 1} 字" for i in range(1, 11)]
DEFAULT_PRECISION_LEVEL = 5          # 默认 5 级 = 连续 6 个字
PREC_LOCK_TIP = ("精确匹配无需设置\n"
                 "本行「④ 匹配」选「模糊匹配」后，这一列才可以调。")
PRECISION_TIP = ("精度 = 要求连续多少个字符完全相同才判为同一条。\n"
                 "汉字、字母、数字都按 1 个字符算，可以任意混排。\n"
                 "1 级最宽松（连续 2 字），10 级最严格（连续 11 字）。\n\n"
                 "比较方式：跳过两侧共同的开头，只看后面的差异部分。\n"
                 "例：「华信通信华南省分公司业务数字化平台系统」与\n"
                 "「华信通信华南省分公司归档文件系统」只共享开头的公司名，\n"
                 "不算同一条；与「业务数字化平台」共享 7 个连续字，算同一条。")

# 界面步骤（顺序即编号）。④ 匹配方式 是固定步骤；
# ⑤ 设置精度 只在有「模糊匹配」条件时出现，出现后「自动合并 / 导出结果」的序号自动 +1。
# 「合并结果」是输出区不是步骤，不带序号。
STEP_IMPORT = "导入数据"
STEP_MODE = "合并方式"
STEP_COND = "关联条件"
STEP_MATCH = "匹配方式"
STEP_PREC = "设置精度"
STEP_MERGE = "自动合并"
STEP_EXPORT = "导出结果"
STEP_RESULT = "合并结果"
STEPS = [("1", STEP_IMPORT), ("2", STEP_MODE), ("3", STEP_COND), ("4", STEP_MATCH)]
HDR_MATCH = "匹配"
HDR_PREC = "设置精度"
STEP_RED = "#D93025"          # 条件表里「④ 匹配」「⑤ 设置精度」的醒目标红
STEP_GREY = "#9AA8BC"         # 该步骤还没出现时的灰字

# 三个工作区在切换条 / QStackedWidget 里的位置（顺序即界面显示顺序）
PAGE_MERGE = 0                # 多表横向合并：按关联条件把多张表横向拼在一起
PAGE_APPEND = 1               # 多表纵向合并：表头一致的表按顺序往下摞
PAGE_SINGLE = 2               # 单表处置：一张表做运算 / 替换 / 检索 / 透视
PAGE_LABELS = ["多表横向合并", "多表纵向合并", "单表处置"]

# 关联条件表格里各固定列的宽度（0/4 两列表名按剩余宽度自动分配）
COND_FIXED = {1: 100, 2: 96, 3: 100, 5: 100, 6: 96, 7: 146, 8: 34}
COND_FIXED_MIN = {1: 86, 2: 84, 3: 90, 5: 86, 6: 84, 7: 120, 8: 32}
COND_NAME_MIN = 104     # 表名列舒服的宽度
COND_NAME_TIGHT = 92    # 窗口挤到极限时表名列还能缩到这么窄
COND_NAME_MAX = 320     # 表名列最多这么宽，多出来的宽度让给「设置精度」
COND_PREC_MAX = 210

# ---------------------------------------------------------------- 主题
THEME_QSS = """
* {
    font-family: "Microsoft YaHei UI", "Microsoft YaHei", "PingFang SC", "Segoe UI", sans-serif;
    font-size: 13px;
}
QMainWindow, QDialog { background: #F4F7FC; }
QWidget#centralRoot { background: #F4F7FC; }

QToolBar {
    background: #FFFFFF;
    border: none;
    border-bottom: 1px solid #E4EBF5;
    padding: 9px 14px;
    spacing: 7px;
}
QToolBar::separator { background: #E4EBF5; width: 1px; margin: 5px 8px; }
QToolBar QToolButton {
    background: #EAF2FE; border: 1px solid #D3E2F8; border-radius: 8px;
    padding: 7px 13px; color: #21456F;
}
QToolBar QToolButton:hover { background: #DBE9FC; border-color: #A3C4F1; color: #14459E; }
QToolBar QToolButton:pressed { background: #CDE0FA; }
QToolBar QToolButton:disabled { color: #AEB9C9; border-color: #E9EEF6; background: #F5F8FD; }

QLabel#appTitle { color: #14243B; font-size: 16px; font-weight: 700; padding-right: 2px; }
QLabel#appVer {
    color: #3C6BD8; background: #EAF1FE; border: 1px solid #D6E3FB;
    border-radius: 8px; padding: 1px 7px; font-size: 11px;
}

QFrame#card { background: #FFFFFF; border: 1px solid #E4EBF5; border-radius: 12px; }
QLabel#cardNum {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 #5290F6, stop:1 #2F6FEB);
    color: #FFFFFF; border-radius: 11px; font-weight: bold; font-size: 13px;
}
QLabel#cardTitle { color: #1B2A3D; font-size: 14px; font-weight: 600; }
QLabel#cardSub { color: #7E8CA2; font-size: 12px; }
QLabel#cardTag {
    background: #EFF5FF; color: #2F6FEB; border: 1px solid #D6E4FB;
    border-radius: 8px; padding: 1px 8px; font-size: 11px;
}
QLabel#hint { color: #74839A; font-size: 12px; }
QLabel#pageTitle { color: #16283F; font-size: 15px; font-weight: 700; }
QLabel#statText { color: #1D4FD8; font-size: 13px; font-weight: 600; }

QLabel#stepChip {
    background: #FFFFFF; color: #7B889C; border: 1px solid #E4EBF5;
    border-radius: 13px; padding: 6px 14px;
}
QLabel#stepChip[state="active"] {
    background: #2F6FEB; color: #FFFFFF; border: 1px solid #2F6FEB; font-weight: 600;
}
QLabel#stepChip[state="done"] {
    background: #EAF8F0; color: #17784A; border: 1px solid #CFEDDC;
}
QLabel#stepArrow { color: #B7C4D6; font-size: 13px; }

QLineEdit, QComboBox {
    background: #FFFFFF; border: 1px solid #DBE4F2; border-radius: 8px;
    padding: 6px 9px; color: #22344A; selection-background-color: #CFE0FF;
    selection-color: #16283F;
}
QLineEdit:hover, QComboBox:hover { border-color: #B9CDEE; }
QLineEdit:focus, QComboBox:focus { border: 1px solid #6D9BF0; }
QLineEdit:disabled, QComboBox:disabled {
    background: #F7F9FD; color: #A9B4C4; border-color: #E9EEF6;
}
/* 精度列的「暂不可用」外观：仍然可点，点了会提示原因 */
QComboBox[state="off"] { background: #F7F9FD; color: #A9B4C4; border-color: #E9EEF6; }
QComboBox::drop-down { border: none; width: 22px; }
QComboBox QAbstractItemView {
    background: #FFFFFF; border: 1px solid #DFE8F4; border-radius: 8px;
    selection-background-color: #E8F0FF; selection-color: #16283F;
    outline: none; padding: 4px;
}

QCheckBox, QRadioButton { color: #33465F; spacing: 7px; padding: 2px 0; }
QCheckBox:hover, QRadioButton:hover { color: #1D4FD8; }

QPushButton {
    background: #E8F1FD; border: 1px solid #C9DCF8; border-radius: 8px;
    padding: 7px 14px; color: #21456F;
}
QPushButton:hover { background: #DCEAFC; border-color: #9CC0F1; color: #14459E; }
QPushButton:pressed { background: #CEE1FB; border-color: #7FAEEA; }
QPushButton:disabled {
    color: #AEBECD; background: #F2F6FC; border-color: #E3EAF5;
}
QPushButton[class="primary"] {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #D3E6FE, stop:1 #BCD8FC);
    border: 1px solid #8CB6F0; color: #123E8C; font-weight: 700;
}
QPushButton[class="primary"]:hover {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #C6DEFC, stop:1 #A9CCFA);
    border-color: #6F9FEC; color: #0F3480;
}
QPushButton[class="primary"]:pressed {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #B7D3FA, stop:1 #98C0F7);
}
QPushButton[class="primary"]:disabled {
    background: #F1F5FC; border-color: #DFE7F3; color: #AEBECD;
}
QPushButton[class="ghost"] {
    background: #EDF4FE; border: 1px solid #D6E5F9; color: #2A4C78; padding: 6px 11px;
}
QPushButton[class="ghost"]:hover { background: #DFECFD; border-color: #AFCCF3; color: #14459E; }
QPushButton[class="danger"] {
    background: #E9F2FD; border: 1px solid #EECFC8; color: #C0392B; padding: 6px 11px;
}
QPushButton[class="danger"]:hover { background: #DCEAFC; border-color: #E3B3A9; }
QPushButton[class="danger"]:disabled { background: #F2F6FC; border-color: #E3EAF5; color: #B7C0CD; }

QTableView, QTableWidget {
    background: #FFFFFF; alternate-background-color: #F8FBFF;
    border: 1px solid #E6EDF7; border-radius: 8px;
    gridline-color: #EEF3FA;
    selection-background-color: #DCE9FF; selection-color: #16283F;
}
QTableView::item, QTableWidget::item { padding: 1px 6px; }
QHeaderView { background: #FFFFFF; }
QHeaderView::section {
    background: #F2F6FD; color: #3B4E66; border: none;
    border-right: 1px solid #E6EDF7; border-bottom: 1px solid #E6EDF7;
    padding: 7px 8px; font-weight: 600;
}
QHeaderView::section:hover { background: #E9F1FE; color: #1D4FD8; }
QTableCornerButton::section { background: #F2F6FD; border: none; }

QScrollBar:vertical { background: transparent; width: 12px; margin: 2px 1px; }
QScrollBar::handle:vertical { background: #CBD8EA; border-radius: 5px; min-height: 26px; }
QScrollBar::handle:vertical:hover { background: #A9BEDA; }
QScrollBar:horizontal { background: transparent; height: 12px; margin: 1px 2px; }
QScrollBar::handle:horizontal { background: #CBD8EA; border-radius: 5px; min-width: 26px; }
QScrollBar::handle:horizontal:hover { background: #A9BEDA; }
QScrollBar::add-line, QScrollBar::sub-line { width: 0; height: 0; }
QScrollBar::add-page, QScrollBar::sub-page { background: transparent; }

QSplitter::handle { background: transparent; }
QStatusBar { background: #FFFFFF; border-top: 1px solid #E4EBF5; color: #5A6B82; }
QStatusBar::item { border: none; }
QProgressBar {
    background: #EEF3FB; border: 1px solid #E1E9F5; border-radius: 6px;
    min-height: 12px; max-height: 12px; text-align: center; color: #4A5E79;
}
QProgressBar::chunk {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #5290F6, stop:1 #2F6FEB);
    border-radius: 5px;
}
QToolTip {
    background: #1E334F; color: #FFFFFF; border: 1px solid #1E334F;
    border-radius: 6px; padding: 6px 9px;
}

/* 模块切换条：多表横向合并 / 多表纵向合并 / 单表处置 */
QWidget#moduleSwitch {
    background: #FFFFFF; border: 1px solid #E4EBF5; border-radius: 11px;
}
QPushButton#segBtn {
    background: #F4F8FE; border: 1px solid #E6EEFB; border-radius: 8px;
    padding: 6px 18px; color: #4E6280; font-weight: 600;
}
QPushButton#segBtn:hover { background: #E9F2FE; color: #1D4FD8; border-color: #CFE0F8; }
QPushButton#segBtn[state="on"] {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 #5290F6, stop:1 #2F6FEB);
    color: #FFFFFF; border: 1px solid #2F6FEB;
}
QPushButton#segBtn[state="on"]:hover { color: #FFFFFF; border-color: #2F6FEB; }
QLabel#moduleHint { color: #7E8CA2; font-size: 12px; padding-left: 4px; }

/* 单表处置右侧的三个工具页签 */
QWidget#toolSwitch {
    background: #FFFFFF; border: 1px solid #E4EBF5; border-radius: 10px;
}
QPushButton#toolSeg {
    background: #F4F8FE; border: 1px solid #E6EEFB; border-radius: 7px;
    padding: 5px 10px; color: #4E6280; font-weight: 600; font-size: 12px;
}
QPushButton#toolSeg:hover { background: #E9F2FE; color: #1D4FD8; border-color: #CFE0F8; }
QPushButton#toolSeg[state="on"] {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 #5290F6, stop:1 #2F6FEB);
    color: #FFFFFF; border: 1px solid #2F6FEB;
}
QPushButton#toolSeg[state="on"]:hover { color: #FFFFFF; border-color: #2F6FEB; }

/* 单表处置里的勾选列表 */
QListWidget {
    background: #FFFFFF; border: 1px solid #E6EDF7; border-radius: 8px; padding: 3px;
}
QListWidget::item { padding: 3px 5px; border-radius: 5px; color: #22344A; }
QListWidget::item:hover { background: #F2F7FF; }
QListWidget::item:selected { background: #E3EEFF; color: #123E8C; }
"""


# ---------------------------------------------------------------- 模型

class PandasModel(QAbstractTableModel):
    def __init__(self, df: pd.DataFrame | None = None, parent=None):
        super().__init__(parent)
        self._df = df if df is not None else pd.DataFrame()

    def set_df(self, df: pd.DataFrame):
        self.beginResetModel()
        self._df = df
        self.endResetModel()

    @property
    def df(self) -> pd.DataFrame:
        return self._df

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self._df)

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else self._df.shape[1]

    def data(self, index, role=Qt.DisplayRole):
        if not index.isValid():
            return None
        if role in (Qt.DisplayRole, Qt.ToolTipRole):
            v = self._df.iat[index.row(), index.column()]
            if v is None or (isinstance(v, float) and v != v):
                return "" if role == Qt.DisplayRole else None
            if isinstance(v, float):
                return f"{v:g}"
            return str(v)
        if role == Qt.TextAlignmentRole:
            return int(Qt.AlignLeft | Qt.AlignVCenter)
        return None

    def headerData(self, section, orientation, role=Qt.DisplayRole):
        if role != Qt.DisplayRole:
            return None
        if orientation == Qt.Horizontal:
            return str(self._df.columns[section])
        return str(section + 1)

    def sort(self, column: int, order=Qt.AscendingOrder):
        """点表头排序：数字按数值排、文本按字符排，空值永远沉底。"""
        if self._df.empty or not (0 <= column < self._df.shape[1]):
            return
        col = self._df.columns[column]
        key = pd.to_numeric(self._df[col], errors="coerce")
        by_value = key.notna().all()      # 整列都能转数字才按数值排
        self.layoutAboutToBeChanged.emit()
        df = self._df
        if by_value:
            tmp = "__sortkey__"
            while tmp in df.columns:
                tmp += "_"
            df = df.assign(**{tmp: key}).sort_values(
                tmp, ascending=(order == Qt.AscendingOrder),
                kind="mergesort", na_position="last").drop(columns=tmp)
        else:
            df = df.sort_values(col, ascending=(order == Qt.AscendingOrder),
                                kind="mergesort", na_position="last")
        self._df = df.reset_index(drop=True)
        self.layoutChanged.emit()


class ElideComboBox(QComboBox):
    """文字被控件宽度截断时，悬停用 tooltip 显示完整名称。

    另外自己画一个下拉箭头：QSS 接管 QComboBox 后原生箭头会消失，
    看起来和普通输入框没区别，这里补一个淡色 V 形箭头。
    """

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMouseTracking(True)
        self._locked = False
        self.lock_text = ""      # 不可用时点一下要给用户的提示

    def set_locked(self, locked: bool, hint: str = ""):
        """锁定后用淡灰外观表示不可调，但保持可点击 —— 点了弹提示告诉用户为什么。"""
        locked = bool(locked)
        self._locked = locked
        self.lock_text = hint if locked else ""
        widget = "off" if locked else ""
        if self.property("state") != widget:
            self.setProperty("state", widget)
            self.style().unpolish(self)
            self.style().polish(self)
            self.update()
        # 锁定时别拿焦点，否则点一下会留下蓝色聚焦边框，看着像能改
        self.setFocusPolicy(Qt.NoFocus if locked else Qt.StrongFocus)
        self.setToolTip(self.lock_text)

    def mousePressEvent(self, e):
        if self._locked and self.lock_text:
            QToolTip.showText(self.mapToGlobal(e.pos()), self.lock_text, self)
            e.accept()
            return
        super().mousePressEvent(e)

    def showPopup(self):
        if self._locked and self.lock_text:
            QToolTip.showText(self.mapToGlobal(self.rect().center()), self.lock_text, self)
            return
        super().showPopup()

    def wheelEvent(self, e):
        if self._locked:
            e.accept()
            return
        super().wheelEvent(e)

    def paintEvent(self, e):
        super().paintEvent(e)
        if not self.count():
            return
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        dim = self._locked or not self.isEnabled()
        p.setPen(QPen(QColor("#C2CDDC" if dim else "#5B7CA6"),
                      1.5, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
        cx = self.width() - 12
        cy = int(self.height() / 2) - 1
        p.drawLine(cx - 4, cy - 2, cx, cy + 3)
        p.drawLine(cx, cy + 3, cx + 4, cy - 2)
        p.end()

    def _refresh_tip(self):
        if self._locked and self.lock_text:
            self.setToolTip(self.lock_text)
            return
        text = self.currentText()
        if not text:
            self.setToolTip("")
            return
        # 留出下拉箭头与左右内边距，剩下的才是文字区宽度
        avail = max(16, self.width() - 34)
        if self.fontMetrics().horizontalAdvance(text) > avail:
            self.setToolTip(text)
        else:
            self.setToolTip("")

    def enterEvent(self, e):
        self._refresh_tip()
        super().enterEvent(e)

    def mouseMoveEvent(self, e):
        self._refresh_tip()
        super().mouseMoveEvent(e)

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self._refresh_tip()


class ElideTree(QTreeWidget):
    """文件树：单元格文字被截断时，悬停显示完整文本（含完整路径）。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMouseTracking(True)

    def mouseMoveEvent(self, e):
        it = self.itemAt(e.pos())
        col = self.columnAt(e.pos().x())
        if it is not None and col >= 0:
            text = it.text(col)
            # 第 0 列前面有勾选框/展开箭头，可用宽度更小
            pad = 46 if col == 0 else 18
            avail = max(16, self.columnWidth(col) - pad)
            if text and self.fontMetrics().horizontalAdvance(text) > avail:
                full = it.data(col, Qt.UserRole)
                it.setToolTip(col, str(full) if full else text)
            else:
                it.setToolTip(col, "")
        super().mouseMoveEvent(e)


class ElideHeader(QHeaderView):
    """表头：列名被截断时，悬停显示完整列名。"""

    def __init__(self, orientation, parent=None):
        super().__init__(orientation, parent)
        self.setMouseTracking(True)
        # 自建表头默认不可点，会影响结果表的点击排序
        self.setSectionsClickable(True)

    def viewportEvent(self, e):
        if e.type() == QEvent.ToolTip and self.model() is not None:
            idx = self.logicalIndexAt(e.pos())
            if idx >= 0:
                text = self.model().headerData(idx, self.orientation(), Qt.DisplayRole)
                text = "" if text is None else str(text)
                avail = max(16, self.sectionSize(idx) - 16)
                if text and self.fontMetrics().horizontalAdvance(text) > avail:
                    QToolTip.showText(e.globalPos(), text, self.viewport())
                    return True
        return super().viewportEvent(e)


class CondHeader(QHeaderView):
    """条件表表头：可指定某几列用红字加粗画（步骤号要一眼看见）。

    QSS 里 QHeaderView::section 统一定了字色，item.setForeground 会被盖掉，
    所以这几个特殊列自己画（浅红底 + 红字加粗）。
    """

    def __init__(self, orientation, parent=None):
        super().__init__(orientation, parent)
        self._hot: dict[int, tuple[str, str]] = {}

    def set_hot(self, cols: dict[int, tuple[str, str]]):
        """{列号: (显示文字, 颜色)}；传空字典就恢复成普通表头。"""
        if cols == self._hot:
            return
        self._hot = dict(cols)
        self.viewport().update()

    def hot_cols(self) -> list[int]:
        return sorted(self._hot)

    def paintSection(self, painter, rect, index):
        hot = self._hot.get(index)
        if not hot:
            super().paintSection(painter, rect, index)
            return
        text, color = hot
        painter.save()
        painter.fillRect(rect, QColor("#FDF1EF"))
        painter.setPen(QColor("#F2D6D1"))
        painter.drawLine(rect.right() - 1, rect.top(), rect.right() - 1, rect.bottom())
        painter.drawLine(rect.left(), rect.bottom() - 1, rect.right(), rect.bottom() - 1)
        f = QFont(self.font())
        f.setBold(True)
        if f.pointSize() > 0:
            f.setPointSize(f.pointSize())
        painter.setFont(f)
        painter.setPen(QColor(color))
        painter.drawText(rect, Qt.AlignCenter, text)
        painter.restore()


# StepBar（彩色步骤条）已抽到 ui_common.py，三个模块共用同一套外观


class ModuleSwitch(QWidget):
    """顶部模块切换：多表横向合并 ↔ 多表纵向合并 ↔ 单表处置（平行，点一下就换）。"""

    changed = pyqtSignal(int)

    def __init__(self, labels, parent=None):
        super().__init__(parent)
        self.setObjectName("moduleSwitch")
        self.setSizePolicy(QSizePolicy.Maximum, QSizePolicy.Fixed)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(4, 4, 4, 4)
        lay.setSpacing(4)
        self._btns: list[QPushButton] = []
        for i, text in enumerate(labels):
            b = QPushButton(text)
            b.setObjectName("segBtn")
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


class Task(QThread):
    progress = pyqtSignal(str)
    percent = pyqtSignal(int, int)
    done = pyqtSignal(object)
    failed = pyqtSignal(str)

    def __init__(self, fn, parent=None):
        super().__init__(parent)
        self._fn = fn

    def run(self):
        try:
            res = self._fn(self.progress.emit, self.percent.emit)
            self.done.emit(res)
        except Exception:
            self.failed.emit(traceback.format_exc(limit=6))


# ---------------------------------------------------------------- 全屏结果

class ResultWindow(QDialog):
    """合并结果全屏窗口：与主界面共用同一个模型，筛选 / 排序实时同步。"""

    def __init__(self, model, apply_filter=None, parent=None):
        super().__init__(parent)
        self.setWindowTitle("合并结果 · 全屏查看")
        self.setWindowFlags(Qt.Window)
        self.setMinimumSize(960, 640)
        self._apply = apply_filter

        root = QVBoxLayout(self)
        root.setContentsMargins(16, 14, 16, 14)
        root.setSpacing(10)

        bar = QHBoxLayout()
        bar.setSpacing(10)
        title = QLabel("合并结果 · 全屏查看")
        title.setObjectName("pageTitle")
        bar.addWidget(title)
        self.lbl_stat = QLabel("")
        self.lbl_stat.setObjectName("statText")
        bar.addWidget(self.lbl_stat)
        bar.addStretch(1)

        self.ed = QLineEdit()
        self.ed.setPlaceholderText("在结果中搜索（回车过滤，清空恢复）")
        self.ed.setFixedWidth(320)
        self.ed.returnPressed.connect(self._do_filter)
        bar.addWidget(self.ed)

        btn_close = QPushButton("退出全屏（Esc）")
        btn_close.setProperty("class", "ghost")
        btn_close.clicked.connect(self.close)
        bar.addWidget(btn_close)
        root.addLayout(bar)

        self.view = QTableView()
        self.view.setModel(model)
        # 自定义表头必须在开启排序之前装上，否则点表头不会排序
        self.view.setHorizontalHeader(ElideHeader(Qt.Horizontal, self.view))
        self.view.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.view.horizontalHeader().setDefaultSectionSize(150)
        # 开启排序会立刻按第一列排一次，这里先记下行序再还原，打开全屏不打乱原顺序
        snapshot = getattr(model, "df", None)
        self.view.setSortingEnabled(True)
        if snapshot is not None and model is not None:
            model.set_df(snapshot)
        self.view.horizontalHeader().setSortIndicator(-1, Qt.AscendingOrder)
        self.view.setAlternatingRowColors(True)
        self.view.setWordWrap(False)
        self.view.verticalHeader().setDefaultSectionSize(26)
        root.addWidget(self.view, 1)
        self._fitted = False

    def showEvent(self, e):
        super().showEvent(e)
        if not self._fitted:
            self._fitted = True
            self.view.resizeColumnsToContents()
            for i in range(self.view.horizontalHeader().count()):
                if self.view.columnWidth(i) > 340:
                    self.view.setColumnWidth(i, 340)

    def _do_filter(self):
        if self._apply:
            self._apply(self.ed.text())

    def sync(self, keyword: str, stat: str):
        self.ed.setText(keyword or "")
        self.lbl_stat.setText(stat or "")

    def keyPressEvent(self, e):
        if e.key() in (Qt.Key_Escape, Qt.Key_F11):
            self.close()
            return
        super().keyPressEvent(e)


# ---------------------------------------------------------------- 导出选列

class ColumnPickDialog(QDialog):
    def __init__(self, df: pd.DataFrame, col_map: dict, parent=None):
        super().__init__(parent)
        self.setWindowTitle("选择要导出的列")
        self.resize(760, 620)
        self._checks: list[tuple[str, QCheckBox]] = []

        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 14, 16, 14)
        lay.setSpacing(10)
        lay.addWidget(QLabel("按表勾选需要导出的列（默认全选）："))

        tree = ElideTree()
        tree.setHeaderLabels(["列名", "来源表"])
        groups: dict[str, list[str]] = {}
        for c in df.columns:
            groups.setdefault(col_map.get(str(c), "其他"), []).append(str(c))
        for tname, cols in groups.items():
            top = QTreeWidgetItem([f"{tname}（{len(cols)} 列）", ""])
            top.setFlags(top.flags() | Qt.ItemIsUserCheckable)
            top.setCheckState(0, Qt.Checked)
            tree.addTopLevelItem(top)
            for c in cols:
                it = QTreeWidgetItem([c, tname])
                it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
                it.setCheckState(0, Qt.Checked)
                top.addChild(it)
                self._checks.append((c, None))
            top.setExpanded(True)

        def on_item(item, _col):
            if item.childCount():
                for i in range(item.childCount()):
                    item.child(i).setCheckState(0, item.checkState(0))

        tree.itemChanged.connect(on_item)
        lay.addWidget(tree, 1)

        btns = QDialogButtonBox()
        b_all = btns.addButton("全选", QDialogButtonBox.ActionRole)
        b_none = btns.addButton("全不选", QDialogButtonBox.ActionRole)
        btns.addButton("导出...", QDialogButtonBox.AcceptRole)
        btns.addButton("取消", QDialogButtonBox.RejectRole)
        b_all.clicked.connect(lambda: self._set_all(tree, True))
        b_none.clicked.connect(lambda: self._set_all(tree, False))
        btns.accepted.connect(self.accept)
        btns.rejected.connect(self.reject)
        lay.addWidget(btns)
        self._tree = tree

    def _set_all(self, tree, state):
        for i in range(tree.topLevelItemCount()):
            top = tree.topLevelItem(i)
            top.setCheckState(0, Qt.Checked if state else Qt.Unchecked)
            for j in range(top.childCount()):
                top.child(j).setCheckState(0, Qt.Checked if state else Qt.Unchecked)

    def selected(self) -> list[str]:
        out = []
        tree = self._tree
        for i in range(tree.topLevelItemCount()):
            top = tree.topLevelItem(i)
            for j in range(top.childCount()):
                ch = top.child(j)
                if ch.checkState(0) == Qt.Checked:
                    out.append(ch.text(0))
        return out


# ---------------------------------------------------------------- 主窗口

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_TITLE)
        self.setMinimumSize(1220, 800)
        self.files: list[dict] = []
        self.merged_df: pd.DataFrame | None = None
        self.col_map: dict[str, str] = {}
        self._task: Task | None = None
        self._cond_rows: list[dict] = []
        self._card_badges: dict[str, QLabel] = {}
        self._full: ResultWindow | None = None
        self._exported = False

        app = QApplication.instance()
        if app is not None and not app.property("theme_on"):
            app.setStyleSheet(THEME_QSS)
            app.setProperty("theme_on", True)

        self._build_ui()
        self._update_steps()
        QTimer.singleShot(0, self._balance_split)

    # ------------------------------------------------------------ 卡片
    def _card(self, num: str, title: str, subtitle: str = "",
              right: list[QWidget] | None = None,
              tag: str = "") -> tuple[QFrame, QVBoxLayout]:
        """白色圆角卡片：序号徽标 + 标题 + 说明 + 右侧按钮区。

        num 为空、给了 tag 时画一个「输出」这类小标签，表示它不是步骤。
        """
        frame = QFrame()
        frame.setObjectName("card")
        lay = QVBoxLayout(frame)
        lay.setContentsMargins(14, 12, 14, 13)
        lay.setSpacing(9)

        head = QHBoxLayout()
        head.setSpacing(9)
        if tag:
            chip = QLabel(tag)
            chip.setObjectName("cardTag")
            chip.setAlignment(Qt.AlignCenter)
            chip.setToolTip(f"{title}：结果输出区，不是操作步骤")
            head.addWidget(chip)
        else:
            badge = QLabel(num)
            badge.setObjectName("cardNum")
            badge.setFixedSize(22, 22)
            badge.setAlignment(Qt.AlignCenter)
            badge.setToolTip(f"步骤 {num}：{title}")
            self._card_badges[title] = badge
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

    # ------------------------------------------------------------ UI
    def _build_ui(self):
        bar = self.addToolBar("主工具栏")
        bar.setMovable(False)
        bar.setIconSize(QSize(16, 16))

        title = QLabel("多表合成工具")
        title.setObjectName("appTitle")
        ver = QLabel(APP_VERSION)
        ver.setObjectName("appVer")
        bar.addWidget(title)
        bar.addWidget(ver)
        self._merge_actions: list[QAction] = []

        def sep():
            self._merge_actions.append(bar.addSeparator())

        sep()

        def act(text, slot, tip=""):
            a = QAction(text, self)
            a.setToolTip(tip)
            a.triggered.connect(slot)
            bar.addAction(a)
            self._merge_actions.append(a)
            return a

        act("＋ 添加文件", self.add_files,
            "选择一个或多个 Excel / CSV / HTML（可多选）")
        act("导入文件夹", self.import_folder,
            "选中一个文件夹，自动递归导入其中的全部表格文件及每个 Sheet")
        sep()
        act("移除选中", self.remove_selected, "移除文件树里当前选中的文件")
        act("重新扫描", self.rescan, "重新读取磁盘上已添加的文件（文件被改动后使用）")

        root = QWidget()
        root.setObjectName("centralRoot")
        root_lay = QVBoxLayout(root)
        root_lay.setContentsMargins(12, 10, 12, 10)
        root_lay.setSpacing(10)

        # ---- 模块切换：三个工作区平行，切换不丢各自状态
        head = QHBoxLayout()
        head.setSpacing(10)
        self.module_bar = ModuleSwitch(PAGE_LABELS)
        head.addWidget(self.module_bar)
        self.module_hint = QLabel("")
        self.module_hint.setObjectName("moduleHint")
        head.addWidget(self.module_hint, 1)
        root_lay.addLayout(head)

        self.stack = QStackedWidget()
        self.stack.addWidget(self._merge_page())
        self.append_page = append_ui.AppendPage()
        self.stack.addWidget(self.append_page)
        self.single_page = single_table.SingleTablePage()
        self.stack.addWidget(self.single_page)
        root_lay.addWidget(self.stack, 1)
        self.setCentralWidget(root)
        self.module_bar.changed.connect(self._on_module_changed)

        self.lbl_status = QLabel("就绪")
        self.progress = QProgressBar()
        self.progress.setFixedWidth(240)
        self.progress.setVisible(False)
        sb = self.statusBar()
        sb.addWidget(self.lbl_status, 1)
        sb.addPermanentWidget(self.progress)
        self.single_page.message.connect(self.lbl_status.setText)
        self.append_page.message.connect(self.lbl_status.setText)
        self._on_module_changed(0)

    def _merge_page(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(10)

        self.step_bar = StepBar(STEPS)
        lay.addWidget(self.step_bar)

        split = QSplitter(Qt.Horizontal)
        split.setHandleWidth(10)
        split.addWidget(self._left_panel())
        split.addWidget(self._right_panel())
        # 不用拉伸因子：宽度完全由 _balance_split 按比例分配，避免两边互抢
        split.setSizes([420, 900])
        self._split = split
        lay.addWidget(split, 1)
        return page

    def _on_module_changed(self, i: int):
        if not hasattr(self, "stack"):
            return
        self.stack.setCurrentIndex(i)
        on_merge = i == PAGE_MERGE
        for a in getattr(self, "_merge_actions", []):
            a.setVisible(on_merge)
        if on_merge:
            self.module_hint.setText("多表横向合并：按关联条件把多张表拼成一张宽表，支持文件夹批量导入、模糊匹配与导出")
            if hasattr(self, "lbl_status"):
                self.lbl_status.setText("就绪")
        elif i == PAGE_APPEND:
            self.module_hint.setText("多表纵向合并：表头一致的多张表按顺序往下摞，行号 / 序号跨表连续")
            if hasattr(self, "lbl_status"):
                self.lbl_status.setText("多表纵向合并：先添加表头一致的表格")
        else:
            self.module_hint.setText("单表处置：列运算（求和 / 平均 / 中位数 / 最大差值 / 排序 / 排名）、"
                                     "全局替换、全表检索、透视表")
            if hasattr(self, "lbl_status"):
                self.lbl_status.setText("单表处置：先上传一张表格")

    def _left_panel(self) -> QWidget:
        w = QWidget()
        w.setMinimumWidth(340)
        lay = QVBoxLayout(w)
        lay.setContentsMargins(2, 2, 4, 2)
        lay.setSpacing(10)

        box, bl = self._card("1", "数据表", "勾选参与合并的表，第一张为基准表")
        self.tree = ElideTree()
        self.tree.setHeaderLabels(["文件 / Sheet", "行 × 列"])
        self.tree.setColumnWidth(0, 300)
        self.tree.setAlternatingRowColors(True)
        self.tree.itemChanged.connect(self._on_tree_changed)
        bl.addWidget(self.tree, 1)
        hint = QLabel("提示：点文件左侧方框可整份勾选 / 取消；单文件多 Sheet 时逐张勾选即可。")
        hint.setObjectName("hint")
        hint.setWordWrap(True)
        bl.addWidget(hint)
        lay.addWidget(box, 1)

        opt, ol = self._card("2", "合并方式", "先决定结果的长度与重复行处理")
        inner = QVBoxLayout()
        inner.setSpacing(6)
        self.rb_left = QRadioButton("按基准表输出（行数一致，缺的留空）")
        self.rb_inner = QRadioButton("只显示共同行（各表都匹配上）")
        self.rb_left.setChecked(True)
        inner.addWidget(self.rb_left)
        inner.addWidget(self.rb_inner)

        form = QFormLayout()
        form.setContentsMargins(0, 2, 0, 0)
        form.setSpacing(8)
        self.cmb_dup = ElideComboBox()
        self.cmb_dup.addItems(["一对多只取第一条（行数不膨胀）", "一对多全部展开（可能多出行）"])
        form.addRow("重复行：", self.cmb_dup)

        self.ed_ignore = QLineEdit()
        self.ed_ignore.setPlaceholderText("选填：公司名 / 地址 / 信件抬头等公共部分，逗号分隔")
        self.ed_ignore.setToolTip(
            "匹配前先把这些文字从两侧值里删掉，再比较。\n"
            "适合两边都带同一段公司名、地址、抬头的情况，例如：\n"
            "  华信通信华南省分公司，云岭省临江市青松区建设路200号，尊敬的\n"
            "多个用逗号、分号或顿号分隔，不分先后顺序。\n"
            "只影响匹配，导出结果里仍是原始值。")
        form.addRow("忽略词：", self.ed_ignore)
        inner.addLayout(form)

        grid = QHBoxLayout()
        grid.setSpacing(14)
        col1 = QVBoxLayout()
        col1.setSpacing(2)
        col2 = QVBoxLayout()
        col2.setSpacing(2)
        self.chk_lower = QCheckBox("忽略大小写")
        self.chk_space = QCheckBox("忽略所有空格")
        self.chk_nfkc = QCheckBox("全角/半角统一")
        self.chk_num = QCheckBox("数字格式统一（1 = 1.0）")
        for c in (self.chk_lower, self.chk_space, self.chk_nfkc, self.chk_num):
            c.setChecked(True)
        col1.addWidget(self.chk_lower)
        col1.addWidget(self.chk_space)
        col2.addWidget(self.chk_nfkc)
        col2.addWidget(self.chk_num)
        grid.addLayout(col1)
        grid.addLayout(col2, 1)
        inner.addLayout(grid)
        ol.addLayout(inner)
        lay.addWidget(opt)
        return w

    def _right_panel(self) -> QWidget:
        sp = QSplitter(Qt.Vertical)
        sp.setHandleWidth(10)

        # ---- ③ 关联条件
        self.act_auto = QPushButton("自动配条件")
        self.act_auto.setProperty("class", "ghost")
        self.act_auto.setToolTip("按列名与取值重合度自动为所有表生成条件")
        self.act_auto.clicked.connect(self.auto_cond)

        self.act_clear = QPushButton("清空全部")
        self.act_clear.setProperty("class", "danger")
        self.act_clear.setToolTip("清空已加的表、已配的条件和合并结果（不动磁盘上的原文件）")
        self.act_clear.clicked.connect(self.clear_all)

        box, bl = self._card("3", "关联条件", "",
                             right=[self.act_auto, self.act_clear])
        self.cond_table = QTableWidget(0, 9)
        self.cond_table.setHorizontalHeader(CondHeader(Qt.Horizontal, self.cond_table))
        self.cond_table.setHorizontalHeaderLabels(
            ["表A", "列A1", "列A2", f"④ {HDR_MATCH}", "表B", "列B1", "列B2", HDR_PREC, ""])
        hh = self.cond_table.horizontalHeader()
        # 两个「表名」列吃掉剩余宽度，其余列按内容固定，避免精度/删除键被挤没
        hh.setSectionResizeMode(QHeaderView.Fixed)
        hh.setMinimumSectionSize(24)
        for col, w in COND_FIXED.items():
            self.cond_table.setColumnWidth(col, w)
        self.cond_table.horizontalHeaderItem(7).setToolTip(PRECISION_TIP)
        # 单元格内控件紧凑一点，行高才能压住
        self.cond_table.setStyleSheet(
            "QComboBox { padding: 2px 4px; }"
            "QComboBox::drop-down { width: 16px; }"
            "QPushButton { padding: 3px 6px; }")
        self.cond_table.verticalHeader().setVisible(False)
        self.cond_table.verticalHeader().setDefaultSectionSize(34)
        self.cond_table.setSelectionMode(QAbstractItemView.NoSelection)
        self.cond_table.setMinimumHeight(190)
        self.cond_table.installEventFilter(self)
        bl.addWidget(self.cond_table, 1)

        self.act_merge = QPushButton("自动合并")
        self.act_merge.setProperty("class", "primary")
        self.act_merge.setToolTip("按已配好的条件把所有勾选的表一次合并（F5）")
        self.act_merge.setShortcut("F5")
        self.act_merge.clicked.connect(self.do_merge)

        self.act_export = QPushButton("导出结果")
        self.act_export.setEnabled(False)
        self.act_export.setToolTip("先选要导出的列，再保存为 Excel / CSV（Ctrl+S）")
        self.act_export.setShortcut("Ctrl+S")
        self.act_export.clicked.connect(self.do_export)

        row = QHBoxLayout()
        row.setSpacing(8)
        b_add = QPushButton("＋ 添加条件")
        b_add.clicked.connect(lambda: self.add_condition())
        b_del = QPushButton("－ 删除末行")
        b_del.clicked.connect(self.remove_last_condition)
        row.addWidget(b_add)
        row.addWidget(b_del)
        self.lbl_cond = QLabel("尚未配置条件")
        self.lbl_cond.setObjectName("hint")
        row.addWidget(self.lbl_cond, 1)
        row.addWidget(self.act_merge)
        row.addWidget(self.act_export)
        bl.addLayout(row)
        sp.addWidget(box)

        # ---- 合并结果（输出区，不是步骤，所以用「输出」标签而不是序号）
        self.ed_filter = QLineEdit()
        self.ed_filter.setPlaceholderText("在结果中搜索（回车过滤）")
        self.ed_filter.setFixedWidth(210)
        self.ed_filter.returnPressed.connect(self.apply_filter)

        self.btn_full = QPushButton("全屏查看")
        self.btn_full.setProperty("class", "ghost")
        self.btn_full.setToolTip("把合并结果放大到整个屏幕查看（也可双击表格，Esc 退出）")
        self.btn_full.clicked.connect(self.show_fullscreen)

        rbox, rl = self._card("", "合并结果", "",
                              right=[self.ed_filter, self.btn_full], tag="输出")
        top = QHBoxLayout()
        top.setSpacing(8)
        self.lbl_stat = QLabel("还没有结果")
        self.lbl_stat.setObjectName("statText")
        top.addWidget(self.lbl_stat, 1)
        tip = QLabel("点表头排序；双击表格进入全屏")
        tip.setObjectName("hint")
        top.addWidget(tip)
        rl.addLayout(top)

        self.view = QTableView()
        self.model = PandasModel()
        self.view.setModel(self.model)
        self.view.setHorizontalHeader(ElideHeader(Qt.Horizontal, self.view))
        self.view.setSortingEnabled(True)
        self.view.horizontalHeader().setSortIndicator(-1, Qt.AscendingOrder)
        self.view.setAlternatingRowColors(True)
        self.view.setWordWrap(False)
        self.view.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.view.horizontalHeader().setDefaultSectionSize(130)
        self.view.verticalHeader().setDefaultSectionSize(25)
        self.view.doubleClicked.connect(lambda *_: self.show_fullscreen())
        rl.addWidget(self.view, 1)
        sp.addWidget(rbox)
        sp.setChildrenCollapsible(False)
        sp.setSizes([250, 460])
        return sp

    # ------------------------------------------------------------ 布局
    def resizeEvent(self, ev):
        super().resizeEvent(ev)
        self._balance_split()

    def _balance_split(self):
        """窗口变窄时把左栏收一收，给条件表留出完整显示 9 列的宽度。"""
        sp = getattr(self, "_split", None)
        if sp is None:
            return
        sizes = sp.sizes()
        total = sum(sizes)
        if total <= 0:
            return
        want = max(330, min(430, int(total * 0.27)))
        if abs(sizes[0] - want) > 14:
            sp.setSizes([want, total - want])

    # ------------------------------------------------------------ 步骤状态
    def eventFilter(self, obj, ev):
        if obj is getattr(self, "cond_table", None) and ev.type() in (QEvent.Resize, QEvent.Show):
            self._fit_cond_cols()
            # 布局稳定后视口宽度才准确，再校一次（幂等，不会来回抖）
            QTimer.singleShot(0, self._fit_cond_cols)
        return super().eventFilter(obj, ev)
    def _fit_cond_cols(self):
        """按可用宽度分配列宽：表名两列先宽后窄，窗口挤到极限时固定列等比压缩，
        保证 9 列（含「设置精度」和删除键）始终完整可见、不出横向滚动条。"""
        t = self.cond_table
        if t.columnCount() < 9:
            return
        avail = (t.viewport().width() or (t.width() - 2)) - 2
        pref_sum = sum(COND_FIXED.values())
        if avail >= pref_sum + 2 * COND_NAME_MIN:
            fixed = dict(COND_FIXED)
        else:
            budget = max(sum(COND_FIXED_MIN.values()), avail - 2 * COND_NAME_TIGHT)
            scale = budget / pref_sum
            fixed = {c: max(COND_FIXED_MIN[c], int(w * scale))
                     for c, w in COND_FIXED.items()}
        rest = avail - sum(fixed.values())
        name_w = max(COND_NAME_TIGHT, min(COND_NAME_MAX, rest // 2))
        # 表名封顶后剩下的宽度给「设置精度」，不让右边空一大块
        surplus = rest - name_w * 2
        if surplus > 0:
            fixed[7] = min(COND_PREC_MAX, fixed[7] + surplus)
        for c, w in fixed.items():
            if t.columnWidth(c) != w:
                t.setColumnWidth(c, w)
        for c in (0, 4):
            if t.columnWidth(c) != name_w:
                t.setColumnWidth(c, name_w)

    def _has_fuzzy(self) -> bool:
        """是否有任何一条「模糊匹配」条件 —— 决定「设置精度」这一步是否出现。"""
        t = getattr(self, "cond_table", None)
        if t is None:
            return False
        for r in range(t.rowCount()):
            w = t.cellWidget(r, 3)
            if w is not None and w.currentText() == "模糊匹配":
                return True
        return False

    def _step_items(self) -> list[tuple[str, str]]:
        """步骤列表：①导入 ②方式 ③条件 ④匹配 [⑤精度] ⑥自动合并 ⑦导出结果。"""
        items = list(STEPS)
        n = len(items)
        if self._has_fuzzy():
            n += 1
            items.append((str(n), STEP_PREC))
        items.append((str(n + 1), STEP_MERGE))
        items.append((str(n + 2), STEP_EXPORT))
        return items

    def _step_no(self, title: str) -> str:
        """按当前是否有模糊匹配，算出某一步的编号。"""
        for n, t in self._step_items():
            if t == title:
                return n
        return "?"

    def _paint_step_header(self, fuzzy_step: bool):
        """条件表里「④ 匹配」「⑤ 设置精度」用浅红底 + 红字加粗画（QSS 会盖掉字色，只能自绘）。"""
        hot = {3: (f"④ {HDR_MATCH}", STEP_RED)}
        if fuzzy_step:
            hot[7] = (f"⑤ {HDR_PREC}", STEP_RED)
        hdr = self.cond_table.horizontalHeader()
        if isinstance(hdr, CondHeader):
            hdr.set_hot(hot)

    def _update_steps(self):
        tables = self.current_tables()
        has_files = bool(self.files)
        has_tables = len(tables) >= 2
        has_cond = self.cond_table.rowCount() > 0
        has_res = self.merged_df is not None
        fuzzy = self._has_fuzzy()

        items = self._step_items()
        self.step_bar.set_items(items)

        # 「自动合并」「导出结果」是真正的步骤，按钮上直接带编号
        n_merge, n_export = self._step_no(STEP_MERGE), self._step_no(STEP_EXPORT)
        self.act_merge.setText(f"{n_merge}　{STEP_MERGE}")
        self.act_merge.setToolTip(f"步骤 {n_merge}：按已配好的条件把所有勾选的表一次合并（F5）")
        self.act_export.setText(f"{n_export}　{STEP_EXPORT}")
        self.act_export.setToolTip(
            f"步骤 {n_export}：先选要导出的列，再保存为 Excel / CSV（Ctrl+S）")

        # 条件表头同步编号：「④匹配」固定标红，「⑤设置精度」仅在模糊匹配时出现并标红
        hh = self.cond_table.horizontalHeaderItem(3)
        if hh is not None:
            hh.setText(f"④ {HDR_MATCH}")
            hh.setToolTip("步骤 ④：选择精确匹配或模糊匹配")
        hp = self.cond_table.horizontalHeaderItem(7)
        if hp is not None:
            hp.setText(f"⑤ {HDR_PREC}" if fuzzy else HDR_PREC)
            hp.setToolTip(PRECISION_TIP if fuzzy else "仅「模糊匹配」时可用（步骤 ⑤）")
        self._paint_step_header(fuzzy)

        # 精度下拉只在模糊匹配时可改；精确匹配时保持可点，点了提示「精确匹配无需设置」
        for r in range(self.cond_table.rowCount()):
            m, p = self.cond_table.cellWidget(r, 3), self.cond_table.cellWidget(r, 7)
            if m is not None and p is not None:
                p.setEnabled(True)
                p.set_locked(m.currentText() != "模糊匹配", PREC_LOCK_TIP)

        n_step = len(items)
        i_merge, i_export = n_step - 2, n_step - 1
        states = ["todo"] * n_step
        if has_res:
            for i in range(n_step):
                states[i] = "done"
            states[i_export] = "active"
            if getattr(self, "_exported", False):
                states[i_export] = "done"
        else:
            states[0] = "done" if has_files else "active"
            if has_files:
                states[1] = "done" if has_tables else "active"
            if has_tables:
                states[2] = "done" if has_cond else "active"
            if has_cond:
                states[3] = "done"
                if fuzzy:
                    states[4] = "done"
                states[i_merge] = "active"
        self.step_bar.set_states(states)

    # ------------------------------------------------------------ 文件
    def _is_new(self, path: str) -> bool:
        key = os.path.normcase(os.path.abspath(path))
        return all(os.path.normcase(os.path.abspath(f["path"])) != key for f in self.files)

    def add_files(self):
        paths, _ = QFileDialog.getOpenFileNames(
            self, "选择 Excel 文件", "",
            "表格文件 (*.xlsx *.xlsm *.xls *.xlsb *.csv *.htm *.html *.xml);;所有文件 (*.*)")
        if not paths:
            return
        self._load_files_async(paths, "正在读取文件…")

    def import_folder(self):
        """导入整个文件夹：递归找出所有表格，读取其中全部 Sheet。"""
        d = QFileDialog.getExistingDirectory(self, "选择文件夹（子文件夹一起导入）")
        if not d:
            return
        paths = excel_io.iter_table_files(d)
        if not paths:
            QMessageBox.information(self, "没有找到表格",
                                    "这个文件夹里没有可导入的表格文件。\n"
                                    "支持：xlsx / xlsm / xls / xlsb / csv / html / xml")
            return
        fresh = [p for p in paths if self._is_new(p)]
        skipped = len(paths) - len(fresh)
        if not fresh:
            QMessageBox.information(self, "已全部导入过",
                                    f"文件夹里的 {len(paths)} 个表格都已经在列表里了。")
            return

        msg = f"在「{os.path.basename(d) or d}」中找到 {len(fresh)} 个表格文件，全部导入？"
        if skipped:
            msg += f"\n（另有 {skipped} 个已在列表中，将自动跳过）"
        if len(fresh) > 40:
            msg += "\n\n文件较多，读取需要一点时间，过程中可以看下方进度。"
        ret = QMessageBox.question(self, "导入文件夹", msg,
                                   QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes)
        if ret != QMessageBox.Yes:
            return
        self._load_files_async(fresh, f"正在导入文件夹（{len(fresh)} 个文件）…")

    def _uniq_name(self, path: str, used: set[str]) -> str:
        base = os.path.basename(path)
        if base not in used:
            used.add(base)
            return base
        parent = os.path.basename(os.path.dirname(path)) or "根目录"
        cand = f"{parent}/{base}"
        n = 2
        while cand in used:
            cand = f"{parent}/{base} ({n})"
            n += 1
        used.add(cand)
        return cand

    def _load_files_async(self, paths: list[str], label: str):
        paths = [p for p in paths if self._is_new(p)]
        if not paths:
            self.lbl_status.setText("文件已在列表中，无需重复导入")
            return
        used = {f["name"] for f in self.files}
        total = len(paths)

        def task(pcb, pct):
            loaded, errs = [], []
            for i, p in enumerate(paths, 1):
                pcb(f"正在读取 {i}/{total}：{os.path.basename(p)}")
                pct(i - 1, total)
                try:
                    sheets = excel_io.load_workbook(p)
                except Exception as e:
                    errs.append(f"{os.path.basename(p)}：{e}")
                    continue
                loaded.append({"path": p, "name": self._uniq_name(p, used),
                               "sheets": sheets})
            return loaded, errs

        def done(res):
            loaded, errs = res
            self.files.extend(loaded)
            self.refresh_tree()
            self.lbl_status.setText(f"已导入 {len(loaded)} 个文件"
                                    + (f"，{len(errs)} 个失败" if errs else ""))
            if errs:
                QMessageBox.warning(self, "部分文件读取失败",
                                    "\n".join(errs)[:3000])

        self._run(task, done, label)

    def remove_selected(self):
        idx = self.tree.currentItem()
        if idx is None:
            self.lbl_status.setText("请先在文件树里选中一个文件")
            return
        top = idx if idx.parent() is None else idx.parent()
        row = self.tree.indexOfTopLevelItem(top)
        if 0 <= row < len(self.files):
            name = self.files[row]["name"]
            self.files.pop(row)
            self.refresh_tree()
            self.lbl_status.setText(f"已移除「{name}」")

    def rescan(self):
        if not self.files:
            self.lbl_status.setText("还没有可重新扫描的文件")
            return
        for f in self.files:
            try:
                f["sheets"] = excel_io.load_workbook(f["path"])
            except Exception:
                pass
        self.refresh_tree()
        self.lbl_status.setText("已重新扫描全部文件")

    # ------------------------------------------------------------ 清空
    def clear_all(self):
        """一键回到刚打开的状态：表、条件、结果全清（磁盘文件不动）。"""
        n_files = len(self.files)
        n_cond = self.cond_table.rowCount()
        has_result = self.merged_df is not None
        if not (n_files or n_cond or has_result):
            self.lbl_status.setText("当前已是空的，无需清空")
            return

        parts = []
        if n_files:
            parts.append(f"{n_files} 个文件")
        if n_cond:
            parts.append(f"{n_cond} 条关联条件")
        if has_result:
            parts.append("合并结果")
        ret = QMessageBox.question(
            self, "清空全部",
            "将清空：\n  · " + "\n  · ".join(parts) +
            "\n\n只清界面里的数据，磁盘上的原始文件不会被删除或改动。",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if ret != QMessageBox.Yes:
            return
        self._reset_state()
        self.lbl_status.setText("已清空，可以重新添加文件")

    def _reset_state(self):
        self.files = []
        self.merged_df = None
        self.col_map = {}
        self._exported = False
        self._cond_rows.clear()
        self.cond_table.setRowCount(0)
        self.tree.blockSignals(True)
        self.tree.clear()
        self.tree.blockSignals(False)
        self.model.set_df(pd.DataFrame())
        self.ed_filter.clear()
        self.ed_ignore.clear()
        self.act_export.setEnabled(False)
        self.progress.setVisible(False)
        self.progress.setRange(0, 100)
        self.lbl_stat.setText("还没有结果")
        if self._full is not None:
            self._full.close()
        self._update_cond_hint()
        self._update_steps()

    def refresh_tree(self):
        self.tree.blockSignals(True)
        self.tree.clear()
        for f in self.files:
            top = QTreeWidgetItem([f["name"], ""])
            top.setData(0, Qt.UserRole, f["path"])   # 悬停显示完整路径
            top.setFlags(top.flags() | Qt.ItemIsUserCheckable)
            top.setCheckState(0, Qt.Checked)
            self.tree.addTopLevelItem(top)
            for name, df, err in f["sheets"]:
                if err:
                    ch = QTreeWidgetItem([name, "读取失败"])
                    ch.setForeground(1, QColor("#C0392B"))
                elif df is None or df.empty:
                    ch = QTreeWidgetItem([name, "空表"])
                    ch.setForeground(1, QColor("#9AA7B8"))
                else:
                    ch = QTreeWidgetItem([name, f"{len(df)} 行 × {df.shape[1]} 列"])
                ch.setData(0, Qt.UserRole, f"{f['path']} / {name}")
                ch.setFlags(ch.flags() | Qt.ItemIsUserCheckable)
                ch.setCheckState(0, Qt.Checked if (df is not None and not df.empty) else Qt.Unchecked)
                top.addChild(ch)
            # 文件很多时先折叠，避免逐个展开拖慢界面
            top.setExpanded(len(self.files) <= 12)
        self.tree.blockSignals(False)
        self._on_tree_changed()

    def _on_tree_changed(self, item=None, col=0):
        # 勾选 / 取消「文件」这一层时，连带它的所有 Sheet
        if item is not None and item.parent() is None and item.childCount():
            st = item.checkState(0)
            self.tree.blockSignals(True)
            for i in range(item.childCount()):
                ch = item.child(i)
                if ch.flags() & Qt.ItemIsUserCheckable:
                    ch.setCheckState(0, st)
            self.tree.blockSignals(False)
        self.rebuild_conditions_keep()

    def _stem_unique(self, stem: str) -> bool:
        """同名不同扩展名（a.xlsx / a.csv）时，短名会撞车，退回带扩展名的全名。"""
        n = sum(1 for f in self.files
                if os.path.splitext(f["name"])[0] == stem)
        return n <= 1

    def current_tables(self) -> list[dict]:
        tables = []
        self.tree.blockSignals(True)     # 读状态时避免触发 itemChanged
        try:
            for fi, f in enumerate(self.files):
                top = self.tree.topLevelItem(fi)
                if top is None:
                    continue
                for si, (name, df, err) in enumerate(f["sheets"]):
                    if df is None or df.empty:
                        continue
                    child = top.child(si)
                    if child is None or child.checkState(0) != Qt.Checked:
                        continue
                    # 条件下拉里用短名：去扩展名，单 Sheet 文件不再拼「/ Sheet1」
                    stem = os.path.splitext(f["name"])[0]
                    head = stem if self._stem_unique(stem) else f["name"]
                    if len(f["sheets"]) <= 1:
                        label = head
                    elif len(self.files) == 1:
                        label = name
                    else:
                        label = f"{head} / {name}"
                    tables.append({"name": label, "df": df})
        finally:
            self.tree.blockSignals(False)
        return tables

    # ------------------------------------------------------------ 条件
    def _combo(self, items, current=None):
        c = ElideComboBox()
        c.addItems(items)
        if NONE_TXT in items:
            c.setItemData(items.index(NONE_TXT), "留空表示不使用第二列（可选）", Qt.ToolTipRole)
        if current and current in items:
            c.setCurrentText(current)
        return c

    def add_condition(self, cond: Condition | None = None, rebuild=False):
        tables = self.current_tables()
        if len(tables) < 2:
            QMessageBox.information(self, "提示", "请先勾选至少 2 张表。")
            return
        names = [t["name"] for t in tables]
        r = self.cond_table.rowCount()
        self.cond_table.insertRow(r)

        ta = self._combo(names, names[cond.left_table] if cond else names[0])
        tb = self._combo(names, names[cond.right_table] if cond else names[min(1, len(names) - 1)])

        def col_combo(ti, cur=None, allow_none=False):
            items = ([NONE_TXT] if allow_none else []) + [str(c) for c in tables[ti]["df"].columns]
            return self._combo(items, cur)

        ca1 = col_combo(cond.left_table if cond else 0,
                        cond.left_cols[0] if cond and cond.left_cols else None)
        ca2 = col_combo(cond.left_table if cond else 0,
                        cond.left_cols[1] if cond and len(cond.left_cols) > 1 else None, True)
        cb1 = col_combo(cond.right_table if cond else min(1, len(names) - 1),
                        cond.right_cols[0] if cond and cond.right_cols else None)
        cb2 = col_combo(cond.right_table if cond else min(1, len(names) - 1),
                        cond.right_cols[1] if cond and len(cond.right_cols) > 1 else None, True)

        cm = self._combo(["精确匹配", "模糊匹配"],
                         "模糊匹配" if cond and cond.match == "fuzzy" else "精确匹配")
        pc = self._combo(PRECISION_ITEMS)
        if cond and cond.min_run and cond.min_run >= 2:
            pc.setCurrentIndex(max(0, min(9, int(cond.min_run) - 2)))
        else:
            pc.setCurrentIndex(DEFAULT_PRECISION_LEVEL - 1)
        pc.setToolTip(PRECISION_TIP)
        pc.setStyleSheet("QComboBox { font-size: 12px; padding: 3px 5px; }")
        pc.setEnabled(cm.currentText() == "模糊匹配")
        # 切换匹配方式会改变步骤条（精度步骤出现/消失），统一交给 _update_steps 处理
        cm.currentTextChanged.connect(lambda _t: self._update_steps())

        ta.currentIndexChanged.connect(lambda _i, r=r: self._on_table_pick(r, "a"))
        tb.currentIndexChanged.connect(lambda _i, r=r: self._on_table_pick(r, "b"))

        del_btn = QPushButton("×")
        del_btn.setProperty("class", "ghost")
        del_btn.setFixedWidth(34)
        del_btn.setStyleSheet("QPushButton { font-size: 16px; padding: 0px; }")
        del_btn.setToolTip("删除该条件")
        del_btn.clicked.connect(lambda _c=False, b=del_btn: self._del_row_of(b))

        for col, w in enumerate((ta, ca1, ca2, cm, tb, cb1, cb2, pc, del_btn)):
            self.cond_table.setCellWidget(r, col, w)
        self._cond_rows.append({"row": r})
        if rebuild:
            return
        self._update_cond_hint()

    def _del_row_of(self, btn):
        for r in range(self.cond_table.rowCount()):
            if self.cond_table.cellWidget(r, 8) is btn:
                self.cond_table.removeRow(r)
                break
        self._update_cond_hint()

    def remove_last_condition(self):
        if self.cond_table.rowCount():
            self.cond_table.removeRow(self.cond_table.rowCount() - 1)
            self._update_cond_hint()

    def _on_table_pick(self, r, which):
        """切换表后，只重建这一侧的列下拉（另一侧不动，避免闪烁）。"""
        tables = self.current_tables()
        names = [t["name"] for t in tables]
        col_table = 0 if which == "a" else 4
        cols = (1, 2) if which == "a" else (5, 6)
        combo = self.cond_table.cellWidget(r, col_table)
        if combo is None or not tables:
            return
        ti = names.index(combo.currentText()) if combo.currentText() in names else 0
        old = []
        for c in cols:
            w = self.cond_table.cellWidget(r, c)
            old.append(w.currentText() if w is not None else None)
        for k, c in enumerate(cols):
            items = ([NONE_TXT] if k == 1 else []) + [str(x) for x in tables[ti]["df"].columns]
            cur = old[k] if k < len(old) and old[k] in items else None
            self.cond_table.setCellWidget(r, c, self._combo(items, cur))

    def rebuild_conditions_keep(self):
        """表集合变化后，尽量保留已配好的条件。"""
        old = self.get_conditions(silent=True)
        self.cond_table.setRowCount(0)
        self._cond_rows.clear()
        tables = self.current_tables()
        names = [t["name"] for t in tables]
        if old and len(tables) >= 2:
            for c in old:
                try:
                    if tables[c.left_table]["name"] in names and tables[c.right_table]["name"] in names:
                        self.add_condition(c)
                except Exception:
                    continue
        self._update_cond_hint()

    def get_conditions(self, silent=False) -> list[Condition]:
        tables = self.current_tables()
        names = [t["name"] for t in tables]
        out: list[Condition] = []
        for r in range(self.cond_table.rowCount()):
            w = [self.cond_table.cellWidget(r, c) for c in range(8)]
            if not all(w[:7]):
                continue
            try:
                la = names.index(w[0].currentText())
                lb = names.index(w[4].currentText())
            except ValueError:
                continue
            ca = [w[1].currentText()]
            if w[2] and w[2].currentText() != NONE_TXT:
                ca.append(w[2].currentText())
            cb = [w[5].currentText()]
            if w[6] and w[6].currentText() != NONE_TXT:
                cb.append(w[6].currentText())
            if ca[0] == NONE_TXT or cb[0] == NONE_TXT:
                continue
            out.append(Condition(la, ca, lb, cb,
                                 "fuzzy" if w[3].currentText() == "模糊匹配" else "exact",
                                 "all", 0.85, w[7].currentIndex() + 2))
        return out

    def _update_cond_hint(self):
        n = self.cond_table.rowCount()
        tables = self.current_tables()
        self.lbl_cond.setText(f"{n} 条条件 · {len(tables)} 张表"
                              if n else ("尚未配置条件" if len(tables) < 2 else
                                         "点「添加条件」或「自动配条件」"))
        self._update_steps()

    def auto_cond(self):
        tables = self.current_tables()
        if len(tables) < 2:
            QMessageBox.information(self, "提示", "请先勾选至少 2 张表。")
            return
        conds = suggest_conditions(tables, self.norm_opts())
        self.cond_table.setRowCount(0)
        self._cond_rows.clear()
        for c in conds:
            self.add_condition(c)
        self._update_cond_hint()
        if not conds:
            QMessageBox.information(self, "提示", "没找到取值重合度足够的字段，请手工添加条件。")
        elif len(conds) < len(tables) - 1:
            QMessageBox.warning(self, "部分表未连上",
                                f"已为 {len(conds) + 1} 张表自动配好条件，"
                                f"还有 {len(tables) - 1 - len(conds)} 张表没找到可用字段，\n"
                                "请手工为它们添加条件，否则这些表不会参与合并。")
        else:
            self.lbl_status.setText(f"已自动配置 {len(conds)} 条条件")

    def norm_opts(self) -> dict:
        raw = self.ed_ignore.text() if hasattr(self, "ed_ignore") else ""
        ignores = [w.strip() for w in re.split(r"[,，;；、\s]+", raw) if w.strip()]
        return {"lower": self.chk_lower.isChecked(),
                "space": self.chk_space.isChecked(),
                "nfkc": self.chk_nfkc.isChecked(),
                "numeric": self.chk_num.isChecked(),
                "ignores": ignores}

    # ------------------------------------------------------------ 执行
    def _busy(self, on: bool, text=""):
        for a in (self.act_merge, self.act_clear, self.act_auto, self.btn_full):
            a.setEnabled(not on)
        # 没有结果时不该能点导出（失败/清空后尤其明显）
        self.act_export.setEnabled((not on) and self.merged_df is not None)
        self.progress.setVisible(on)
        if on:
            self.progress.setRange(0, 0)
            self.lbl_status.setText(text or "处理中…")
        else:
            self.lbl_status.setText(text or "就绪")

    def _run(self, fn, on_done, hint):
        self._busy(True, hint)
        self._task = Task(fn, self)
        self._task.progress.connect(self.lbl_status.setText)
        self._task.percent.connect(self._on_percent)
        self._task.done.connect(lambda r: (self._busy(False), on_done(r)))
        self._task.failed.connect(self._on_fail)
        self._task.start()

    def _on_percent(self, done, total):
        if total:
            self.progress.setRange(0, total)
            self.progress.setValue(done)

    def _on_fail(self, tb: str):
        self._busy(False, "失败")
        lines = [x.strip() for x in tb.strip().splitlines() if x.strip()]
        msg = lines[-1] if lines else "发生未知错误。"
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Critical)
        box.setWindowTitle("未能完成")
        box.setText(msg)
        box.setInformativeText("可直接按提示调整后重试；需要排查时展开下面的详细信息。")
        box.setDetailedText(tb)
        box.exec_()

    def do_merge(self):
        tables = self.current_tables()
        if len(tables) < 2:
            QMessageBox.information(self, "提示", "请先勾选至少 2 张表。")
            return
        conds = self.get_conditions()
        if not conds:
            QMessageBox.information(self, "提示", "请先配置至少 1 条关联条件（可用「自动配条件」）。")
            return
        mode = "inner" if self.rb_inner.isChecked() else "left"
        dup = "expand" if self.cmb_dup.currentIndex() == 1 else "first"
        opts = self.norm_opts()
        n_merge = self._step_no(STEP_MERGE)

        def task(pcb, pct):
            def prog(msg, d, t):
                pcb(f"第 {n_merge} 步 · 合并中：{msg}")
                pct(d, t)
            return merge_tables(tables, conds, mode=mode, dup=dup, opts=opts,
                                progress=prog)

        self._run(task, self._after_merge, f"第 {n_merge} 步 · 正在合并…")

    def _after_merge(self, res):
        self.merged_df = res.df
        self.col_map = res.col_map
        self._exported = False
        self.model.set_df(res.df)
        self.view.resizeColumnsToContents()
        for i in range(self.view.horizontalHeader().count()):
            if self.view.columnWidth(i) > 320:
                self.view.setColumnWidth(i, 320)
        self._busy(False)
        matched = "；".join(f"{s['name']} {s['matched']}/{s['total']}"
                            for s in res.stats[1:])
        tail = "（按基准表，未匹配留空）" if res.mode == "left" else "（仅共同行）"
        self.lbl_stat.setText(f"{len(res.df)} 行 × {res.df.shape[1]} 列{tail}　|　{matched}")
        self.lbl_status.setText(f"合并完成：{len(res.df)} 行 × {res.df.shape[1]} 列")
        self.act_export.setEnabled(True)
        self._update_steps()
        if self._full is not None and self._full.isVisible():
            self._full.sync(self.ed_filter.text(), self.lbl_stat.text())
        if res.warnings:
            QMessageBox.warning(self, "合并提示", "\n\n".join(dict.fromkeys(res.warnings))[:4000])

    def apply_filter(self):
        if self.merged_df is None:
            return
        kw = self.ed_filter.text().strip()
        if not kw:
            self.model.set_df(self.merged_df)
            self.lbl_status.setText("已恢复显示全部结果")
            return
        df = self.merged_df
        mask = pd.Series(False, index=df.index)
        for c in df.columns:
            mask |= df[c].astype(str).str.contains(kw, case=False, na=False, regex=False)
        self.model.set_df(df[mask])
        self.lbl_status.setText(f"过滤「{kw}」：{int(mask.sum())} / {len(df)} 行")

    def _filter_from_full(self, text: str):
        self.ed_filter.setText(text or "")
        self.apply_filter()

    def show_fullscreen(self):
        if self.merged_df is None:
            QMessageBox.information(self, "提示", "还没有合并结果，请先点「自动合并」。")
            return
        if self._full is None:
            self._full = ResultWindow(self.model, self._filter_from_full, self)
        self._full.sync(self.ed_filter.text(), self.lbl_stat.text())
        self._full.showFullScreen()
        self._full.raise_()
        self._full.activateWindow()

    def do_export(self):
        if self.merged_df is None:
            return
        dlg = ColumnPickDialog(self.merged_df, self.col_map, self)
        if dlg.exec_() != QDialog.Accepted:
            return
        cols = dlg.selected()
        if not cols:
            QMessageBox.information(self, "提示", "没有勾选任何列。")
            return
        path, _ = QFileDialog.getSaveFileName(self, "导出合并结果", "合并结果.xlsx",
                                              "Excel 文件 (*.xlsx);;CSV 文件 (*.csv)")
        if not path:
            return
        if not os.path.splitext(path)[1]:
            path += ".xlsx"
        df = self.merged_df[cols]

        def task(pcb, pct):
            if path.lower().endswith(".csv"):
                return exporter.export_csv(df, path, pct)
            return exporter.export_xlsx(df, path, progress=pct)

        def done(p):
            self._busy(False)
            self._exported = True
            self._update_steps()
            QMessageBox.information(self, "导出成功",
                                    f"已导出 {len(df)} 行 × {len(cols)} 列\n\n{p}")

        n_export = self._step_no(STEP_EXPORT)
        self._run(task, done, f"第 {n_export} 步 · 正在导出…")


def selftest(report_path: str) -> int:
    """不依赖界面的端到端自检：读 → 合并 → 导出 → 读回校验。"""
    import tempfile
    import time

    lines = [f"frozen={getattr(sys, 'frozen', False)}", f"python={sys.version.split()[0]}"]
    ok = True

    def log(msg, good=True):
        nonlocal ok
        ok = ok and good
        lines.append(("OK   " if good else "FAIL ") + msg)

    tmp = Path(tempfile.mkdtemp())
    try:
        pa, pb = tmp / "a.xlsx", tmp / "b.xlsx"
        pd.DataFrame({"客户编号": [f"C{i}" for i in range(200)],
                      "客户名称": [f"临江第{i}贸易有限公司" for i in range(200)],
                      "金额": range(200)}).to_excel(pa, index=False)
        pd.DataFrame({"编号": [f"C{i}" for i in range(60)],
                      "信用等级": ["AAA"] * 60}).to_excel(pb, index=False)
        ta = excel_io.load_workbook(str(pa))[0][1]
        tb = excel_io.load_workbook(str(pb))[0][1]
        log(f"读取 xlsx 正常 ({ta.shape[0]} 行)")

        # 文件夹扫描：子目录、临时文件、非表格文件都要处理好
        sub = tmp / "子目录"
        sub.mkdir()
        pd.DataFrame({"x": [1, 2]}).to_excel(sub / "c.xlsx", index=False)
        (tmp / "~$a.xlsx").write_bytes(b"lock")
        (tmp / "说明.txt").write_text("ignore", encoding="utf-8")
        found = excel_io.iter_table_files(str(tmp))
        names = sorted(os.path.basename(p) for p in found)
        log(f"文件夹扫描到 {len(found)} 个表格 {names}",
            names == ["a.xlsx", "b.xlsx", "c.xlsx"])

        tables = [{"name": "主表", "df": ta}, {"name": "从表", "df": tb}]
        t0 = time.perf_counter()
        res = merge_tables(tables, [Condition(0, ["客户编号"], 1, ["编号"])],
                           mode="left", opts={"lower": True, "space": True,
                                              "nfkc": True, "numeric": True})
        log(f"左连接保持基准表行数 {len(res.df)}/{len(ta)}", len(res.df) == len(ta))
        log("关联表列已保留", "信用等级" in res.df.columns)
        log(f"匹配 {int(res.df['信用等级'].notna().sum())} 行", int(res.df["信用等级"].notna().sum()) == 60)

        res2 = merge_tables(tables, [Condition(0, ["客户编号"], 1, ["编号"])],
                            mode="inner", opts={"lower": True, "space": True,
                                                "nfkc": True, "numeric": True})
        log(f"仅共同行 {len(res2.df)} 行", len(res2.df) == 60)

        # 100 张表
        big = [{"name": f"t{i}", "df": pd.DataFrame({"id": [f"K{j}" for j in range(2000)],
                                                     f"v{i}": range(2000)})}
               for i in range(100)]
        cd = [Condition(i, ["id"], i + 1, ["id"]) for i in range(99)]
        r100 = merge_tables(big, cd, opts={"lower": True, "space": True,
                                           "nfkc": True, "numeric": True})
        log(f"100 表合并 {r100.df.shape}", r100.df.shape == (2000, 101))

        # 精度设置：连续 N 字相同（N=6 档）
        fa = pd.DataFrame({"系统名称": ["华信通信华南省分公司业务数字化平台系统",
                                    "远通通信东江分公司计费系统对接"]})
        fb = pd.DataFrame({"业务系统名称": ["业务数字化平台", "计费系统对接"], "值": [1, 2]})
        rf = merge_tables([{"name": "A", "df": fa}, {"name": "B", "df": fb}],
                          [Condition(0, ["系统名称"], 1, ["业务系统名称"], "fuzzy", "all", 0.85, 6)],
                          opts={"lower": True, "space": True, "nfkc": True, "numeric": True})
        got = int(rf.df["值"].notna().sum())
        log(f"精度连续 6 字命中 {got}/2 行", got == 2)
        rf2 = merge_tables([{"name": "A", "df": fa}, {"name": "B", "df": fb}],
                           [Condition(0, ["系统名称"], 1, ["业务系统名称"], "fuzzy", "all", 0.85, 8)],
                           opts={"lower": True, "space": True, "nfkc": True, "numeric": True})
        log(f"精度连续 8 字全部不命中（{int(rf2.df['值'].notna().sum())} 行）",
            int(rf2.df["值"].notna().sum()) == 0)

        # 共同前缀不算：同公司名、不同业务名不得互配
        fc = pd.DataFrame({"系统名称": ["华信通信华南省分公司业务数字化平台系统"]})
        fd = pd.DataFrame({"业务系统名称": ["华信通信华南省分公司归档文件系统",
                                       "业务数字化平台"],
                           "值": ["错配", "正确"]})
        rp = merge_tables([{"name": "C", "df": fc}, {"name": "D", "df": fd}],
                          [Condition(0, ["系统名称"], 1, ["业务系统名称"], "fuzzy", "all", 0.85, 6)],
                          opts={"lower": True, "space": True, "nfkc": True, "numeric": True})
        pick = rp.df["值"].iloc[0]
        log(f"共同前缀不参与匹配（取到「{pick}」）", pick == "正确")

        # 地址在尾部 + 括号注释
        fe = pd.DataFrame({"名称": ["业务数字化平台系统（云岭省临江市青松区）"]})
        ff = pd.DataFrame({"名称": ["归档文件系统（云岭省临江市青松区）"]})
        ra = merge_tables([{"name": "E", "df": fe}, {"name": "F", "df": ff}],
                          [Condition(0, ["名称"], 1, ["名称"], "fuzzy", "all", 0.85, 6)],
                          opts={"lower": True, "space": True, "nfkc": True,
                                "numeric": True})
        log("尾部地址不参与匹配", pd.isna(ra.df["名称_y"].iloc[0])
            if "名称_y" in ra.df.columns else True)

        # 忽略词
        fg = pd.DataFrame({"系统名称": ["归档文件系统云岭省临江市青松区"]})
        fh = pd.DataFrame({"业务名称": ["云岭省临江市青松区归档文件系统"],
                           "值": ["hit"]})
        ro = merge_tables([{"name": "G", "df": fg}, {"name": "H", "df": fh}],
                          [Condition(0, ["系统名称"], 1, ["业务名称"], "fuzzy", "all", 0.85, 6)],
                          opts={"lower": True, "space": True, "nfkc": True,
                                "numeric": True,
                                "ignores": ["云岭省临江市青松区"]})
        log(f"忽略词后地址位置不同也能配上（{int(ro.df['值'].notna().sum())} 行）",
            int(ro.df["值"].notna().sum()) == 1)

        out = tmp / "out.xlsx"
        exporter.export_xlsx(res.df, str(out))
        back = pd.read_excel(out)
        log(f"导出并读回 {back.shape}", back.shape == res.df.shape)
        log(f"总耗时 {time.perf_counter() - t0:.1f}s")
    except Exception:
        lines.append("EXCEPTION\n" + traceback.format_exc(limit=8))
        ok = False

    # 界面离屏渲染冒烟：能画出来才说明 QSS / 自绘下拉箭头 / 步骤条没问题
    try:
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        app = QApplication.instance() or QApplication([])
        win = MainWindow()
        win.resize(1280, 820)
        win.show()
        app.processEvents()
        n_chips = len(win.step_bar._chips)
        titles = [c.text() for c in win.step_bar._chips]
        log(f"界面渲染冒烟（步骤 {n_chips} 个：{' / '.join(titles)}）",
            n_chips == 6 and titles[-2].endswith(STEP_MERGE)
            and titles[-1].endswith(STEP_EXPORT))
        log(f"模块顺序（{' / '.join(b.text() for b in win.module_bar._btns)}）",
            [b.text() for b in win.module_bar._btns] == PAGE_LABELS)

        # 单表处置：切模块 → 载入 → 求和 → 排序 → 检索 → 替换 → 透视
        win.module_bar.set_current(PAGE_SINGLE)
        sp = win.single_page
        sp.set_frame(pd.DataFrame({"客户名称": ["华东甲公司", "华南乙公司", "华东丙公司"],
                                   "金额": [10, 22, 31],
                                   "数量": [1, 2, 3]}), "自检表")
        sp.cmb_op.setCurrentText("求和")
        sp.rb_all.setChecked(True)
        sp.do_calc()
        got = [sp.tbl_result.item(i, 2).text() for i in range(sp.tbl_result.rowCount())]
        log(f"单表列运算（全表求和：{got}）", got == ["63", "6"])
        # 排序：整表按金额从大到小重排，行内其它列跟着走
        sp.rb_sel.setChecked(True)
        sp._check_all(sp.list_cols, False)
        for i in range(sp.list_cols.count()):
            if sp.list_cols.item(i).text() == "金额":
                sp.list_cols.item(i).setCheckState(Qt.Checked)
        sp.cmb_op.setCurrentText("排序（降序）")
        sp.do_calc()
        log(f"整表排序（首行金额 {sp.work_df['金额'].iloc[0]}，"
            f"客户 {sp.work_df['客户名称'].iloc[0]}）",
            sp.work_df["金额"].tolist() == [31, 22, 10]
            and sp.work_df["客户名称"].iloc[0] == "华东丙公司"
            and sp.work_df["数量"].tolist() == [3, 2, 1])
        sp.ed_search.setText("华东")
        sp.do_search()
        log(f"单表检索标黄（{len(sp._matches)} 处）", len(sp._matches) == 2
            and sp.lbl_match.text().startswith("2 处"))
        sp.jump(1)
        log("下一处跳转", sp._match_i == 1)
        sp.ed_find.setText("华东")
        sp.ed_repl.setText("华东区")
        sp.do_replace()
        log(f"全局替换（{sp.work_df['客户名称'].iloc[0]}）",
            sp.work_df["客户名称"].iloc[0] == "华东区丙公司")
        piv, _ = sp._make_pivot()
        log(f"透视表（{piv.shape}）", len(piv) == 3)

        # 多表纵向合并：三张表按顺序摞起来 → 序号跨表连续 → 起点可改
        win.module_bar.set_current(PAGE_APPEND)
        app.processEvents()
        ap = win.append_page
        ap.load_frames([
            ("A表", pd.DataFrame({"客户": ["a1", "a2"], "金额": [1, 2]})),
            ("B表", pd.DataFrame({"客户": ["b1"], "金额": [3]})),
            ("C表", pd.DataFrame({"客户": ["c1", "c2"], "金额": [4, 5]})),
        ])
        app.processEvents()
        log(f"追加合并（{len(ap.result)} 行，序号 "
            f"{ap.result['序号'].iloc[0]}~{ap.result['序号'].iloc[-1]}，步骤 "
            f"{len(ap.steps._chips)} 个）",
            len(win.module_bar._btns) == 3 and len(ap.result) == 5
            and ap.result["序号"].tolist() == [1, 2, 3, 4, 5]
            and len(ap.steps._chips) == 5)
        log(f"追加区间按顺序衔接（{ap.lbl_ranges.text()}）",
            ap.lbl_ranges.text() == "序号区间：表1 1–2 · 表2 3 · 表3 4–5")
        ap.sp_start.setValue(101)
        log(f"追加序号起点可设置（{ap.result['序号'].iloc[0]} 起）",
            ap.result["序号"].iloc[0] == 101)
        ap.sp_start.setValue(1)

        win.module_bar.set_current(PAGE_MERGE)
        app.processEvents()
        log("模块切换往返正常", win.stack.currentIndex() == PAGE_MERGE
            and sp.model.rowCount() == 3)
        win.close()
    except Exception:
        lines.append("UI EXCEPTION\n" + traceback.format_exc(limit=8))
        ok = False

    lines.append("RESULT=" + ("PASS" if ok else "FAIL"))
    Path(report_path).write_text("\n".join(lines), encoding="utf-8")
    return 0 if ok else 1


def main():
    if "--selftest" in sys.argv:
        i = sys.argv.index("--selftest")
        rp = sys.argv[i + 1] if len(sys.argv) > i + 1 else "selftest.txt"
        sys.exit(selftest(rp))
    if hasattr(Qt, "AA_EnableHighDpiScaling"):
        QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    if hasattr(Qt, "AA_UseHighDpiPixmaps"):
        QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    app = QApplication(sys.argv)
    ico = app_icon()
    if not ico.isNull():
        app.setWindowIcon(ico)
    w = MainWindow()
    w.showMaximized()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
