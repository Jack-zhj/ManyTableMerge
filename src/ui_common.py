"""两个以上模块共用的界面小件（避免 ui_main 与各模块互相 import）。"""
from __future__ import annotations

from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import QHBoxLayout, QLabel, QWidget

# 步骤条基类不带具体步骤，交给各页面传 items


class StepBar(QWidget):
    """顶部步骤条：带彩色背景的序号 chip + 标题，状态 done / active / todo。

    item 形如 [("1", "导入表格"), ...]；set_items 会整体重建（序号可动态顺延）。
    """

    def __init__(self, items=None, parent=None):
        super().__init__(parent)
        self.setObjectName("stepBar")
        self._lay = QHBoxLayout(self)
        self._lay.setContentsMargins(2, 0, 2, 0)
        self._lay.setSpacing(7)
        self._chips: list[QLabel] = []
        self._items: list[tuple[str, str]] = []
        self.set_items(items or [])

    def set_items(self, items):
        items = [(str(n), t) for n, t in items]
        if items == self._items and self._chips:
            return
        self._items = items
        self._chips = []
        while self._lay.count():
            it = self._lay.takeAt(0)
            w = it.widget()
            if w is not None:
                w.setParent(None)
                w.deleteLater()
        for i, (num, title) in enumerate(items):
            if i:
                arrow = QLabel("→")
                arrow.setObjectName("stepArrow")
                self._lay.addWidget(arrow)
            chip = QLabel(f"{num}　{title}")
            chip.setObjectName("stepChip")
            chip.setProperty("state", "todo")
            chip.setAlignment(Qt.AlignCenter)
            self._chips.append(chip)
            self._lay.addWidget(chip)
        self._lay.addStretch(1)

    def items(self):
        return list(self._items)

    def set_states(self, states: list[str]):
        for chip, st in zip(self._chips, states):
            if chip.property("state") == st:
                continue
            chip.setProperty("state", st)
            chip.style().unpolish(chip)
            chip.style().polish(chip)
            chip.update()

    def states(self) -> list[str]:
        return [c.property("state") for c in self._chips]
