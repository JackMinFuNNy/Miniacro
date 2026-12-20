"""Check actual Qt button painting with pointer transitions."""
import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from PySide6.QtCore import QPoint
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QPushButton, QVBoxLayout, QWidget

import Miniacro as m


@pytest.mark.parametrize("dark", [False, True])
def test_button_hover(dark):
    app = QApplication.instance() or QApplication([])
    m.apply_theme(app, dark)
    panel = QWidget()
    layout = QVBoxLayout(panel)
    layout.setContentsMargins(30, 30, 30, 30)
    for name in ("normal", "primary", "danger", "checked", "color", "disabled"):
        button = QPushButton(name)
        button.setObjectName(name)
        if name == "color":
            m.color_swatch(button, m.QColor("#ef3344"))
        if name == "checked":
            button.setCheckable(True)
            button.setChecked(True)
        button.setEnabled(name != "disabled")
        layout.addWidget(button)
    panel.show()
    app.processEvents()
    try:
        for button in panel.findChildren(QPushButton):
            def sample(point):
                QTest.mouseMove(panel, point)
                app.processEvents()
                return button.grab().toImage()
            idle = sample(QPoint(5, 5))
            hovered = sample(button.geometry().center())
            assert (idle != hovered) == button.isEnabled(), button.objectName()
            assert idle == sample(QPoint(5, 5))
    finally:
        panel.close()
        m.apply_theme(app, False)
