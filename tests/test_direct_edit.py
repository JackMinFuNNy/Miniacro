import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pymupdf as fitz
import pytest
from PySide6.QtCore import QPointF, Qt, QTimer
from PySide6.QtTest import QTest

import Miniacro as m


def test_reflow_preserves_layer_and_neighbors():
    with fitz.open() as pdf:
        page = pdf.new_page(width=250, height=230)
        page.insert_text((15, 35), "Original", fontsize=12)
        page.insert_text((15, 95), "Keep")
        m.draw_pdf_shape(page, "rect", fitz.Point(10, 110), fitz.Point(140, 200), (1, 0, 0), 2, .5)
        value = "New line with multiple words beyond the margin of the old text"
        m.reflow_text(page, fitz.Point(20, 30), value)
        with fitz.open(stream=pdf.tobytes(garbage=3), filetype="pdf") as restored:
            p = restored[0]
            text = p.get_text()
            assert "Keep" in text and "Original" not in text
            assert value in " ".join(text.split()) and text.count("\n") >= 3
            assert len(list(m.shape_records(p))) == 1
            assert p.get_drawings()[0]["stroke_opacity"] == pytest.approx(.5)


def test_reflow_rejects_overflow():
    with fitz.open() as pdf:
        p = pdf.new_page()
        p.insert_text((20, 40), "Original")
        p.draw_rect((12, 20, 98, 46))
        with pytest.raises(ValueError):
            m.reflow_text(p, fitz.Point(22, 38), "Word " * 12)
        assert p.get_text().strip() == "Original"


@pytest.mark.parametrize("dark", [False, True])
def test_drag_resize_and_inline(tmp_path, dark):
    app = m.QApplication.instance() or m.QApplication([])
    m.apply_theme(app, dark)
    path = tmp_path / "edit.pdf"
    with fitz.open() as pdf:
        p = pdf.new_page()
        p.insert_text((20, 40), "Original")
        m.draw_pdf_shape(p, "rect", fitz.Point(50, 90), fitz.Point(150, 170), (0, 0, 1), 2)
        pdf.save(path)
    e = m.EditorTab()
    e.resize(1280, 800)
    e.show()
    e.open_pdf(path)
    app.processEvents()
    v = e.view.viewport()

    def drag(x, y, dx, dy):
        a = e.view.mapFromScene(QPointF(x, y)*e.zoom)
        b = e.view.mapFromScene(QPointF(x+dx, y+dy)*e.zoom)
        QTest.mousePress(v, Qt.LeftButton, pos=a)
        QTest.mouseMove(v, b)
        QTest.mouseRelease(v, Qt.LeftButton, pos=b)
        app.processEvents()

    drag(100, 90, 20, 10)
    assert e.selected_shape[2] == pytest.approx([70, 100], abs=1)
    drag(170, 100, 20, -10)
    assert e.selected_shape[2] == pytest.approx([70, 90], abs=1)
    assert e.selected_shape[3] == pytest.approx([190, 180], abs=1)
    e.stroke_alpha.setValue(60)
    e.finish_stroke()
    assert e.selected_shape[-1] == pytest.approx(.6)
    e.clear_shape()

    def edit():
        popup = app.activeModalWidget()
        if popup:
            popup.findChild(m.QTextEdit).setPlainText("Updated text")
            QTimer.singleShot(500, lambda: QTest.keyClick(popup, Qt.Key_Return, Qt.ControlModifier))

    def stop():
        if app.activeModalWidget():
            app.activeModalWidget().reject()

    timeout = QTimer(e)
    timeout.setSingleShot(True)
    timeout.timeout.connect(stop)
    timeout.start(3000)
    QTimer.singleShot(30, edit)
    e.replace_text(QPointF(26, 37)*e.zoom)
    timeout.stop()
    assert "Updated text" in e.doc[0].get_text()
    e.do_undo()
    assert "Original" in e.doc[0].get_text()
    e.doc.close()
    e.doc = None
    e.close()


def test_paragraph_wrap_from_second_line():
    with fitz.open() as pdf:
        p = pdf.new_page()
        p.insert_text((40, 60), "One two three four\nFive six seven eight", fontsize=12)
        value = "One two three four five six seven eight nine ten"
        m.reflow_text(p, fitz.Point(45, 74), value)
        assert " ".join(p.get_text().split()) == value
        assert len(p.get_text().splitlines()) == 3


def test_conversion_diagnostics():
    assert "места" in m.conversion_error(OSError(28, "disk full"))
    assert "missing.docx" in m.conversion_error(FileNotFoundError(2, "missing", "missing.docx"))
    denied = RuntimeError("Word")
    denied.hresult = -2147024891
    assert "Word отказал" in m.conversion_error(denied)
