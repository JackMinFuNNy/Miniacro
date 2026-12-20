import os
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pymupdf as fitz
import pytest
from PySide6.QtCore import QPointF, Qt
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QPushButton, QMessageBox
import Miniacro as m


def test_drag_preview_reopen_delete(tmp_path, monkeypatch):
    app = QApplication.instance() or QApplication([])
    path = tmp_path / "input.pdf"
    with fitz.open() as pdf:
        pdf.new_page()
        pdf.save(path)
    e = m.EditorTab()
    e.resize(1280, 800)
    e.show()
    e.open_pdf(path)
    app.processEvents()
    button = next(b for b in e.findChildren(QPushButton) if b.text() == "Фигуры")
    button.menu().actions()[1].trigger()
    assert e.shape_mode == "rect"
    e.shape_opacity = 46
    v = e.view.viewport()
    a = e.view.mapFromScene(QPointF(90, 90))
    b = e.view.mapFromScene(QPointF(190, 160))
    QTest.mousePress(v, Qt.LeftButton, pos=a)
    before = v.grab().toImage()
    QTest.mouseMove(v, b)
    assert before != v.grab().toImage()
    assert not e.doc[0].get_drawings()
    QTest.mouseRelease(v, Qt.LeftButton, pos=b)
    assert e.doc[0].get_drawings()[0]["stroke_opacity"] == pytest.approx(.46)
    saved = e.doc.tobytes()
    e.doc.close()
    e.doc = fitz.open(stream=saved, filetype="pdf")
    e.show_page(0)
    assert e.select_shape(e.view.mapToScene(a))
    e.delete_shape()
    assert not e.doc[0].get_drawings()
    e.start_shape("redact")
    monkeypatch.setattr(QMessageBox, "question", lambda *args: QMessageBox.No)
    QTest.mousePress(v, Qt.LeftButton, pos=a)
    QTest.mouseMove(v, b)
    pixel = v.grab().toImage()
    center = (a+b)/2
    color = pixel.pixelColor(center*pixel.devicePixelRatio())
    assert color.red() > color.green()
    QTest.mouseRelease(v, Qt.LeftButton, pos=b)
    assert not e.shape_mode
    e.doc.close()
    e.doc = None
    e.close()


def test_password_copy(tmp_path):
    with fitz.open() as pdf:
        pdf.new_page()
        data = pdf.tobytes(encryption=fitz.PDF_ENCRYPT_AES_256, user_pw="secret", owner_pw="owner")
    target = tmp_path / "copy.pdf"
    with fitz.open(stream=data, filetype="pdf") as locked:
        with pytest.raises(ValueError):
            m.unlock_copy(locked, "wrong", target)
        assert not target.exists()
        m.unlock_copy(locked, "secret", target)
    with fitz.open(target) as copy:
        assert len(copy) == 1 and not copy.needs_pass


def test_locked_destination(tmp_path, monkeypatch):
    src, dst = tmp_path / "temp", tmp_path / "result.pdf"
    src.write_bytes(b"new")
    dst.write_bytes(b"existing")
    original = Path.replace
    def locked(source, target):
        if target != dst:
            return original(source, target)
        raise PermissionError
    monkeypatch.setattr(Path, "replace", locked)
    result = m.publish_conversion(src, dst)
    assert result.name == "result (1).pdf"
    assert result.read_bytes() == b"new" and dst.read_bytes() == b"existing"


def test_longer_in_source_font():
    with fitz.open() as pdf:
        p = pdf.new_page()
        p.insert_text((40, 50), "One", fontname="tiro", fontsize=14)
        fallback, size, name = m.replace_simple_span(p, "One", "One more word")
        assert not fallback and size == 14 and name == "Times-Roman"
        assert "One more word" in p.get_text()


def test_repeated_line_select_by_position():
    with fitz.open() as pdf:
        p = pdf.new_page()
        for y in (50, 100):
            p.insert_text((20, y), "Test")
        m.replace_simple_span(p, "Test", "New word", fitz.Point(25, 98))
        assert p.search_for("Test")[0].y0 < 50
        assert p.search_for("New word")[0].y0 > 75


def test_transparent_text():
    app = QApplication.instance() or QApplication([])
    style = ["Text", app.font().family(), 20, "#000000", False, False, False, 40]
    with fitz.open(stream=m.lettering(style), filetype="pdf") as doc:
        pixels = doc[0].get_pixmap(alpha=True)
        assert 80 <= max(pixels.samples[3::4]) <= 110
