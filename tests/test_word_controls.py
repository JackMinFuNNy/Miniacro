import os
import time

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pymupdf as fitz
import pytest
from PySide6.QtCore import QPointF, Qt
from PySide6.QtTest import QTest

import Miniacro as m


@pytest.fixture
def editor(tmp_path):
    app = m.QApplication.instance() or m.QApplication([])
    path = tmp_path / "numbers.pdf"
    with fitz.open() as pdf:
        p = pdf.new_page()
        p.insert_text((50, 80), "123 123 123", fontsize=20)
        image = p.get_pixmap(matrix=fitz.Matrix(2, 2)).tobytes()
        p = pdf.new_page()
        p.insert_image(p.rect, stream=image)
        pdf.save(path)
    e = m.EditorTab()
    e.resize(1280, 800)
    e.show()
    e.open_pdf(path)
    app.processEvents()
    yield e
    e.doc.close()
    e.doc = None
    e.close()
    app.processEvents()


def click(e, x, y):
    pos = e.view.mapFromScene(QPointF(x, y)*e.zoom)
    QTest.mouseClick(e.view.viewport(), Qt.LeftButton, pos=pos)
    m.QApplication.processEvents()


def test_single_occurrence(editor, monkeypatch):
    e = editor
    click(e, 105, 73)
    assert e.word and e.word_input.selectedText() == "123"
    assert e.word_input.hasFocus()
    QTest.keyClicks(e.word_input, "555")
    monkeypatch.setattr(m.QMessageBox, "exec", lambda _: m.QMessageBox.Yes)
    QTest.keyClick(e.word_input, Qt.Key_Return)
    with fitz.open(stream=e.doc.tobytes(garbage=4), filetype="pdf") as out:
        words = sorted(out[0].get_text("words"))
        assert [w[4] for w in words] == ["123", "555", "123"]
    e.do_undo()
    assert e.doc[0].get_text().strip() == "123 123 123"


def test_duplicate_and_edit(editor, monkeypatch):
    e = editor
    click(e, 105, 73)
    button = next(b for b in e.word_panel.findChildren(m.QPushButton) if b.text() == "Дублировать")
    QTest.mouseClick(button, Qt.LeftButton)
    assert e.staged and e.style[0] == "123"
    assert e.format_panel.isVisible()
    e.label_size.setValue(18)
    e.label_alpha.setValue(70)
    monkeypatch.setattr(m.QColorDialog, "getColor", lambda *_: m.QColor("#dd2200"))
    e.label_color.click()
    assert e.style[2:4] == [18, "#dd2200"] and e.style[7] == 70
    e.staged.setPos(QPointF(180, 240))
    assert e.commit_image()
    click(e, 120, 160)
    assert e.style and e.format_panel.isVisible()
    e.label_duplicate.click()
    assert e.commit_image()
    assert len(list(m.object_records(e.doc[0]))) == 2


def test_new_label(editor):
    e = editor
    e.tbtn.click()
    assert e.text_mode and e.format_panel.isVisible()
    e.label_input.selectAll()
    QTest.keyClicks(e.label_input, "777")
    e.label_flags[0].click()
    e.label_size.setValue(22)
    click(e, 80, 175)
    assert e.staged and e.style[0] == "777" and e.style[4]
    assert e.commit_image()
    assert "777" in e.doc[0].get_text()


def test_real_ocr(editor, monkeypatch):
    try:
        m.ocr_data("rus+eng")
    except RuntimeError:
        pytest.skip("Language data checked in the packaged desktop app")
    e = editor
    e.thumbs.setCurrentRow(1)
    assert not e.doc[1].get_text()
    button = next(b for b in e.findChildren(m.QPushButton) if b.text() == "OCR")
    button.click()
    deadline = time.monotonic()+30
    while e.ocr_task and time.monotonic() < deadline:
        QTest.qWait(20)
    assert e.ocr_task is None
    assert [w[1] for w in e.ocr_words] == ["123"]*3
    click(e, 105, 73)
    assert e.word is e.ocr_words[1]
    monkeypatch.setattr(m.QMessageBox, "exec", lambda _: m.QMessageBox.Yes)
    e.word_input.setText("555")
    e.apply_word()
    assert "555" in e.doc[1].get_text()
    assert [w[1] for w in m.page_words(e.doc[1], "rus+eng")] == ["123", "555", "123"]


def test_cancel_replacement_and_select_another(editor, monkeypatch):
    e = editor
    click(e, 105, 73)
    e.word_input.setText("555")
    monkeypatch.setattr(m.QMessageBox, "exec", lambda _: m.QMessageBox.No)
    e.apply_word()
    assert not e.undo_stack
    click(e, 60, 73)
    e.word_input.setText("777")
    monkeypatch.setattr(m.QMessageBox, "exec", lambda _: m.QMessageBox.Yes)
    e.apply_word()
    assert [w[4] for w in sorted(e.doc[0].get_text("words"))] == ["777", "123", "123"]


def test_repeated_search_then_click(editor, monkeypatch):
    e = editor
    monkeypatch.setattr(m.QInputDialog, "getText", lambda *_: ("123", True))
    e.replace_text()
    click(e, 143, 73)
    assert e.word and e.word[0].x0 > 120
    e.word_input.setText("456")
    monkeypatch.setattr(m.QMessageBox, "exec", lambda _: m.QMessageBox.Yes)
    e.apply_word()
    assert [w[4] for w in sorted(e.doc[0].get_text("words"))] == ["123", "123", "456"]


def test_click_second_fragment_opens_replacement(editor, monkeypatch):
    e = editor
    page = e.doc[0]
    page.insert_text((50, 180), "315.0 315.0", fontsize=20)
    boxes = page.search_for("315")
    answers = iter(["315", "628"])
    monkeypatch.setattr(m.QInputDialog, "getText", lambda *a, **kw: (next(answers), True))
    monkeypatch.setattr(m.QMessageBox, "exec", lambda _: m.QMessageBox.Yes)
    monkeypatch.setattr(m.QMessageBox, "warning", lambda *a: pytest.fail(str(a)))
    e.replace_text()
    click(e, boxes[1].x0+5, 173)
    assert "315.0 628.0" in e.doc[0].get_text()
    e.do_undo()
    assert "315.0 315.0" in e.doc[0].get_text()
