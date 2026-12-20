"""MiniAcro editor feature regressions, without interactive dialogs."""
import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pymupdf as fitz
import pytest
from PySide6.QtCore import QPointF
from PySide6.QtWidgets import QApplication

import Miniacro as m


@pytest.fixture(scope="session")
def qt():
    return QApplication.instance() or QApplication([])


@pytest.mark.parametrize("kind", ["line", "rect", "oval", "arrow"])
def test_vector_shape(kind):
    with fitz.open() as pdf:
        page = pdf.new_page()
        m.draw_pdf_shape(page, kind, fitz.Point(20, 20), fitz.Point(100, 80),
                         (0.2, 0.3, 0.8), 2)
        assert page.get_drawings()
        assert not page.get_images()
        with fitz.open(stream=pdf.tobytes(), filetype="pdf") as restored:
            assert restored[0].get_drawings()


def test_replace_simple_text_preserves_graphics():
    with fitz.open() as pdf:
        page = pdf.new_page()
        page.draw_rect((25, 30, 180, 90), fill=(0.8, 0.9, 1))
        page.insert_text((40, 60), "Original line", fontsize=12)
        page.insert_text((40, 100), "Keep this", fontsize=12)
        m.replace_simple_span(page, "Original line", "New line")
        assert "Original line" not in page.get_text()
        assert "New line" in page.get_text()
        assert "Keep this" in page.get_text()
        assert page.get_drawings()


def test_replace_refuses_ambiguous():
    with fitz.open() as pdf:
        page = pdf.new_page()
        page.insert_text((40, 60), "Same")
        page.insert_text((40, 100), "Same")
        data = pdf.tobytes(no_new_id=True)
        with pytest.raises(ValueError):
            m.replace_simple_span(page, "Same", "New")
        assert page.get_text().count("Same") == 2
        assert data == pdf.tobytes(no_new_id=True)


def test_compare():
    with fitz.open() as a, fitz.open() as b:
        a.new_page().insert_text((30, 40), "A")
        b.insert_pdf(a)
        assert not m.compare_documents(a, b)
        b[0].draw_rect((40, 50, 90, 90))
        assert "изображение" in m.compare_documents(a, b)[0]
        b.new_page()
        assert "Число страниц" in m.compare_documents(a, b)[0]


def test_zoom_shape_and_undo(qt, tmp_path):
    path = tmp_path / "source.pdf"
    with fitz.open() as pdf:
        pdf.new_page()
        pdf.new_page()
        pdf.save(path)
    editor = m.EditorTab()
    editor.open_pdf(path)
    editor.zoom_field.setValue(125)
    assert editor.zoom == 1.25
    editor.start_shape("rect")
    editor.canvas_click(QPointF(40, 40))
    editor.canvas_click(QPointF(100, 100))
    assert editor.doc[0].get_drawings()
    editor.do_undo()
    assert not editor.doc[0].get_drawings()
    editor.do_redo()
    assert editor.doc[0].get_drawings()
    editor.doc.close()
    editor.doc = None
    editor.close()


def test_formatted_vector_text(qt):
    data = m.lettering(["Hello", "Sans", 14, "#124dcc", True, True, True])
    with fitz.open(stream=data, filetype="pdf") as pdf:
        assert "Hello" in pdf[0].get_text()
        assert not pdf[0].get_images()


def test_recovery_copy(qt, tmp_path, monkeypatch):
    path = tmp_path / "source.pdf"
    with fitz.open() as pdf:
        pdf.new_page()
        pdf.save(path)
    editor = m.EditorTab()
    editor.open_pdf(path)
    editor.show()
    monkeypatch.setattr(editor, "recovery_dir", lambda: tmp_path / "recovery")
    editor.start_shape("line")
    editor.canvas_click(QPointF(20, 20))
    editor.canvas_click(QPointF(100, 100))
    editor.write_recovery()
    copies = list((tmp_path / "recovery").glob("*.pdf"))
    assert len(copies) == 1
    with fitz.open(copies[0]) as pdf:
        assert pdf[0].get_drawings()
    with fitz.open(path) as pdf:
        assert not pdf[0].get_drawings()
    editor.clear_recovery()
    assert not copies[0].exists()
    editor.doc.close()
    editor.doc = None
    editor.close()


def test_replace_cyrillic():
    if not m.find_font():
        pytest.skip("No system TTF with Cyrillic")
    with fitz.open() as pdf:
        page = pdf.new_page()
        page.insert_text((40, 60), "Original long line", fontsize=12)
        m.replace_simple_span(page, "Original long line", "Привет")
        assert "Привет" in page.get_text()
        assert "Original" not in page.get_text()
