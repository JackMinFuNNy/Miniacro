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


def test_redaction_removes_only_selected_text():
    with fitz.open() as pdf:
        page = pdf.new_page()
        page.insert_text((40, 60), "Secret")
        page.insert_text((40, 100), "Keep")
        m.redact_region(page, fitz.Point(30, 42), fitz.Point(100, 70))
        assert "Secret" not in page.get_text()
        assert "Keep" in page.get_text()
        with fitz.open(stream=pdf.tobytes(garbage=4), filetype="pdf") as restored:
            assert "Secret" not in restored[0].get_text()


def test_rename_keeps_pdf_and_document_list(qt, tmp_path, monkeypatch):
    path = tmp_path / "source.pdf"
    with fitz.open() as pdf:
        pdf.new_page().insert_text((30, 40), "File")
        pdf.save(path)
    editor = m.EditorTab()
    editor.open_pdf(path)
    monkeypatch.setattr(m.QInputDialog, "getText", lambda *a, **k: ("renamed", True))
    editor.rename_current()
    assert not path.exists()
    assert editor.path == tmp_path / "renamed.pdf"
    assert editor.path.exists()
    assert editor.documents.item(0).text() == "renamed.pdf"
    assert "File" in editor.doc[0].get_text()
    editor.doc.close()
    editor.doc = None
    editor.close()


def test_convert_success_does_not_open_message_box(qt, monkeypatch):
    editor = m.Main()
    monkeypatch.setattr(m.QMessageBox, "information", lambda *a, **k: pytest.fail("modal success"))
    editor.convert.done(True, "Готово")
    assert "Готово" in editor.statusBar().currentMessage()
    editor.batch._done(True, "Готово")
    assert "Готово" in editor.statusBar().currentMessage()
    editor.close()


def test_continuous_reader(qt):
    with fitz.open() as pdf:
        for i in range(12):
            pdf.new_page().insert_text((30, 45), f"Page {i}")
        dlg = m.ContinuousReader(pdf, 0, 1.0)
        dlg.show()
        qt.processEvents()
        dlg.go_to(5)
        assert abs(dlg.current_row()-5) <= 1
        assert 0 < len(dlg.rendered) < 12
        dlg.timer.stop()
        dlg.close()


def test_replace_unique_image(tmp_path):
    from PIL import Image
    first = tmp_path / "first.png"
    second = tmp_path / "second.png"
    Image.new("RGB", (20, 20), "red").save(first)
    Image.new("RGB", (20, 20), "blue").save(second)
    with fitz.open() as pdf:
        page = pdf.new_page()
        ref = page.insert_image(fitz.Rect(20, 20, 80, 80), filename=first)
        m.replace_unique_image(pdf, 0, ref, second.read_bytes())
        pix = page.get_pixmap()
        assert pix.pixel(40, 40)[2] > pix.pixel(40, 40)[0]
        pdf.new_page().insert_image(fitz.Rect(20, 20, 80, 80), xref=ref)
        with pytest.raises(ValueError):
            m.replace_unique_image(pdf, 0, ref, first.read_bytes())


def test_outlined_label_search_layer():
    with fitz.open() as doc:
        page = doc.new_page(width=120, height=28)
        page.draw_rect((5, 5, 50, 20), fill=(0, 0, 1))
        pixels = page.get_pixmap().digest
        data = m.ensure_label_text(doc.tobytes(), ["Hello"], [18], 14)
    with fitz.open(stream=data, filetype="pdf") as result:
        assert result[0].get_text().strip() == "Hello"
        assert result[0].get_pixmap().digest == pixels


def test_formatted_cyrillic_roundtrip(qt):
    if not m.find_font():
        pytest.skip("No Cyrillic system font")
    data = m.lettering(["Привет", "Sans", 14, "#124dcc", True, True, True])
    with fitz.open(stream=data, filetype="pdf") as pdf:
        assert pdf[0].get_text().strip() == "Привет"
        assert not pdf[0].get_images()


def test_ocr_selection_cancel_and_collision(tmp_path):
    target = tmp_path / "out.pdf"
    with fitz.open() as doc:
        for i in range(3):
            doc.new_page(width=120+i*10, height=150).insert_text((10, 25), str(i))
        def fake(pix, lang):
            with fitz.open() as layer:
                layer.new_page().insert_text((30, 40), lang)
                return layer.tobytes()
        assert not m.searchable_copy(doc, [2, 0], target, "eng", lambda i: i == 0, recognize=fake)
        assert not target.exists()
        assert m.searchable_copy(doc, [2, 0], target, "eng", lambda i: True, recognize=fake)
        with fitz.open(target) as output:
            assert [p.rect.width for p in output] == [140, 120]
            assert all("eng" in p.get_text() for p in output)
        before = target.read_bytes()
        with pytest.raises(FileExistsError):
            m.searchable_copy(doc, [1], target, "eng", lambda i: True, recognize=fake)
        assert target.read_bytes() == before


def test_diff_overlay():
    with fitz.open() as a, fitz.open() as b:
        a.new_page(width=100, height=100)
        b.new_page(width=100, height=100).draw_rect((10, 10, 30, 30), fill=(0, 0, 0))
        left, right, diff = m.difference_preview(a[0], b[0])
        assert diff.getpixel((40, 40)) == (225, 22, 65)
        assert left.getpixel((40, 40)) != right.getpixel((40, 40))


def test_partial_replacement():
    with fitz.open() as doc:
        p = doc.new_page()
        p.insert_text((20, 40), "Meter 12345")
        m.replace_simple_span(p, "12345", "999")
        assert p.get_text().strip() == "Meter 999"


def test_editable_shape_roundtrip():
    with fitz.open() as doc:
        p = doc.new_page()
        m.draw_pdf_shape(p, "rect", fitz.Point(10, 20), fitz.Point(100, 120), (1, 0, 0), 2)
        with fitz.open(stream=doc.tobytes(garbage=4), filetype="pdf") as restored:
            page = restored[0]
            record, = m.shape_records(page)
            assert record[1] == "rect"
            m.detach(page, record[0])
            assert not page.get_drawings()


def test_neighbors_and_staged_recovery(qt, tmp_path):
    path = tmp_path / "source.pdf"
    with fitz.open() as doc:
        for i in range(4):
            doc.new_page()
        doc.save(path)
    editor = m.EditorTab()
    editor.open_pdf(path)
    editor.toggle_flow(True)
    assert editor.activate_neighbor(editor.neighbors[1].center())
    assert editor.thumbs.currentRow() == 1
    assert set(editor.neighbors) == {0, 2}
    style = ["Draft", "Sans", 14, "#124dcc"]
    editor.begin_object(*editor.text_preview(style), style)
    editor.staged.setPos(QPointF(220, 200))
    with fitz.open(stream=editor.recovery_data(), filetype="pdf") as recovered:
        assert "Draft" in recovered[1].get_text()
        assert list(m.object_records(recovered[1]))
    assert editor.pending()
    assert not editor.doc[1].get_text()
    editor.cancel_object()
    editor.doc.close()
    editor.doc = None
    editor.close()
