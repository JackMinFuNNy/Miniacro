"""Regression checks for the native Qt render path and diagnostic fallbacks."""
from unittest.mock import Mock, patch

import gc
import logging
import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pymupdf as fitz
import pytest
from PIL import Image
from PySide6.QtGui import QImage, QPixmap
from PySide6.QtWidgets import QApplication

import Miniacro as app


@pytest.fixture(scope="session")
def qt():
    return QApplication.instance() or QApplication([])


@pytest.mark.parametrize("rotation", [0, 90, 180, 270])
@pytest.mark.parametrize("scale", [0.13, 1.0, 1.5, 2.0])
def test_render_matches_previous_pixels(qt, rotation, scale):
    with fitz.open() as pdf:
        page = pdf.new_page(width=595, height=842)
        page.insert_text((37, 80), "MiniAcro")
        page.draw_rect((20, 90, 120, 190), fill=(0.2, 0.5, 0.8))
        page.set_rotation(rotation)
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
        image = QImage(pix.samples_mv, pix.width, pix.height, pix.stride,
                       QImage.Format_RGB888)
        previous = QPixmap.fromImage(image.copy())
        actual = app.qpixmap(page, scale)
        del image, pix
    gc.collect()
    assert not actual.isNull()
    assert actual.toImage() == previous.toImage()


def test_exif_fallback_is_logged(tmp_path, caplog):
    invalid = tmp_path / "invalid.png"
    invalid.write_bytes(b"not an image")
    with caplog.at_level(logging.DEBUG, logger=app.LOG.name):
        assert app.get_exif_date(invalid) == ""
    assert "EXIF metadata unavailable" in caplog.text


def test_image_ratio_fallback_still_works(tmp_path, monkeypatch, caplog):
    path = tmp_path / "image.png"
    Image.new("RGB", (20, 10)).save(path)

    def fail_open(*args, **kwargs):
        raise OSError("test fallback")

    monkeypatch.setattr(Image, "open", fail_open)
    with caplog.at_level(logging.DEBUG, logger=app.LOG.name):
        assert app.image_ratio(str(path)) == 0.5
    assert "Pillow image size unavailable" in caplog.text


@pytest.mark.parametrize("operation", ["undo", "redo"])
def test_failed_snapshot_preserves_document_and_history(operation):
    with fitz.open() as pdf:
        pdf.new_page()
        data = pdf.tobytes()
    current = Mock()
    current.tobytes.side_effect = RuntimeError("snapshot failed")
    editor = Mock(staged=False, doc=current, undo_stack=[], redo_stack=[])
    entry = (object(), data)
    getattr(editor, operation + "_stack").append(entry)
    before = editor.undo_stack.copy(), editor.redo_stack.copy()
    with patch.object(app.QMessageBox, "warning") as warn:
        getattr(app.EditorTab, "do_" + operation)(editor)
    assert editor.doc is current
    assert (editor.undo_stack, editor.redo_stack) == before
    current.close.assert_not_called()
    warn.assert_called_once()
