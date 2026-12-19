"""Synthetic MiniAcro CPU workloads. No user documents are read."""
import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
import pymupdf as fitz
from PySide6.QtWidgets import QApplication
from PySide6.QtGui import QImage, QColor

import Miniacro as app


@pytest.fixture(scope="session")
def qt():
    return QApplication.instance() or QApplication([])


@pytest.fixture
def report():
    with fitz.open() as pdf:
        page = pdf.new_page(width=595, height=842)
        for row in range(40):
            y = 40 + row * 18
            page.draw_line((20, y), (575, y))
            for col in range(6):
                page.insert_text((25 + col * 90, y - 4), f"{row * 1.25 + col:.2f}")
        yield page


@pytest.mark.parametrize("scale", [0.13, 1.5, 2.0], ids=["thumbnail", "normal", "zoom"])
def test_render(qt, report, benchmark, scale):
    pix = benchmark(app.qpixmap, report, scale)
    assert abs(pix.width() - 595 * scale) < 1 and not pix.isNull()


@pytest.mark.parametrize("angle", [0, 33], ids=["straight", "rotated"])
def test_picture(qt, tmp_path, benchmark, angle):
    path = tmp_path / "stamp.png"
    img = QImage(600, 240, QImage.Format_ARGB32)
    img.fill(QColor("#2266cc"))
    assert img.save(str(path))
    data = app.picture_bytes(str(path))

    def insert():
        with fitz.open() as pdf:
            page = pdf.new_page()
            app.put_picture(page, data, 200, 200, 120, 48, angle)
            return pdf.tobytes()

    with fitz.open(stream=benchmark(insert), filetype="pdf") as result:
        assert result[0].get_pixmap().pixel(200, 200)[2] > result[0].get_pixmap().pixel(200, 200)[0]


def test_batch_compress(report, benchmark):
    with fitz.open() as batch:
        for _ in range(10):
            batch.insert_pdf(report.parent)
        raw = batch.tobytes()

    def compress():
        with fitz.open(stream=raw, filetype="pdf") as pdf:
            return pdf.tobytes(garbage=3, deflate=True)

    with fitz.open(stream=benchmark(compress), filetype="pdf") as result:
        assert len(result) == 10 and "0.00" in result[9].get_text()


# Both render paths run on the same CI worker and identical synthetic data.
@pytest.mark.parametrize("scale", [1.5, 2.0], ids=["normal", "zoom"])
@pytest.mark.parametrize("variant", ["baseline", "candidate"])
def test_render_paired(qt, report, benchmark, scale, variant):
    from PySide6.QtGui import QPixmap

    def baseline(page, zoom):
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        image = QImage(pix.samples_mv, pix.width, pix.height, pix.stride,
                       QImage.Format_RGB888)
        return QPixmap.fromImage(image.copy())

    render = baseline if variant == "baseline" else app.qpixmap
    result = benchmark(render, report, scale)
    assert not result.isNull()
    assert result.toImage() == baseline(report, scale).toImage()
