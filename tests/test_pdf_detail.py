"""Check viewport rendering independently of file output."""
import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pymupdf as fitz
import pytest
from PySide6.QtCore import QRectF
from PySide6.QtWidgets import QApplication

import Miniacro as m


@pytest.fixture(scope="session")
def qt():
    return QApplication.instance() or QApplication([])


@pytest.mark.parametrize("rotation", [0, 90, 180, 270])
@pytest.mark.parametrize("dpr", [1., 1.25, 1.5, 2.])
def test_clip_alignment_and_dpi(qt, rotation, dpr):
    with fitz.open() as doc:
        page = doc.new_page(width=400, height=500)
        page.set_rotation(rotation)
        area = fitz.Rect(100, 110, 150, 140)*page.derotation_matrix
        page.draw_rect(area, color=None, fill=(1, 0, 0))
        zoom = 1.5
        visible = QRectF(130, 140, 120, 110)
        pm, pos = m.page_detail(page, zoom, dpr, visible)
        assert pm.devicePixelRatioF() == pytest.approx(dpr)
        assert pm.width() <= 120*dpr+11
        assert pm.height() <= 110*dpr+11
        def pixel(x, y):
            return pm.toImage().pixelColor(round((x*zoom-pos.x())*dpr),
                                           round((y*zoom-pos.y())*dpr))
        assert pixel(105, 117).green() < 5
        assert pixel(96, 117).green() > 250
        assert pixel(125, 141).green() > 245


def test_detail_replaces_only_visible_region(qt, tmp_path):
    path = tmp_path / "table.pdf"
    with fitz.open() as doc:
        page = doc.new_page()
        page.insert_text((52, 70), "Meter 0.003 mm", fontsize=8)
        doc.new_page()
        doc.save(path)
    original = path.read_bytes()
    e = m.EditorTab()
    e.resize(1050, 680)
    e.show()
    e.open_pdf(path)
    qt.processEvents()
    e.set_zoom(6.)
    e.view.centerOn(360, 420)
    e.detail.refresh()
    def patches():
        return [i for i in e.scene.items() if i.zValue() == 1.5]
    patch, = patches()
    assert patch.pixmap().width() < e.page_bounds.width()
    assert patch.sceneBoundingRect().contains(360, 420)
    assert e.page_bounds.width() == pytest.approx(e.doc[0].rect.width*6)
    assert e._page_bytes <= 24*1024*1024
    e.detail.toggle(False)
    assert not patches()
    e.detail.toggle(True)
    e.step_page(1)
    e.detail.refresh()
    assert len(patches()) == 1
    assert e._revision is e._saved
    assert original == path.read_bytes()
    e.close_current()
    e.close()


def test_detail_even_and_odd_edges(qt):
    with fitz.open() as doc:
        page = doc.new_page(width=201.5, height=301.5)
        page.insert_text((20, 35), "MiniAcro", fontsize=8)
        pm, pos = m.page_detail(page, 1, 1, QRectF(0, 0, 300, 400))
        assert pm.width() == 202 and pm.height() == 302
        assert pos.isNull()
        assert pm.toImage() != m.qpixmap(page, 1).toImage()
