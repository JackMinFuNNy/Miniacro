import os
import time

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pymupdf as fitz
import pytest
from PySide6.QtCore import QPointF, Qt, QTimer
from PySide6.QtTest import QTest

import Miniacro as m


def document(path, width=300):
    with fitz.open() as pdf:
        for i in range(3):
            p = pdf.new_page(width=width, height=400)
            p.draw_rect(p.rect, color=None, fill=(.1, .2, .3))
            p.insert_text((40, 55), "Remove")
            p.insert_text((40, 250), "Keep")
        pdf.save(path)


@pytest.mark.parametrize("rotation", [0, 90, 180, 270])
def test_rotated_scan(rotation):
    with fitz.open() as pdf:
        p = pdf.new_page(width=340, height=510)
        image = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 340, 510), False)
        image.clear_with(30)
        p.insert_image(p.rect, pixmap=image)
        p.set_cropbox(fitz.Rect(20, 35, 310, 460))
        p.set_rotation(rotation)
        m.whiteout_page(p, [(.1, .2, .3, .4)])
        pix = p.get_pixmap()
        assert pix.pixel(int(pix.width*.2), int(pix.height*.3)) == (255,)*3
        assert pix.pixel(int(pix.width*.8), int(pix.height*.8)) == (30,)*3


def test_range_cancel_and_conflict(tmp_path):
    src = tmp_path / "input.pdf"
    dst = tmp_path / "out.pdf"
    document(src)
    zones = [(.05, .05, .45, .2)]
    with fitz.open(src) as d:
        assert not m.whiteout_copy(d, dst, zones, 0, "", lambda: True)
        assert not dst.exists()
        assert m.whiteout_copy(d, dst, zones, 3, "1, 3", lambda: False)
    with fitz.open(dst) as d:
        assert ["Remove" in p.get_text() for p in d] == [False, True, False]
        assert all("Keep" in p.get_text() for p in d)
    data = dst.read_bytes()
    with fitz.open(src) as d, pytest.raises(FileExistsError):
        m.whiteout_copy(d, dst, zones, 0, "", lambda: False)
    assert dst.read_bytes() == data


def test_batch_mouse_and_copies(tmp_path):
    app = m.QApplication.instance() or m.QApplication([])
    files = [tmp_path / "one.pdf", tmp_path / "two.pdf"]
    for i, path in enumerate(files):
        document(path, 300+i*100)
    originals = [p.read_bytes() for p in files]
    batch = m.BatchTab()
    batch.add_paths(files)
    batch.out_edit.setText(str(tmp_path))
    batch.mode.setCurrentIndex(10)
    batch.mask_scope.setCurrentIndex(1)
    results = []

    def drive():
        dlg = app.activeModalWidget()
        if not isinstance(dlg, m.WhiteoutDialog):
            if dlg:
                dlg.reject()
            return
        try:
            v = dlg.view
            viewport = v.viewport()
            a = v.mapFromScene(QPointF(15, 20))
            b = v.mapFromScene(QPointF(130, 90))
            before = viewport.grab().toImage()
            QTest.mousePress(viewport, Qt.LeftButton, pos=a)
            QTest.mouseMove(viewport, b)
            results.append(before != viewport.grab().toImage())
            QTest.mouseRelease(viewport, Qt.LeftButton, pos=b)
            dlg.result.setChecked(True)
            results.append(v.scene().items()[0].pixmap().toImage().pixelColor(120, 120).name())
            dlg.result.setChecked(False)
            dlg.file.setCurrentIndex(1)
            dlg.individual.setChecked(True)
            c = v.mapFromScene(QPointF(50, 50))
            d = v.mapFromScene(QPointF(50, 250))
            QTest.mousePress(viewport, Qt.LeftButton, pos=c)
            QTest.mouseMove(viewport, d)
            QTest.mouseRelease(viewport, Qt.LeftButton, pos=d)
            results.append(dlg.zones() != dlg.common and dlg.save.isEnabled())
        finally:
            dlg.accept()

    QTimer.singleShot(100, drive)
    batch.start()
    assert results == [True, "#ffffff", True]
    deadline = time.monotonic()+15
    while batch.worker.isRunning() and time.monotonic() < deadline:
        QTest.qWait(20)
    assert batch.worker.wait(1000)
    app.processEvents()
    assert originals == [p.read_bytes() for p in files]
    for i, path in enumerate(files):
        with fitz.open(tmp_path / (path.stem + "_замазка.pdf")) as pdf:
            assert ("Remove" in pdf[0].get_text()) == bool(i)
            assert ("Keep" in pdf[0].get_text()) != bool(i)
            assert "Remove" in pdf[1].get_text()
    batch.close()
