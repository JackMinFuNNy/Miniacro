"""MiniAcro GUI benchmarks. Run next to Miniacro.py with the project's dependencies."""

import argparse
import json
import math
import os
import statistics
import sys
import tempfile
from pathlib import Path
from time import perf_counter as clock

import Miniacro as m
import pymupdf as fitz
from PySide6.QtCore import QEvent, QEventLoop, QObject, QPoint, QSettings, Qt, QTimer
from PySide6.QtGui import QColor, QImage, QPainter
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QPushButton

PAGES = 120
FILES = 300


def dataset(folder):
    """Make distinct A4 report tables and rasterized copies outside the timed section."""
    folder.mkdir(exist_ok=True, parents=True)
    scans = folder / "Сканы.pdf"
    vector = folder / "Таблицы.pdf"
    if scans.is_file() and vector.is_file():
        return scans, vector
    if scans.exists() or vector.exists():
        raise FileExistsError("Use an empty fixture directory or a complete test set")
    with fitz.open() as paper, fitz.open() as flat:
        for i in range(PAGES):
            p = paper.new_page(width=595, height=842)
            p.draw_rect((35, 35, 560, 94), fill=(0.08, 0.23, 0.42), color=None)
            p.insert_text(
                (50, 72), f"TEST REPORT    /    {i + 1:03d}", fontsize=21, color=(1, 1, 1)
            )
            p.draw_rect((36, 112, 559, 130), fill=(0.86, 0.92, 0.99), color=None)
            shapes = p.new_shape()
            for x in [36, 118, 228, 338, 448, 559]:
                shapes.draw_line((x, 112), (x, 778))
            for r in range(38):
                y = 112 + 18 * r
                shapes.draw_line((36, y), (559, y))
                if r == 37:
                    break
                values = (
                    ["No.", "Nominal", "Measured", "Deviation", "Result"]
                    if not r
                    else [
                        str(r),
                        str(r * 100),
                        f"{100 * r + (r + i) % 11 * 0.01:.2f}",
                        f"{(r + i) % 11 * 0.01:.2f}",
                        "OK",
                    ]
                )
                for x, val in zip((44, 126, 236, 346, 456), values):
                    shapes.insert_text((x, y + 13), val, fontsize=10, color=(0.08, 0.14, 0.24))
            shapes.finish(width=0.4, color=(0.2, 0.35, 0.55), closePath=False)
            shapes.commit()
            p.insert_text((38, 810), f"Synthetic data    /    {i + 1:03d} of {PAGES}", fontsize=10)
            p.clean_contents()
            raster = p.get_pixmap(matrix=fitz.Matrix(2.5, 2.5), colorspace=fitz.csGRAY)
            page = flat.new_page(width=595, height=842)
            page.insert_image(page.rect, stream=raster.tobytes("jpeg", jpg_quality=80))
        paper.save(str(vector), deflate=True)
        flat.save(str(scans))
    return scans, vector


class Dialogs:
    Yes, No = 1, 0

    def __init__(self):
        self.errors = []

    def warning(self, parent, title, text, *args):
        self.errors.append((title, text))

    critical = warning

    def information(self, *args):
        pass

    def question(self, *args):
        return self.No


def ms(start):
    return round(1000 * (clock() - start), 2)


def stats(samples):
    return {
        "n": len(samples),
        "median": round(statistics.median(samples), 2),
        "p95": sorted(samples)[math.ceil(0.95 * len(samples)) - 1],
        "worst": max(samples),
    }


class Pulse:
    """Observe actual gaps between 10 ms events on the GUI thread."""

    def __init__(self):
        self.gaps = []
        self.timer = QTimer()
        self.timer.setTimerType(Qt.PreciseTimer)
        self.timer.timeout.connect(self.tick)
        self.last = clock()
        self.timer.start(10)

    def tick(self):
        self.gaps.append(ms(self.last))
        self.last = clock()

    def finish(self):
        self.timer.stop()
        self.tick()
        return stats(self.gaps)


class Paints(QObject):
    def __init__(self, view):
        super().__init__()
        self.viewport = view.viewport()
        self.viewport.installEventFilter(self)
        self.count = 0

    def eventFilter(self, obj, event):
        if event.type() == QEvent.Paint:
            self.count += 1
        return False

    def measure(self, action):
        prior = self.count
        start = clock()
        action()
        self.viewport.repaint()
        if self.count == prior:
            QApplication.processEvents()
        if self.count == prior:
            QTest.qWait(50)
        assert self.count > prior, "No viewport repaint"
        return ms(start)


def verify_pdf_image(tab, page, zoom):
    """Compare every RGB row with an independent MuPDF rendering, ignoring Qt padding."""
    item = tab.scene.items()[-1]
    image = item.pixmap().toImage().convertToFormat(QImage.Format_RGB888)
    ref = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
    assert (image.width(), image.height()) == (ref.width, ref.height)
    rgb = image.constBits()
    stride = image.bytesPerLine()
    expected = ref.samples_mv
    for y in range(ref.height):
        assert (
            rgb[y * stride : y * stride + ref.stride]
            == expected[y * ref.stride : (y + 1) * ref.stride]
        ), y


def settle(app, editor):
    pulse = Pulse()
    start = clock()
    loop = QEventLoop()
    timer = QTimer()

    def check():
        if not editor._pending_thumbs or ms(start) > 45000:
            loop.quit()

    timer.timeout.connect(check)
    timer.start(10)
    loop.exec()
    timer.stop()
    app.processEvents()
    assert all(not editor.thumbs.item(i).icon().isNull() for i in range(PAGES))
    return {"total": ms(start), "pulse": pulse.finish()}


def reader(app, win, path, capture):
    e = win.editor
    win.tabs.setCurrentWidget(e)
    app.processEvents()
    if e.thumbs.isHidden():
        e.page_toggle.click()
        app.processEvents()
    assert e.thumbs.isVisible()
    meter = Paints(e.view)
    opening = meter.measure(lambda: e.open_pdf(str(path)))
    assert e.doc and len(e.doc) == PAGES and e.thumbs.currentRow() == 0
    result = {"first_paint": opening, "thumbnails": settle(app, e)}
    initial_zoom = e.zoom
    verify_pdf_image(e, e.doc[0], e.zoom)
    if capture:
        assert win.grab().save(str(capture / "editor.png"))
    e.thumbs.setFocus()
    times = []
    for i in range(1, 26):
        times.append(meter.measure(lambda: QTest.keyClick(e.thumbs, Qt.Key_Down)))
        app.processEvents()
        assert e.thumbs.currentRow() == i
    result["forward"] = stats(times)
    verify_pdf_image(e, e.doc[25], e.zoom)
    times = []
    for i in range(30):
        key = Qt.Key_Up if i % 2 == 0 else Qt.Key_Down
        times.append(meter.measure(lambda key=key: QTest.keyClick(e.thumbs, key)))
        app.processEvents()
        assert e.thumbs.currentRow() == 24 + i % 2
    result["revisit"] = stats(times)
    controls = {b.text(): b for b in e.findChildren(QPushButton)}
    times = []
    for i in range(24):
        b = controls["+" if i % 2 == 0 else "−"]
        times.append(meter.measure(lambda b=b: QTest.mouseClick(b, Qt.LeftButton)))
        app.processEvents()
        assert abs(e.zoom - initial_zoom * (1.25 if i % 2 == 0 else 1)) < 0.00001
        if i in (0, 21, 22):
            verify_pdf_image(e, e.doc[25], e.zoom)
    result["zoom_repeat"] = stats(times)
    return result


def stamp(app, win, path, root, capture):
    s = win.stamp
    win.tabs.setCurrentWidget(win.tools)
    win.operation.setCurrentIndex(3)
    picture = root / "demo.png"
    test = QImage(240, 120, QImage.Format_ARGB32)
    test.fill(QColor("transparent"))
    painter = QPainter(test)
    painter.fillRect(0, 0, 120, 120, QColor("#2566c0"))
    painter.fillRect(120, 0, 120, 120, QColor("#d84b23"))
    painter.end()
    assert test.save(str(picture))
    s.stamp_path = str(picture)
    s.stamp_ratio = 0.5
    s.add_paths([path])
    app.processEvents()
    meter = Paints(s.view)
    times = []
    view = s.view.viewport()
    for i in range(40):
        pos = view.rect().center() + QPoint(i * 17 % 100 - 50, i * 23 % 80 - 40)
        pt = s.view.mapToScene(pos)
        times.append(meter.measure(lambda pos=pos: QTest.mouseClick(view, Qt.LeftButton, pos=pos)))
        app.processEvents()
        assert len(s.scene.items()) == 2
        item = s.scene.items()[0]
        assert (item.sceneBoundingRect().center() - pt).manhattanLength() < 2
    if capture:
        assert win.grab().save(str(capture / "stamp.png"))
    for i in range(4):
        s.rotate_page(90)
        app.processEvents()
        assert s.doc[0].rotation == 90 * (i + 1) % 360
        verify_pdf_image(s, s.doc[0], s.zoom)
    s.change_page(1)
    verify_pdf_image(s, s.doc[1], s.zoom)
    s.clear()
    return stats(times)


def batch(app, win, path, root):
    b = win.batch
    win.tabs.setCurrentWidget(win.tools)
    folder = root / "input"
    folder.mkdir()
    with fitz.open(str(path)) as full, fitz.open() as one:
        one.insert_pdf(full, from_page=0, to_page=0)
        data = one.tobytes(deflate=True)
    inputs = [folder / f"{i:04d}.pdf" for i in range(FILES)]
    for f in inputs:
        f.write_bytes(data)
    b.mode.setCurrentIndex(6)
    b.add_paths(inputs)
    out = root / "result"
    b.out_edit.setText(str(out))
    app.processEvents()
    timer = QTimer()
    timer.setSingleShot(True)
    loop = QEventLoop()
    timer.timeout.connect(loop.quit)
    timer.start(90000)
    pulse = Pulse()
    start = clock()
    b.start()
    assert b.worker and b.stop_btn.isEnabled()
    b.worker.finished.connect(loop.quit)
    if b.worker.isRunning():
        loop.exec()
    app.processEvents()
    elapsed = ms(start)
    assert timer.isActive() and b.worker.wait(1000)
    timer.stop()
    assert b.run.isEnabled() and all(win.tabs.isTabEnabled(i) for i in range(win.tabs.count()))
    QTest.qWait(120)
    gaps = pulse.finish()
    assert len(list(out.glob("*.pdf"))) == len(inputs)
    for f in inputs:
        assert f.read_bytes() == data
        with fitz.open(str(out / f.name)) as pdf:
            assert len(pdf) == 1 and "TEST REPORT" in pdf[0].get_text()
    return {"verified": len(inputs), "elapsed": elapsed, "pulse": gaps}


def edits(app, win, path, root):
    """Check edits, undo/redo and thumbnail replacement after a rapid document switch."""
    e = win.editor
    win.tabs.setCurrentWidget(e)
    test_path = root / "Правки.pdf"
    with fitz.open(str(path)) as full, fitz.open() as two:
        two.insert_pdf(full, from_page=0, to_page=1)
        two.save(str(test_path))
    e.open_pdf(str(path))
    e.thumbs.setCurrentRow(90)
    e.open_pdf(str(test_path))
    app.processEvents()
    assert e.thumbs.count() == 2

    def thumbnail():
        start = clock()
        while e.thumbs.item(0).icon().isNull():
            assert ms(start) < 10000
            QTest.qWait(8)
        return e.thumbs.item(0).icon().pixmap(86, 116).toImage()

    before = thumbnail()
    e.zoom_by(1)
    e.zoom_by(-1)
    e.rotate(90)
    for label, action, original in (
        ("rotate", lambda: None, False),
        ("undo", e.do_undo, True),
        ("redo", e.do_redo, False),
    ):
        action()
        assert (e.doc[0].rotation == 0) == original, label
        assert (thumbnail() == before) == original, label
        for direction in (1, -1):
            e.zoom_by(direction)
            verify_pdf_image(e, e.doc[0], e.zoom)
        e.thumbs.setCurrentRow(1)
        e.thumbs.setCurrentRow(0)
        verify_pdf_image(e, e.doc[0], e.zoom)
    e.save()
    with fitz.open(str(test_path)) as pdf:
        assert pdf[0].rotation == 90
        assert "TEST REPORT" in pdf[1].get_text()
    return {"rotate": True, "undo": True, "redo": True, "save": True}


def image_checks(app, win, root):
    """Check arbitrary rotation, positioning exceptions and the last-page option."""
    logo = root / "demo.png"
    files = [root / f"picture-{i}.pdf" for i in range(3)]
    with fitz.open() as pdf:
        pdf.new_page(width=400, height=600)
        pdf.new_page(width=600, height=400).set_rotation(90)
        for path in files:
            path.write_bytes(pdf.tobytes())

    def check_colors(page, x, y):
        pix = page.get_pixmap()
        for direction in (-1, 1):
            red, _, blue = pix.pixel(x + direction * 22, y + direction * 13)
            assert blue > red if direction < 0 else red > blue

    e = win.editor
    e.open_pdf(str(files[0]))
    e.stage_image(logo)
    e.iw.setValue(35.28)
    assert abs(e.ih.value() - 17.64) < 0.02
    e.angle.setValue(30)
    e.staged.setPos(150 * e.zoom, 160 * e.zoom)
    e.zoom_by(1)
    assert e.staged and e.commit_image()
    check_colors(e.doc[0], 150, 160)
    assert e._revision is not e._saved
    e.do_undo()
    assert e._revision is e._saved and not e.doc[0].get_images()
    s = win.stamp
    win.tabs.setCurrentWidget(win.tools)
    win.operation.setCurrentIndex(3)
    app.processEvents()
    # The previous compression job and this test use the same PDF queue.
    assert len(s.files) == FILES and set(s.files) == set(win.batch.files)
    s.clear()
    s.add_paths(files[1:])
    assert s.files == files[1:]
    s.stamp_angle.setValue(30)
    s.pages_choice.setCurrentIndex(2)
    s.sw.setValue(0.25)
    s.sx.setValue(0.4)
    s.sy.setValue(0.6)
    s.file_list.setCurrentRow(1)
    s.individual.setChecked(True)
    s.sx.setValue(0.7)
    s.sy.setValue(0.3)
    out = root / "pictures"
    s.out_edit.setText(str(out))
    s.apply_all()
    assert s.worker and s.worker.wait(30000)
    app.processEvents()
    for path, center in zip(files[1:], [(160, 360), (280, 180)]):
        with fitz.open(str(out / path.name)) as pdf:
            assert not pdf[0].get_images()
            check_colors(pdf[1], *center)
        with fitz.open(str(path)) as original:
            assert not original[1].get_images()
    s.clear()
    return {"angle": True, "different_positions": True, "last_page": True}


def check(root, fixtures, capture, timings_only):
    m.SETTINGS = QSettings(str(root / "prefs.ini"), QSettings.IniFormat)
    m.PRESETS_FILE = root / "presets.json"
    m.QMessageBox = Dialogs()
    app = QApplication.instance() or QApplication([])
    app.setQuitOnLastWindowClosed(False)
    win = m.Main()
    win.resize(1366, 700)
    win.show()
    QTest.qWaitForWindowExposed(win, 5000)
    QTest.qWait(75)
    result = {}

    def record(name, row):
        result[name] = row
        print(name, json.dumps(row), flush=True)
        assert not m.QMessageBox.errors, m.QMessageBox.errors

    try:
        scans, vector = fixtures
        record("tables", reader(app, win, vector, capture))
        record("scans", reader(app, win, scans, None))
        record("stamp", stamp(app, win, scans, root, capture))
        record("batch", batch(app, win, vector, root))
        if not timings_only:
            record("edits", edits(app, win, vector, root))
            record("pictures", image_checks(app, win, root))
    finally:
        win.close()
        if win.editor.doc is not None:
            win.editor.doc.close()
        if win.stamp.doc is not None:
            win.stamp.doc.close()
    return result


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--timings-only",
        action="store_true",
        help="Skip edit regressions when measuring an older version",
    )
    parser.add_argument("--results", type=Path)
    parser.add_argument("--capture", type=Path)
    parser.add_argument("--fixtures", type=Path)
    args = parser.parse_args()
    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp)
        if args.capture:
            args.capture.mkdir(parents=True, exist_ok=True)
        fixtures = dataset(args.fixtures or root / "fixtures")
        print("Qt", os.environ.get("QT_QPA_PLATFORM", "native"), sys.platform, m.__file__)
        report = check(root, fixtures, args.capture, args.timings_only)
        if args.results:
            args.results.write_text(json.dumps(report, indent=2), encoding="utf-8")
