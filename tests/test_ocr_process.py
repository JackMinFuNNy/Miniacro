"""Integration tests for the actual spawned OCR process and Qt event loop."""
import os
import time
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pymupdf as fitz
import pytest
from PySide6.QtCore import QTimer
from PySide6.QtTest import QTest

import Miniacro as m


def stalled(channel, *_):
    channel.send_bytes(b'["page",0]')
    time.sleep(120)


def crashed(channel, *_):
    channel.close()


@pytest.fixture
def editor(tmp_path, monkeypatch):
    app = m.QApplication.instance() or m.QApplication([])
    path = tmp_path / "source.pdf"
    with fitz.open() as pdf:
        for i in range(2):
            pdf.new_page(width=340, height=100).insert_text((20, 60), f"PAGE {i+1}", fontsize=30)
        pdf.save(path)
    e = m.EditorTab()
    e.resize(1280, 800)
    e.show()
    e.open_pdf(path)
    app.processEvents()
    e.errors = []
    monkeypatch.setattr(m.QMessageBox, "warning", lambda *args: e.errors.append(str(args[2])))
    yield e
    e.stop_ocr(None)
    e.doc.close()
    e.doc = None
    e.close()
    app.processEvents()


def wait_until(check):
    deadline = time.monotonic()+25
    while not check() and time.monotonic() < deadline:
        QTest.qWait(20)
    assert check()


def test_cancel_restart_and_timeout(editor, monkeypatch, tmp_path):
    e = editor
    monkeypatch.setattr(m, "run_ocr_process", stalled)
    pulses = []
    timer = QTimer(e)
    timer.timeout.connect(lambda: pulses.append(time.monotonic()))
    timer.start(20)
    e.ocr_button.click()
    assert e.ocr_panel.isVisible() and not e.ocr_button.isEnabled()
    wait_until(lambda: e.ocr_task.index == 0)
    QTest.qWait(180)
    assert len(pulses) >= 5 and not m.QApplication.overrideCursor()
    e.ocr_cancel.click()
    assert not e.ocr_task and e.ocr_button.isEnabled() and not e.ocr_words
    target = tmp_path / "cancelled.pdf"
    e.start_ocr([0, 1], "rus+eng", target=target)
    wait_until(lambda: e.ocr_task.index == 0)
    directory = Path(e.ocr_task.folder.name)
    e.ocr_task.last_progress -= m.OCR_TIMEOUT+1
    wait_until(lambda: not e.ocr_task)
    assert e.errors and "Нет ответа" in e.errors[-1]
    assert not directory.exists() and not target.exists()
    assert not e.ocr_panel.isVisible() and e.ocr_button.isEnabled()


def test_page_change_discards_pending_result(editor, monkeypatch):
    e = editor
    monkeypatch.setattr(m, "run_ocr_process", stalled)
    e.ocr_page()
    wait_until(lambda: e.ocr_task.process is not None)
    e.thumbs.setCurrentRow(1)
    wait_until(lambda: not e.ocr_task)
    assert not e.ocr_words and not e.errors
    monkeypatch.setattr(m, "run_ocr_process", crashed)
    e.ocr_page()
    wait_until(lambda: not e.ocr_task)
    assert e.errors and e.ocr_button.isEnabled()


def test_export_searchable(editor, tmp_path):
    try:
        m.ocr_data("eng")
    except RuntimeError:
        pytest.skip("Bundled language data tested in packaged builds")
    target = tmp_path / "поиск.pdf"
    editor.start_ocr([0, 1], "eng", target=target)
    wait_until(lambda: not editor.ocr_task)
    assert not editor.errors
    with fitz.open(target) as pdf:
        assert len(pdf) == 2 and all("PAGE" in page.get_text() for page in pdf)
