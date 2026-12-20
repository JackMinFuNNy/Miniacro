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

# Slow module loading simulates a child held up by a cold boot / antivirus.
if os.environ.get("MINIACRO_TEST_SLOW_OCR_BOOT") == "1":
    time.sleep(2)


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
    assert [w[1] for w in e.ocr_words] == ["PAGE", "2"]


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


def interrupted_message(channel, *_):
    # A worker may be suspended during a multi-write connection message.
    import struct
    channel.send_bytes(b'["page",0]')
    payload = b'["done",null]'
    os.write(channel.fileno(), struct.pack("!i", len(payload)) + payload[:1])
    time.sleep(2)
    os.write(channel.fileno(), payload[1:])
    channel.close()


@pytest.mark.skipif(os.name == "nt", reason="Windows uses message-mode named pipes")
def test_cancel_during_incomplete_worker_message(editor, monkeypatch):
    e = editor
    monkeypatch.setattr(m, "run_ocr_process", interrupted_message)
    e.ocr_page()
    started = time.monotonic()
    wait_until(lambda: e.ocr_task.index == 0)
    e.ocr_cancel.click()
    assert time.monotonic() - started < 1.8
    assert e.ocr_task is None and e.ocr_button.isEnabled()



def test_cancel_while_large_snapshot_worker_starts(editor, monkeypatch):
    e = editor
    monkeypatch.setattr(m, "run_ocr_process", stalled)
    monkeypatch.setenv("MINIACRO_TEST_SLOW_OCR_BOOT", "1")
    pix = fitz.Pixmap(fitz.csGRAY, 1024, 1024, os.urandom(1024 * 1024), False)
    e.doc[0].insert_image(e.doc[0].rect, pixmap=pix)
    assert e.doc.is_dirty
    e.ocr_page()
    started = time.monotonic()
    wait_until(lambda: e.ocr_task.process is not None)
    e.ocr_cancel.click()
    assert time.monotonic() - started < 1.8
    assert e.ocr_task is None and e.ocr_button.isEnabled()


def test_recognize_unsaved_bilingual_scan(editor, tmp_path):
    try:
        m.ocr_data("rus+eng")
    except RuntimeError:
        pytest.skip("Language data checked in the packaged desktop app")
    e = editor
    with fitz.open() as sample:
        page = sample.new_page(width=340, height=100)
        writer = fitz.TextWriter(page.rect)
        writer.append((20, 60), "ПРОТОКОЛ 12345", font=fitz.Font("cjk"), fontsize=24)
        writer.write_text(page)
        scan = page.get_pixmap(dpi=240)
    page = e.doc[0]
    page.add_redact_annot(page.rect)
    page.apply_redactions()
    page.insert_image(page.rect, pixmap=scan)
    assert e.doc.is_dirty and not page.get_text()
    e.ocr_page()
    wait_until(lambda: e.ocr_task is None)
    assert not e.errors
    assert [word for _, word, _ in e.ocr_words] == ["ПРОТОКОЛ", "12345"]
    assert e.has_ocr() and e.ocr_button.isEnabled()


def result_then_stalled(channel, *_):
    channel.send_bytes(b'["page",0]')
    channel.send_bytes(b'["words",[[[10,10,50,30],"12345",null]]]')
    channel.send_bytes(b'["done",null]')
    time.sleep(120)


def test_publish_result_without_waiting_for_worker_shutdown(editor, monkeypatch):
    e = editor
    monkeypatch.setattr(m, "run_ocr_process", result_then_stalled)
    e.ocr_page()
    wait_until(lambda: e.ocr_task is None or e.ocr_task.complete)
    QTest.qWait(500)
    assert e.ocr_task is None and e.ocr_button.isEnabled()
    assert [word for _, word, _ in e.ocr_words] == ["12345"]
    assert e.has_ocr() and not e.errors


def crash_on_pdf(channel, source, *args):
    if isinstance(source, str):
        os._exit(17)
    m.run_ocr_process(channel, source, *args)


def test_retry_crash_from_snapshot(editor, monkeypatch):
    try:
        m.ocr_data("eng")
    except RuntimeError:
        pytest.skip("No English OCR data")
    monkeypatch.setattr(m, "run_ocr_process", crash_on_pdf)
    editor.start_ocr([0], "eng")
    wait_until(lambda: not editor.ocr_task)
    assert not editor.errors
    assert "PAGE" in [w[1] for w in editor.ocr_words]


def narrow_path_worker(*args):
    original = fitz.Page.get_textpage_ocr

    def recognize(page, **kwargs):
        if not kwargs["tessdata"].isascii():
            raise RuntimeError("Tesseract language initialisation failed")
        return original(page, **kwargs)

    fitz.Page.get_textpage_ocr = recognize
    m.run_ocr_process(*args)


def test_long_unicode_model_path(editor, tmp_path, monkeypatch):
    import shutil
    try:
        models = Path(m.ocr_data("rus+eng"))
    except RuntimeError:
        pytest.skip("Bundled data checked by desktop build")
    root = tmp_path / ("Языки распознавания " * 4 + "OCR") / "tessdata"
    root.mkdir(parents=True)
    for code in ("rus", "eng"):
        shutil.copyfile(models / (code + ".traineddata"), root / (code + ".traineddata"))
    monkeypatch.setenv("TESSDATA_PREFIX", str(root))
    monkeypatch.setattr(m, "run_ocr_process", narrow_path_worker)
    editor.ocr_page()
    wait_until(lambda: not editor.ocr_task)
    assert not editor.errors
    assert "1" in [w[1] for w in editor.ocr_words]
