"""Bound the working set of the editor independently of process RSS."""
import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import Miniacro as m


def test_scroll_and_close(tmp_path):
    app = m.QApplication.instance() or m.QApplication([])
    editor = m.EditorTab()
    path = tmp_path / "long.pdf"
    with m.fitz.open() as pdf:
        for _ in range(320):
            pdf.new_page()
        pdf.save(path)
    editor.show()
    editor.thumbs.show()
    for _ in range(3):
        editor.open_pdf(path)
        app.processEvents()
        for row in (0, 170, 319, 50, 0):
            editor.thumbs.setCurrentRow(row)
            editor.thumbs.scrollToItem(editor.thumbs.item(row))
            app.processEvents()
            for _ in range(150):
                if not editor._pending_thumbs:
                    break
                editor.fill_thumbs()
            assert not editor.thumbs.item(row).icon().isNull()
            assert sum(not editor.thumbs.item(i).icon().isNull()
                       for i in range(320)) <= editor.THUMB_LIMIT
            assert editor._page_bytes <= 16 * 1024**2
        editor.undo_stack.append((object(), b"snapshot"))
        editor.redo_stack.append((object(), b"snapshot"))
        editor.draft_text = (b"draft", m.QPixmap(20, 20), [])
        editor.close_current()
        app.processEvents()
        assert editor.doc is editor.draft_text is None
        assert not editor._pages and editor._page_bytes == 0
        assert not editor._thumb_rows and not editor._pending_thumbs
        assert not editor.undo_stack and not editor.redo_stack
        assert not editor.scene.items() and not editor.thumbs.count()
    editor.close()


def test_completed_worker_releases_callback():
    worker = m.Worker(lambda _: None)
    worker.run()
    assert worker.fn is None
