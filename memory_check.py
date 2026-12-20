"""Measure resident memory across repeated editor sessions on Linux."""
import os
import tempfile
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
import Miniacro as m


def resident():
    return round(int(Path("/proc/self/statm").read_text().split()[1]) *
                 os.sysconf("SC_PAGE_SIZE") / 2**20, 1)


def run(cycles=30, pages=600):
    app = m.QApplication.instance() or m.QApplication([])
    editor = m.EditorTab()
    editor.show()
    editor.thumbs.show()
    with tempfile.TemporaryDirectory() as folder:
        path = Path(folder) / "memory.pdf"
        with m.fitz.open() as pdf:
            for i in range(pages):
                page = pdf.new_page()
                page.insert_text((30, 70), f"Document {i}")
                page.draw_rect((25, 30, 260, 100))
            pdf.save(path)
        print("cycle icons page_cache_MiB open_MiB closed_MiB", flush=True)
        for cycle in range(cycles):
            editor.open_pdf(path)
            app.processEvents()
            for row in (0, pages//2, pages-1, 0):
                editor.thumbs.setCurrentRow(row)
                editor.thumbs.scrollToItem(editor.thumbs.item(row))
                app.processEvents()
                while editor._pending_thumbs:
                    editor.fill_thumbs()
                assert not editor.thumbs.item(row).icon().isNull()
            icons = sum(not editor.thumbs.item(i).icon().isNull() for i in range(pages))
            cached = round(editor._page_bytes / 2**20, 1)
            opened = resident()
            editor.close_current()
            app.processEvents()
            assert editor.doc is None and not editor.scene.items() and not editor._pages
            print(cycle+1, icons, cached, opened, resident(), flush=True)
    editor.close()


if __name__ == "__main__":
    run()
