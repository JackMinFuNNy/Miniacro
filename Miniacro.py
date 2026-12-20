#!/usr/bin/env python3
"""MiniAcro — PDF-комбайн.
Вкладки: редактор PDF, пакетные операции, конвертация.
Зависимости:
    pip install PySide6 PyMuPDF
    # опционально: pip install pdf2docx docx2pdf Pillow
    # для DOCX -> PDF без MS Office нужен LibreOffice
Для запуска из исходников рекомендуется Python 3.12 и pip install -r requirements.txt.
Проверка целостности без запуска окна:
    python Miniacro.py --selftest
"""
from __future__ import annotations

import csv
import itertools
import json
import logging
import math
import os
import platform
import queue
import re
import shutil
import subprocess  # nosec B404 # explicit LibreOffice integration, no shell
import sys
import tempfile
import threading
import time
import uuid
from collections import OrderedDict
from contextlib import contextmanager, chdir
from datetime import datetime
from pathlib import Path

# В оконном приложении Windows потоки могут отсутствовать, в том числе у библиотек.
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w", encoding="utf-8")  # noqa: SIM115 - process lifetime
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w", encoding="utf-8")  # noqa: SIM115 - process lifetime

import pymupdf as fitz
from PySide6.QtCore import (
    QBuffer,
    QIODevice,
    QMarginsF,
    QPointF,
    QSettings,
    QSize,
    QSizeF,
    QStandardPaths,
    Qt,
    QThread,
    QTimer,
    Signal,
)
from PySide6.QtGui import (
    QColor,
    QFont,
    QFontMetricsF,
    QIcon,
    QImage,
    QKeySequence,
    QPageSize,
    QPainter,
    QPdfWriter,
    QPen,
    QPixmap,
    QShortcut,
    QTransform,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QBoxLayout,
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFileDialog,
    QFontComboBox,
    QFormLayout,
    QGraphicsItem,
    QGraphicsPixmapItem,
    QGraphicsScene,
    QGraphicsView,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMenu,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QSizePolicy,
    QSpinBox,
    QSplitter,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

PDF_EXT = {".pdf"}
DOC_EXT = {".docx", ".doc", ".rtf", ".odt"}
IMG_EXT = {".jpg", ".jpeg", ".png", ".tif", ".tiff", ".heic", ".webp"}
PRESETS_FILE = Path.home() / ".mini.acro_stamps.json"
SETTINGS = QSettings("MiniAcro", "MiniAcro")
MM = 72.0 / 25.4
LOG = logging.getLogger(__name__)


def default_output(name: str) -> Path:
    # При запуске из Finder текущей папкой может оказаться корень диска.
    docs = QStandardPaths.writableLocation(QStandardPaths.DocumentsLocation)
    return (Path(docs) if docs else Path.home()) / "MiniAcro" / name


def fmt_size(n: int) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024:
            return f"{n:.1f} {unit}" if unit != "B" else f"{n} B"
        n /= 1024
    return f"{n:.1f} TB"


def iter_files(src: Path, exts: set[str], recursive: bool = True) -> list[Path]:
    """Сбор файлов. Нечитаемые папки/файлы пропускаются, а не роняют скан."""
    if src.is_file():
        return [src] if src.suffix.lower() in exts else []
    out: list[Path] = []
    try:
        it = src.rglob("*") if recursive else src.glob("*")
        for p in it:
            try:
                if (p.is_file() and p.suffix.lower() in exts
                        and not p.name.startswith("~$")):
                    out.append(p)
            except OSError:
                continue
    except OSError:
        pass
    return sorted(out)


ILLEGAL = re.compile(r'[\\/:*?"<>|\x00-\x1f]')
RESERVED = {"CON", "PRN", "AUX", "NUL",
            *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}


def sanitize(stem: str, limit: int = 120) -> str:
    stem = re.sub(r"\s+", " ", ILLEGAL.sub("_", stem)).strip(" .")
    if stem.split(".")[0].upper() in RESERVED:
        stem = "_" + stem
    return stem[:limit].rstrip(" .") or "unnamed"


_RU = "абвгдеёжзийклмнопрстуфхцчшщъыьэюя"
_EN = ["a", "b", "v", "g", "d", "e", "yo", "zh", "z", "i", "y", "k", "l", "m", "n",
       "o", "p", "r", "s", "t", "u", "f", "kh", "ts", "ch", "sh", "shch", "", "y",
       "", "e", "yu", "ya"]
TRANS = {r: e for r, e in zip(_RU, _EN)}
TRANS.update({r.upper(): e.capitalize() for r, e in list(TRANS.items()) if e})


def translit(s: str) -> str:
    return "".join(TRANS.get(c, c) for c in s)


def get_exif_date(p: Path) -> str:
    """Дата съёмки из EXIF. Только для картинок — PDF не трогаем."""
    if p.suffix.lower() not in IMG_EXT:
        return ""
    try:
        from PIL import Image
        with Image.open(str(p)) as img:
            exif = img.getexif()
            if 36867 in exif:
                return str(exif[36867]).replace(":", "-").replace(" ", "_")[:19]
            if 306 in exif:
                return str(exif[306]).replace(":", "-").replace(" ", "_")[:19]
    except Exception:
        LOG.debug("EXIF metadata unavailable", exc_info=True)
    return ""


def make_transparent_png(src: str, opacity: float) -> str | None:
    """Временный PNG с приглушённой альфой. Нужен Pillow; иначе None."""
    try:
        from PIL import Image
        with Image.open(src) as src_im:
            img = src_im.convert("RGBA")
        alpha = img.getchannel("A").point(lambda a: int(a * opacity))
        img.putalpha(alpha)
        tmp = Path(tempfile.gettempdir()) / f"__wmi_{uuid.uuid4().hex}.png"
        img.save(str(tmp), "PNG")
        return str(tmp)
    except Exception:
        LOG.debug("Optional operation failed; using fallback", exc_info=True)
        return None


def image_ratio(path: str) -> float:
    """Высота/ширина картинки. Потокобезопасно (без QPixmap)."""
    try:
        from PIL import Image
        with Image.open(path) as im:
            return im.height / max(1, im.width)
    except Exception:
        LOG.debug("Pillow image size unavailable; trying MuPDF", exc_info=True)
    pix = None
    try:
        pix = fitz.Pixmap(path)
        return pix.height / max(1, pix.width)
    except Exception:
        LOG.debug("Optional operation failed; using fallback", exc_info=True)
        return 1.0
    finally:
        pix = None


def text_width(text: str, size: float, font: str | None) -> float:
    """Ширина текста в pt. Для кириллицы нужен TTF, иначе оценка приблизительна."""
    if font:
        try:
            return fitz.Font(fontfile=font).text_length(text, fontsize=size)
        except Exception:
            LOG.debug("Custom font metrics unavailable; using fallback", exc_info=True)
    try:
        return fitz.get_text_length(text, fontname="helv", fontsize=size)
    except Exception:
        LOG.debug("Optional operation failed; using fallback", exc_info=True)
        return len(text) * size * 0.5


def pdf_fields(p: Path) -> tuple[str, str, str]:
    if p.suffix.lower() != ".pdf":
        return "", "", ""
    d = None
    try:
        d = fitz.open(str(p))
        n = len(d)
        title = ((d.metadata or {}).get("title") or "").strip()
        head = ""
        if n:
            head = next((l.strip() for l in d[0].get_text().splitlines() if l.strip()), "")
        return str(n), title, head[:60]
    except Exception:
        LOG.debug("Optional operation failed; using fallback", exc_info=True)
        return "", "", ""
    finally:
        if d is not None:
            try:
                d.close()
            except Exception:
                LOG.warning("Failed to close PDF after reading metadata", exc_info=True)


def office_environment():
    env = os.environ.copy()
    if getattr(sys, "frozen", False):
        # Внешнему LibreOffice нужны системные библиотеки, а не копии Qt из сборки.
        for key in ("LD_LIBRARY_PATH", "DYLD_LIBRARY_PATH"):
            original = env.get(key + "_ORIG")
            if original:
                env[key] = original
            else:
                env.pop(key, None)
        for key in ("QT_PLUGIN_PATH", "QT_QPA_PLATFORM_PLUGIN_PATH", "QML2_IMPORT_PATH"):
            env.pop(key, None)
    return env


def find_soffice() -> str | None:
    saved = SETTINGS.value("office/executable", "")
    if saved and Path(saved).is_file() and os.access(saved, os.X_OK):
        return saved
    if sys.platform == "win32":
        import winreg
        for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
            for key in (r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\soffice.exe",
                        r"SOFTWARE\LibreOffice\UNO\InstallPath"):
                try:
                    with winreg.OpenKey(hive, key) as entry:
                        value = winreg.QueryValueEx(entry, "")[0]
                    location = Path(os.path.expandvars(value.strip('"')))
                    candidate = location / "soffice.exe" if location.is_dir() else location
                    if candidate.name.lower() == "soffice.exe" and candidate.is_file():
                        return str(candidate)
                except OSError:
                    continue
        for name in ("ProgramW6432", "ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
            if not os.environ.get(name):
                continue
            root = Path(os.environ[name])
            for directory in (root, root / "Programs"):
                exe = directory / "LibreOffice" / "program" / "soffice.exe"
                if exe.is_file():
                    return str(exe)
    for c in ("soffice", "libreoffice"):
        if w := shutil.which(c):
            return w
    for c in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice",
              str(Path.home() / "Applications/LibreOffice.app/Contents/MacOS/soffice"),
              "/snap/bin/libreoffice", "/usr/lib/libreoffice/program/soffice"):
        if Path(c).exists():
            return c
    return None


def find_font() -> str | None:
    for c in (r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\segoeui.ttf",
              "/System/Library/Fonts/Supplemental/Arial.ttf",
              "/Library/Fonts/Arial.ttf",
              "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
              "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
              "/usr/share/fonts/TTF/DejaVuSans.ttf",
              "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf",
              "/usr/share/fonts/dejavu-sans-fonts/DejaVuSans.ttf",
              "/usr/share/fonts/google-noto/NotoSans-Regular.ttf",
              "/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf"):
        if Path(c).exists():
            return c
    return None


def has_non_ascii(s: str) -> bool:
    return any(ord(c) > 127 for c in s)


def qpixmap(page: fitz.Page, zoom: float) -> QPixmap:
    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
    # RGB32 owns its buffer: convert once while the MuPDF pixmap is alive.
    # This avoids copying RGB888 before the conversion required by Qt.
    img = QImage(pix.samples_mv, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
    return QPixmap.fromImage(img.convertToFormat(QImage.Format_RGB32))


def parse_ranges(s: str, n: int) -> list[list[int]]:
    out = []
    for part in re.split(r"[,;]", s):
        part = part.strip()
        if not part:
            continue
        try:
            if "-" in part:
                a, b = (t.strip() for t in part.split("-", 1))
                a, b = int(a), int(b)
            else:
                a = b = int(part)
        except ValueError:
            raise ValueError(f"Не число в диапазоне: {part}")
        if a > b:
            a, b = b, a
        if not (1 <= a <= b <= n):
            raise ValueError(f"Диапазон вне документа: {part}")
        out.append(list(range(a - 1, b)))
    if not out:
        raise ValueError("Не указано ни одного диапазона")
    return out


class FileDialogGuard:
    _depth = 0

    def __enter__(self):
        FileDialogGuard._depth += 1
        return self

    def __exit__(self, *exc):
        FileDialogGuard._depth -= 1


def dialog_open() -> bool:
    return FileDialogGuard._depth > 0


def last_dir(key: str) -> str:
    v = SETTINGS.value(f"dir/{key}", "")
    return v if v and Path(v).exists() else ""


def remember_dir(key: str, path: str | Path):
    p = Path(path)
    d = p if p.is_dir() else p.parent
    if d.exists():
        SETTINGS.setValue(f"dir/{key}", str(d))


DARK_QSS = """
QWidget { background-color: #2b2b2b; color: #e0e0e0; }
QMainWindow, QDialog { background-color: #2b2b2b; }
QPushButton { background-color: #3c3f41; color: #e0e0e0;
    border: 1px solid #555; border-radius: 3px; padding: 4px 10px; }
QPushButton:hover { background-color: #4b4f52; }
QPushButton:pressed { background-color: #353839; }
QPushButton:disabled { background-color: #333; color: #777; }
QPushButton:checked { background-color: #4b6eaf; }
QLineEdit, QTextEdit, QPlainTextEdit, QListWidget, QTableWidget, QComboBox,
QSpinBox, QDoubleSpinBox {
    background-color: #3c3f41; color: #e0e0e0; border: 1px solid #555; }
QLineEdit:focus, QTextEdit:focus, QComboBox:focus, QSpinBox:focus,
QDoubleSpinBox:focus { border: 1px solid #4b6eaf; }
QTabWidget::pane { border: 1px solid #555; background: #2b2b2b; }
QTabBar::tab { background: #3c3f41; color: #e0e0e0; padding: 6px 12px;
    border: 1px solid #555; }
QTabBar::tab:selected { background: #4b6eaf; color: #fff; }
QTabBar::tab:hover:!selected { background: #4b4f52; }
QHeaderView::section { background-color: #3c3f41; color: #e0e0e0;
    border: 1px solid #555; padding: 4px; }
QListWidget::item:selected, QTableWidget::item:selected {
    background-color: #4b6eaf; color: #fff; }
QGroupBox { border: 1px solid #555; border-radius: 3px; margin-top: 8px;
    padding-top: 6px; }
QGroupBox::title { subcontrol-origin: margin; left: 8px; padding: 0 4px; }
QProgressBar { border: 1px solid #555; border-radius: 3px; text-align: center;
    background: #3c3f41; }
QProgressBar::chunk { background-color: #4b6eaf; }
QStatusBar { background: #232323; color: #ccc; }
QCheckBox::indicator, QRadioButton::indicator { width: 14px; height: 14px; }
QCheckBox::indicator:unchecked { background: #3c3f41; border: 1px solid #555; }
QCheckBox::indicator:checked { background: #4b6eaf; border: 1px solid #4b6eaf; }
QScrollBar:vertical { background: #2b2b2b; width: 12px; }
QScrollBar::handle:vertical { background: #555; border-radius: 3px; min-height: 20px; }
QScrollBar::handle:vertical:hover { background: #666; }
QScrollBar:horizontal { background: #2b2b2b; height: 12px; }
QScrollBar::handle:horizontal { background: #555; border-radius: 3px; min-width: 20px; }
QScrollBar::add-line, QScrollBar::sub-line { background: none; }
"""


PRO_QSS = """
QWidget {font-size:13px; color:#192537;}
QMainWindow, QDialog, QTabWidget::pane, QStackedWidget {background:#f5f7fa; border:0;}
QTabWidget#workspace {background:#142137;}
QTabWidget#workspace::tab-bar {alignment:left;}
QTabWidget#workspace::pane {border-top:1px solid #142137;}
QTabBar#sections::tab {padding:12px 20px; background:#142137; color:#c8d3e2; font-weight:600; border-bottom:3px solid #142137;}
QTabBar#sections::tab:selected {background:#253954; color:white; border-bottom-color:#79a6ff;}
QTabBar#sections::tab:hover {background:#304668;}
QLabel#brand {background:#142137; color:white; font-size:18px; font-weight:bold; padding:0 24px;}
QListWidget#documents::item {padding:7px 5px;}
QListWidget#documents::item:selected {background:#d9e6ff;color:#1547bd;font-weight:600;}
QWidget#files {background:#e5eaf1;}
QWidget#bar, QWidget#properties, QWidget#bottom {background:white;}
QLabel#heading {font-weight:600; font-size:15px;}
QLabel#secondary {color:#59687c; font-size:12px;}
QPushButton, QComboBox, QLineEdit, QSpinBox, QDoubleSpinBox {background:white; border:1px solid #cfd7e2; padding:5px 8px; border-radius:4px; min-height:17px;}
QPushButton:hover, QPushButton:checked, QListWidget::item:selected, QTableWidget::item:selected {background:#e9f0ff; color:#234dc0;}
QPushButton:pressed {background:#cfdefa;}
QPushButton:disabled {color:#8794a7; background:#eef1f6;}
QPushButton#primary:enabled {background:#285be5; color:white; border-color:#285be5; font-weight:600;}
QPushButton#primary:hover {background:#1947bb;}
QPushButton#danger {color:#b0393e;}
QListWidget, QTableWidget, QTextEdit {background:white; border:1px solid #dae1eb; alternate-background-color:#f6f8fc; selection-color:#234dc0; selection-background-color:#e9f0ff;}
QListWidget::item {padding:3px;}
QHeaderView::section {background:#e9eef5; padding:7px; border:0; color:#43536a; font-weight:600;}
QGroupBox {background:white; border:1px solid #d7dee7; margin-top:12px; padding-top:12px;}
QGroupBox::title {subcontrol-origin:margin; left:12px; font-weight:600;}
QGraphicsView {border:none;}
QMenu {background:white; border:1px solid #ccd6e2;}
QMenu::item {padding:7px 22px;}
QMenu::item:selected {background:#e9f0ff;}
QStatusBar {background:#edf1f7;}
QStatusBar::item {border:0;}
"""


def apply_theme(app: QApplication, dark: bool):
    app.setStyle("Fusion")
    theme = DARK_QSS + """
        QTabBar#sections::tab {padding:12px 20px;}
        QLabel#brand {font-size:18px;font-weight:bold;padding:0 24px;}
        QPushButton#primary:enabled {background:#285be5;color:white;}
        """ if dark else PRO_QSS
    hover, ink, edge, down = (
        ("#245491", "#ffffff", "#87caff", "#143a70") if dark else
        ("#c7e2ff", "#082f68", "#2675d6", "#96c7fc")
    )
    popup, foreground = ("#202c40", "#f0f5ff") if dark else ("#ffffff", "#17263c")
    app.setStyleSheet(theme + f"""
        QComboBox#operation {{combobox-popup: 0; min-height: 22px; max-height: 26px;}}
        QComboBox#operation QAbstractItemView {{
            background: {popup}; color: {foreground}; selection-background-color: #235ac1;
            selection-color: white; border: 1px solid {edge}; outline: none;
        }}
        QComboBox#operation QAbstractItemView::item {{height: 30px; padding: 0 8px;}}
        QComboBox#operation QAbstractItemView::item:selected {{
            background: #235ac1; color: white;
        }}
        QPushButton:enabled:hover, QToolButton:enabled:hover,
        QComboBox:enabled:hover, QCheckBox:enabled:hover, QRadioButton:enabled:hover {{
            background: {hover}; color: {ink}; border-color: {edge};
        }}
        QPushButton:enabled:checked:hover {{
            background: #2456a3; color: white; border-color: #84cbff;
        }}
        QPushButton#primary:enabled:hover {{
            background: #103ba5; color: white; border-color: #80caff;
        }}
        QPushButton#danger:enabled:hover {{
            background: #ba293b; color: white; border-color: #ff91a1;
        }}
        QPushButton:enabled:pressed, QToolButton:enabled:pressed,
        QPushButton:enabled:checked:pressed {{
            background: {down}; color: {ink}; border-color: {edge};
        }}
        QPushButton#primary:enabled:pressed {{background: #082775; color: white;}}
        QPushButton#danger:enabled:pressed {{background: #86162a; color: white;}}
        QTabBar#sections::tab:enabled:hover, QTabBar::tab:enabled:hover {{
            background: #28578e; color: white; border-bottom-color: #9cdaff;
        }}
        QMenu::item:enabled:selected, QMenuBar::item:enabled:selected,
        QComboBox QAbstractItemView::item:hover, QListWidget::item:enabled:hover {{
            background: {hover}; color: {ink};
        }}
        QSpinBox::up-button:hover, QSpinBox::down-button:hover,
        QDoubleSpinBox::up-button:hover, QDoubleSpinBox::down-button:hover {{
            background-color: {hover};
        }}
    """)


def color_swatch(button, color):
    # Keep the sample visible while the button follows the global hover style.
    sample = QPixmap(18, 18)
    sample.fill(color)
    painter = QPainter(sample)
    painter.setPen(QColor("#8493a5"))
    painter.drawRect(0, 0, 17, 17)
    painter.end()
    button.setIcon(QIcon(sample))


def build_plan(files, template, pattern, repl, prefix, suffix, case, tr, start):
    plan, taken = [], set()
    sources = {p.resolve() for p in files}
    need_exif = "{exif_date}" in template
    need_pdf = any(k in template for k in ("{pages}", "{title}", "{head}"))
    for i, p in enumerate(files, start):
        try:
            st = p.stat()
        except OSError:
            raise ValueError(f"Файл недоступен (удалён или перемещён): {p}")
        stem = p.stem
        if pattern:
            stem = re.sub(pattern, repl, stem)
        if template:
            f = {"name": stem, "i": i, "ext": p.suffix.lstrip("."),
                 "parent": p.parent.name,
                 "date": datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d")}
            if need_exif:
                f["exif_date"] = get_exif_date(p)
            if need_pdf:
                f["pages"], f["title"], f["head"] = pdf_fields(p)
            try:
                stem = template.format_map(f)
            except (KeyError, ValueError, IndexError) as e:
                raise ValueError(f"Ошибка в шаблоне: {e}")
        stem = f"{prefix}{stem}{suffix}"
        if case == "lower":
            stem = stem.lower()
        elif case == "upper":
            stem = stem.upper()
        if tr:
            stem = translit(stem)
        stem = sanitize(stem)
        dst = p.with_name(stem + p.suffix.lower())
        k = 1
        while dst in taken or (dst.exists() and dst.resolve() not in sources):
            dst = p.with_name(f"{stem}_{k}{p.suffix.lower()}")
            k += 1
        taken.add(dst)
        if str(dst) != str(p):
            plan.append((p, dst))
    return plan


def _move_new(src: Path, dst: Path):
    # Резервируем имя без перезаписи чужого файла (rename на POSIX затирает цель).
    with dst.open("xb"):
        pass
    try:
        src.replace(dst)
    except OSError:
        dst.unlink(missing_ok=True)
        raise


def apply_plan(plan, log: Path | None):
    """Две фазы для цепочек и обмена именами, в том числе при откате."""
    plan = list(plan)
    sources = {src for src, _ in plan}
    targets = {dst for _, dst in plan}
    if len(sources) != len(plan) or len(targets) != len(plan):
        raise ValueError("Повторяющиеся пути в плане переименования")
    if log is not None and log in sources | targets:
        raise ValueError("Имя журнала совпадает с именем файла")
    for src, dst in plan:
        if not src.is_file() or src.is_symlink() or src.parent != dst.parent:
            raise ValueError(f"Недоступный файл или неверный путь: {src}")
        if os.path.lexists(dst) and dst not in sources:
            raise FileExistsError(f"Имя уже занято: {dst}")
    staged = []
    moved = []
    created = False
    try:
        if log is not None:
            log.parent.mkdir(parents=True, exist_ok=True)
            with log.open("x", newline="", encoding="utf-8-sig") as f:
                created = True
                writer = csv.writer(f)
                writer.writerow(["old", "new", "file_id"])
                for src, dst in plan:
                    writer.writerow([src.absolute(), dst.absolute(), src.stat().st_ino])
        for src, dst in plan:
            tmp = src.with_name(f".__tmp_{uuid.uuid4().hex}{src.suffix}")
            _move_new(src, tmp)
            staged.append((tmp, src, dst))
        for tmp, src, dst in staged:
            _move_new(tmp, dst)
            moved.append((tmp, src, dst))
    except Exception as exc:
        # Сначала освобождаем ВСЕ занятые исходные имена.
        errors = []
        for tmp, src, dst in reversed(moved):
            try:
                _move_new(dst, tmp)
            except OSError as err:
                errors.append(f"{dst} → {src}: {err}")
        for tmp, src, _ in staged:
            if tmp.exists():
                try:
                    _move_new(tmp, src)
                except OSError as err:
                    errors.append(f"{tmp} → {src}: {err}")
        if errors:
            raise RuntimeError(f"{exc}\nНеполный откат:\n" + "\n".join(errors)) from exc
        if created:
            log.unlink(missing_ok=True)
        raise


def undo_log(log: Path) -> tuple[int, int]:
    with log.open(newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        if not {"old", "new"}.issubset(reader.fieldnames or []):
            raise ValueError("Нужен журнал переименования со столбцами old и new.")
        rows = list(reader)
    plan = []
    for row in rows:
        if not row.get("new") or not row.get("old"):
            continue
        new, old = Path(row["new"]), Path(row["old"])
        if (new.parent != old.parent or not new.is_file() or new.is_symlink()
                or (row.get("file_id") and row["file_id"] != str(new.stat().st_ino))):
            continue
        plan.append((new, old))
    # Не трогаем цепочки, заканчивающиеся занятым именем.
    predecessors = {old: new for new, old in plan}
    sources = {new for new, old in plan}
    blocked = [old for old in predecessors if old not in sources and os.path.lexists(old)]
    while blocked:
        src = predecessors.pop(blocked.pop(), None)
        if src in sources:
            sources.remove(src)
            blocked.append(src)
    plan = [(new, old) for new, old in plan if new in sources]
    apply_plan(plan, None)
    return len(plan), len(rows) - len(plan)


def ocr_data(language):
    roots = [Path(__file__).resolve().parent / "tessdata"]
    if os.environ.get("TESSDATA_PREFIX"):
        roots.append(Path(os.environ["TESSDATA_PREFIX"]))
    roots.extend([Path("/usr/share/tesseract-ocr/5/tessdata"), Path("/opt/homebrew/share/tessdata"),
                  Path("/usr/local/share/tessdata"), Path(r"C:\Program Files\Tesseract-OCR\tessdata")])
    for root in roots:
        if all((root / (code+".traineddata")).is_file() for code in language.split("+")):
            return str(root)
    raise RuntimeError(f"Нет данных {language}. Распакуйте весь архив MiniAcro, включая папку tessdata.")


def unlock_copy(doc, password, target):
    if not doc.needs_pass:
        raise ValueError("Файл уже открывается без пароля.")
    if not password or not doc.authenticate(password):
        raise ValueError("Неверный пароль PDF.")
    with output_file(target) as tmp:
        doc.save(tmp, encryption=fitz.PDF_ENCRYPT_NONE, garbage=3, deflate=True)
        with fitz.open(tmp) as check:
            if check.needs_pass or len(check) != len(doc):
                raise ValueError("Не удалось проверить копию без пароля.")


def publish_conversion(tmp, target):
    try:
        tmp.replace(target)
        return target
    except PermissionError:
        if not target.is_file():
            raise
        for n in range(1, 101):
            copy = target.with_name(f"{target.stem} ({n}){target.suffix}")
            try:
                _move_new(tmp, copy)
                return copy
            except FileExistsError:
                continue
        raise


def conversion_error(error):
    if isinstance(error, FileNotFoundError):
        return f"Файл не найден: {error.filename or error}. Проверьте путь и установку конвертера."
    if isinstance(error, OSError) and error.errno == 28:
        return "Недостаточно места на диске для результата или временной копии."
    if getattr(error, "winerror", None) in (32, 33):
        return f"Файл занят: {error.filename or error}. Закройте его в другой программе и повторите."
    if getattr(error, "hresult", None) in (-2147024891, 0x80070005):
        return f"Word отказал в доступе. Проверьте права на документ и папку результата. {error}"
    if isinstance(error, PermissionError):
        return (f"Нет доступа к {error.filename or 'файлу'}. Закройте документ в Word или PDF-просмотрщике "
                "и выберите доступную папку результата.")
    return str(error)


OCR_TIMEOUT = 90


class OcrDisconnected(RuntimeError):
    """The worker exited without delivering a terminal message."""


def run_ocr_process(channel, source, rows, language, output, retry=False):
    """Own the MuPDF document in a separate process, including rasterization."""
    os.environ["OMP_THREAD_LIMIT"] = "2"
    os.environ["OMP_NUM_THREADS"] = "2"

    def send(kind, value):
        channel.send_bytes(json.dumps([kind, value], ensure_ascii=False).encode("utf-8"))

    def progress(index):
        send("page", index)
        return True

    try:
        # A dirty/protected snapshot is transferred after spawn, not pickled into
        # Process.start() on the GUI thread. It never needs an unlocked PDF on disk.
        if hasattr(source, "recv_bytes"):
            try:
                source_bytes = source.recv_bytes()
            finally:
                source.close()
            source = source_bytes
        doc = fitz.open(stream=source, filetype="pdf") if isinstance(source, bytes) else fitz.open(source)
        # Only the isolated worker changes directory. Python handles Unicode
        # paths on Windows, while the native OCR library gets a short ASCII path.
        if output:
            output = Path(output).resolve()
        models = Path(ocr_data(language)).resolve()
        os.environ["TESSDATA_PREFIX"] = "."
        with doc, chdir(models):
            if output:
                searchable_copy(doc, rows, output, language, progress, tessdata=".")
            else:
                progress(0)
                words = page_words(doc[rows[0]], language, max_dpi=180 if retry else 300, tessdata=".")
                for i in range(0, len(words), 64):
                    send("words", [(list(box), value, span) for box, value, span in words[i:i+64]])
        send("done", None)
    except (RuntimeError, ValueError, OSError, MemoryError, IndexError, EOFError, fitz.mupdf.FzErrorBase, TypeError) as exc:
        if "language initialisation failed" in str(exc).lower():
            send("error", f"Не удалось загрузить языки OCR ({language}). Проверьте файлы "
                 f".traineddata в папке {models}. Распакуйте весь архив в новую папку.")
        else:
            send("error", f"{type(exc).__name__}: {exc}")
    finally:
        channel.close()


class OcrTask:
    """Only the main process can publish an output file or update the editor."""
    def __init__(self, editor, rows, language, target, report):
        self.key = editor._revision, editor.thumbs.currentRow()
        self.target, self.report = target, report
        self.rows = rows
        self.language = language
        self.words = []
        self.index = -1
        self.started = self.last_progress = time.monotonic()
        self.process = self.reader = self.folder = self.output = None
        self.retry = False
        self.transport = None
        self.messages = queue.SimpleQueue()
        self.complete = False

    def start(self, editor):
        import multiprocessing
        ctx = multiprocessing.get_context("spawn")
        rows = self.rows
        if self.target:
            self.folder = tempfile.TemporaryDirectory(dir=self.target.parent)
            self.output = Path(self.folder.name) / "result.pdf"
        doc = editor.doc
        if not self.retry and doc.name and not doc.is_dirty and not editor._protected and Path(doc.name).is_file():
            source = str(Path(doc.name).resolve())
        elif not self.target:
            # Never write an unlocked copy of a protected page to disk.
            with fitz.open() as part:
                part.insert_pdf(doc, from_page=rows[0], to_page=rows[0])
                source = part.tobytes()
            rows = [0]
        else:
            source = Path(self.folder.name) / "input.pdf"
            doc.save(source)
        self.reader, writer = ctx.Pipe(duplex=False)
        source_reader = source_writer = None
        snapshot = None
        try:
            if isinstance(source, bytes):
                snapshot = source
                source_reader, source_writer = ctx.Pipe(duplex=False)
                source = source_reader
            self.process = ctx.Process(target=run_ocr_process,
                                       args=(writer, source, rows, self.language, self.output, self.retry),
                                       daemon=True)
            self.process.start()
        except (OSError, RuntimeError, ValueError):
            if source_writer:
                source_writer.close()
            raise
        finally:
            writer.close()
            if source_reader:
                source_reader.close()
        # Neither sending the snapshot nor receiving a partially available
        # message may block Qt's timer (Connection.poll only promises readability,
        # not that an entire message is ready).
        self.transport = threading.Thread(target=self.transfer,
                                          args=(source_writer, snapshot), daemon=True)
        try:
            self.transport.start()
        except RuntimeError:
            if source_writer:
                source_writer.close()
            self.transport = None
            raise

    def transfer(self, sender, snapshot):
        """Own blocking pipe I/O; no MuPDF or Qt objects are used here."""
        try:
            if sender:
                try:
                    sender.send_bytes(snapshot)
                finally:
                    sender.close()
                del snapshot
            while True:
                message = json.loads(self.reader.recv_bytes())
                self.messages.put(message)
                if message[0] in ("done", "error"):
                    break
        except EOFError:
            self.messages.put(("disconnect", "Процесс OCR завершился без результата."))
        except OSError as exc:
            self.messages.put(("disconnect", str(exc)))
        except (ValueError, MemoryError) as exc:
            self.messages.put(("error", f"Ошибка передачи данных OCR: {exc}"))
        finally:
            self.reader.close()

    def poll(self):
        for _ in range(16):
            if self.complete:
                break
            try:
                kind, value = self.messages.get_nowait()
            except queue.Empty:
                break
            self.last_progress = time.monotonic()
            if kind == "page":
                self.index = value
            elif kind == "words":
                for box, word, span in value:
                    if span:
                        span["dir"] = tuple(span["dir"])
                    self.words.append((fitz.Rect(box), word, span))
            elif kind == "disconnect":
                self.process.join(timeout=.05)
                code = self.process.exitcode
                phase = "запуск" if self.index < 0 else "обработка страницы"
                raise OcrDisconnected(f"{value} Этап — {phase}. Код выхода — {code}.")
            elif kind == "error":
                raise RuntimeError(value)
            elif kind == "done":
                self.complete = True
        # "done" is sent after the document is closed and all results are ready.
        # Frozen worker teardown can stall independently of successful OCR.
        if self.complete:
            if not self.process.is_alive() and self.process.exitcode:
                raise RuntimeError(f"Процесс OCR завершился с кодом {self.process.exitcode}.")
            return True
        if time.monotonic()-self.last_progress >= OCR_TIMEOUT:
            raise TimeoutError(f"Нет ответа от OCR {OCR_TIMEOUT} с. Обработка остановлена.")
        return False

    def close(self):
        if self.process and self.process.pid is not None:
            if self.complete:
                self.process.join(timeout=.1)
            if self.process.is_alive():
                self.process.kill()
            self.process.join(timeout=1)
            if not self.process.is_alive():
                self.process.close()
        if self.transport:
            self.transport.join(timeout=.2)
            # If it is still unwinding from cancellation, it closes its own pipe.
        elif self.reader:
            self.reader.close()
        if self.folder:
            self.folder.cleanup()


def page_words(page, language=None, *, max_dpi=300, tessdata=None):
    """Return display-independent boxes; never identify a word by its string alone."""
    if language:
        dpi = min(max_dpi, int(72*math.sqrt(10_000_000/max(1., page.rect.get_area()))))
        if dpi < 1:
            raise ValueError("Слишком большой формат страницы для OCR.")
        layer = page.get_textpage_ocr(language=language, dpi=dpi,
                                      full=True, tessdata=tessdata or ocr_data(language))
        native = page_words(page)
        indexed = {}
        for record in native:
            indexed.setdefault(record[1], []).append(record)
        result = []
        for word in page.get_text("words", textpage=layer):
            if not word[4].strip():
                continue
            box = fitz.Rect(word[:4])
            same = [w for w in indexed.get(word[4], ()) if w[0].contains(
                    fitz.Point((box.x0+box.x1)/2, (box.y0+box.y1)/2)) and "GlyphLess" not in w[2]["font"]]
            result.append(same[0] if len(same) == 1 else (box, word[4], None))
        return result
    result = []
    for block in page.get_text("rawdict", flags=0)["blocks"]:
        for line in block.get("lines", []):
            for span in line["spans"]:
                chars = span.pop("chars")
                span["dir"] = line["dir"]
                token = []
                for char in [*chars, None]:
                    if char and not char["c"].isspace():
                        token.append(char)
                    elif token:
                        box = fitz.Rect(token[0]["bbox"])
                        for letter in token[1:]:
                            box |= fitz.Rect(letter["bbox"])
                        result.append((box, "".join(c["c"] for c in token), span))
                        token = []
    return result


def change_word(page, word, value, words):
    box, _, span = word
    if not value.strip() or len(value) > 500 or not value.isprintable():
        raise ValueError("Введите слово или число без переноса строки.")
    if span and span["dir"] != (1., 0.):
        raise ValueError("Поворот текста не поддерживается. Используйте замазку и надпись.")
    if any(page.annots(types=[fitz.PDF_ANNOT_REDACT])):
        raise ValueError("Сначала подтвердите или уберите области удаления.")
    if span and "GlyphLess" in span["font"]:
        raise ValueError("Это скрытый текстовый слой скана. Нажмите OCR и выберите число на изображении.")
    if not span and page.rotation:
        raise ValueError("Для замены на скане сначала выровняйте поворот страницы.")
    font, resource, data, fallback = replacement_font(page, span or {"font": "OCR"}, value)
    if not all(font.has_glyph(ord(c)) for c in value):
        raise ValueError("В шрифте отсутствуют нужные символы.")
    # Inset horizontal edges to avoid deleting adjacent glyphs because of rounding.
    dx = min(.4, box.width/8)
    dy = box.height*.28
    inner = box + (dx, dy, -dx, -dy)
    right = page.rect.width if not page.rotation else (page.rect*page.derotation_matrix).x1
    for other in words:
        if other is word:
            continue
        rect = other[0]
        if inner.intersects(rect):
            raise ValueError("На этом месте несколько текстовых слоёв. Выберите слово через OCR.")
        if rect.x0 >= box.x1 and rect.y0 < inner.y1 and rect.y1 > inner.y0:
            right = min(right, rect.x0-1)
    if span:
        y = span["origin"][1]
        size = span["size"]
        color = tuple(c/255 for c in fitz.sRGB_to_rgb(span["color"]))
        for drawing in page.get_drawings():
            rect = drawing["rect"]
            if rect.y0 < y < rect.y1:
                for edge in (rect.x0, rect.x1):
                    if edge >= box.x1:
                        right = min(right, edge-1)
    else:
        size = box.height/.76
        color = (0, 0, 0)
        right = min(right, box.x1+1)
    available = min(max(box.width, right-box.x0), box.width*1.6)
    size = min(size, available/max(.001, font.text_length(value, fontsize=1)))
    if size < 3 or (span and size < span["size"]*.65):
        raise ValueError("Не хватает места. Дважды нажмите на строку для переноса слов.")
    if not span:
        y = box.y1 - max(0., (box.height-size*.76)/2)
    page.add_redact_annot(inner if span else box, fill=False if span else (1, 1, 1), cross_out=False)
    if span:
        rewrite_base_text(page)
    else:
        page.apply_redactions(images=2, graphics=0, text=0)
    if data:
        page.insert_font(fontname=resource, fontbuffer=data)
    page.insert_text((box.x0, y), value, fontname=resource, fontsize=size, color=color)
    return font.name, fallback, size


def replacement_font(page, span, text):
    name = span["font"].split("+")[-1]
    def key(value):
        return re.sub("[^a-z0-9]", "", value.split("+")[-1].lower()).removesuffix("regular").removesuffix("book")

    for ref, _, _, base, _, *_ in page.get_fonts(full=True):
        if key(base) != key(name):
            continue
        try:
            data = page.parent.extract_font(ref)[3]
            if data:
                font = fitz.Font(fontbuffer=data)
                if all(font.has_glyph(ord(c)) for c in text):
                    return font, "MAFont"+str(ref), data, False
            elif name in fitz.Base14_fontnames and text.isascii():
                return fitz.Font(name), name, None, False
        except (RuntimeError, ValueError):
            LOG.debug("Cannot reuse font", exc_info=True)
    path = find_font()
    if path:
        data = Path(path).read_bytes()
        return fitz.Font(fontbuffer=data), "MAFallback", data, True
    return fitz.Font("helv"), "helv", None, True


def output_dir(parent, field):
    try:
        if not field.text().strip():
            raise ValueError("Укажи папку для результата.")
        out = Path(field.text().strip()).expanduser()
        out.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryFile(dir=out):
            pass
        remember_dir("out", out)
        return out
    except (ValueError, OSError, RuntimeError) as exc:
        QMessageBox.warning(parent, "Папка результата", conversion_error(exc))
        return None


@contextmanager
def output_file(target: Path):
    """Публикуем результат только после успешной записи в той же файловой системе."""
    tmp = target.with_name(f".__tmp_{uuid.uuid4().hex}{target.suffix}")
    try:
        yield tmp
        if not tmp.stat().st_size:
            raise OSError(f"Пустой результат: {target.name}")
        tmp.replace(target)
    finally:
        tmp.unlink(missing_ok=True)


def publish_pdf(tmp: Path, target: Path):
    with fitz.open(str(tmp)) as pdf:
        if not pdf.is_pdf or not len(pdf) or pdf.is_repaired:
            raise ValueError(f"Некорректный PDF: {tmp.name}")
    return publish_conversion(tmp, target)


def _save_as(doc: fitz.Document, target, **kw):
    with output_file(Path(target)) as tmp:
        doc.save(str(tmp), **kw)
        doc.close()


def insert_text_best(page: fitz.Page, pt, text: str, size: int, color,
                     font: str | None) -> bool:
    kw = {"fontsize": size, "color": color, "rotate": page.rotation}
    if font:
        try:
            page.insert_text(pt, text, fontname="TT0", fontfile=font, **kw)
            return True
        except Exception:
            LOG.warning("Custom font insertion failed; using fallback", exc_info=True)
    if has_non_ascii(text):
        return False
    page.insert_text(pt, text, fontname="helv", **kw)
    return True


def draw_watermark(page: fitz.Page, text: str, size: int, opacity: float,
                   angle: int, color, font: str | None):
    pw, ph = page.rect.width, page.rect.height
    pivot = fitz.Point(pw / 2, ph / 2)
    tw = text_width(text, size, font)
    pt = fitz.Point(pw / 2 - tw / 2, ph / 2)
    if page.rotation:
        pivot *= page.derotation_matrix
        pt *= page.derotation_matrix
    rad = math.radians(angle)
    c, s = math.cos(rad), math.sin(rad)
    rot = fitz.Matrix(c, s, -s, c, 0, 0)
    morph = (pivot, rot)
    shape = page.new_shape()
    ok = False
    if font:
        try:
            shape.insert_text(pt, text, rotate=page.rotation, fontsize=size, fontname="TT0",
                              fontfile=font, color=color, morph=morph,
                              fill_opacity=opacity)
            ok = True
        except TypeError:
            try:
                shape.insert_text(pt, text, rotate=page.rotation, fontsize=size, fontname="TT0",
                                  fontfile=font, color=color, morph=morph)
                ok = True
            except Exception:
                LOG.debug("Optional operation failed; using fallback", exc_info=True)
                ok = False
        except Exception:
            LOG.debug("Optional operation failed; using fallback", exc_info=True)
            ok = False
    if not ok:
        try:
            shape.insert_text(pt, text, rotate=page.rotation, fontsize=size, fontname="helv",
                              color=color, morph=morph, fill_opacity=opacity)
        except TypeError:
            shape.insert_text(pt, text, rotate=page.rotation, fontsize=size, fontname="helv",
                              color=color, morph=morph)
    shape.finish(color=color, fill=color,
                 fill_opacity=opacity, stroke_opacity=opacity)
    shape.commit(overlay=True)


class Worker(QThread):
    progress = Signal(int, int)
    log = Signal(str)
    finished_ok = Signal(bool, str)
    result_count = Signal(int)

    def __init__(self, fn):
        super().__init__()
        self.fn = fn
        self._last_progress = 0.0

    def report_progress(self, current, total):
        # Не заставляем интерфейс перерисовывать индикатор для каждого мелкого PDF.
        now = time.monotonic()
        if current == total or now - self._last_progress >= 0.025:
            self.progress.emit(current, total)
            self._last_progress = now
            if current < total:
                time.sleep(0.001)

    def run(self):
        try:
            try:
                self.fn(self)
            finally:
                # A finished worker must not retain the batch inputs via its closure.
                self.fn = None
                fitz.TOOLS.store_shrink(100)
            if self.isInterruptionRequested():
                self.finished_ok.emit(True, "Прервано")
            else:
                self.finished_ok.emit(True, "Готово")
        except Exception as e:
            LOG.warning("Operation failed", exc_info=True)
            self.finished_ok.emit(False, f"{type(e).__name__}: {e}")


def picture_bytes(path):
    from PySide6.QtCore import QBuffer, QIODevice
    image = QImage(str(path))
    buf = QBuffer()
    buf.open(QIODevice.WriteOnly)
    if image.isNull() or not image.save(buf, "PNG"):
        raise ValueError("Не удалось прочитать изображение")
    return bytes(buf.data())


def angle_field():
    spin = QDoubleSpinBox()
    spin.setRange(-360, 360)
    spin.setDecimals(1)
    spin.setSuffix("°")
    spin.setToolTip("Угол картинки в градусах. Положительные значения поворачивают по часовой стрелке.")
    return spin


def put_picture(page, data, cx, cy, width, height, angle, vector=False):
    """Visible page coordinates in points. Rotate the PDF placement without resampling."""
    rotation = page.rotation
    center = fitz.Point(cx, cy) * page.derotation_matrix
    turn = (rotation - angle) % 360
    bounds = fitz.Rect(-width/2, -height/2, width/2, height/2) * fitz.Matrix(turn)
    rect = bounds + (center.x, center.y, center.x, center.y)
    if not rect.intersects(page.rect * page.derotation_matrix):
        raise ValueError("Картинка за пределами листа. Передвиньте её на страницу.")
    if not vector and not turn % 90:
        page.insert_image(rect, rotate=int(turn), stream=data, keep_proportion=False, overlay=True)
        return
    with (fitz.open(stream=data, filetype="pdf") if vector else fitz.open()) as layer:
        if not vector:
            sheet = layer.new_page(width=width, height=height)
            sheet.insert_image(sheet.rect, stream=data, keep_proportion=False)
        if rotation:
            page.set_rotation(0)
        try:
            page.show_pdf_page(rect, layer, 0, rotate=turn, keep_proportion=False, overlay=True)
        finally:
            if rotation:
                page.set_rotation(rotation)


def lettering(style):
    """Use one vector layout for both the preview and the saved PDF."""
    text, family, size, color = style[:4]
    if not 4 <= size <= 200 or len(text) > 20000 or not text.strip():
        raise ValueError("Проверьте размер и длину надписи")
    if sys.platform == "win32" and family.casefold() in {"sans", "sans-serif"}:
        family = "Arial"
    font = QFont(family)
    font.setPixelSize(size * 4)
    if len(style) >= 7:
        font.setBold(style[4])
        font.setItalic(style[5])
        font.setUnderline(style[6])
    metrics = QFontMetricsF(font)
    lines = text.splitlines()
    width = max(metrics.horizontalAdvance(line) for line in lines) + size * 4
    height = metrics.lineSpacing() * len(lines) + size * 2
    if max(width, height) > 22000 or width * height > 80000000:
        raise ValueError("Разбейте длинную надпись на несколько частей")
    buf = QBuffer()
    buf.open(QIODevice.WriteOnly)
    writer = QPdfWriter(buf)
    writer.setResolution(288)
    writer.setPageSize(QPageSize(QSizeF(math.ceil(width/4), math.ceil(height/4)),
                                 QPageSize.Point, "", QPageSize.ExactMatch))
    writer.setPageMargins(QMarginsF())
    painter = QPainter(writer)
    painter.setFont(font)
    painter.setPen(QColor(color))
    if len(style) >= 8:
        painter.setOpacity(style[7]/100)
    for n, line in enumerate(lines):
        painter.drawText(QPointF(size*2, size + metrics.ascent() + n*metrics.lineSpacing()), line)
    painter.end()
    del writer
    data = bytes(buf.data())
    baselines = [(size + metrics.ascent() + n*metrics.lineSpacing())/4 for n in range(len(lines))]
    return ensure_label_text(data, lines, baselines, size)


def ensure_label_text(data, lines, baselines, size):
    """Qt may export outlined glyphs. Preserve their appearance and restore search."""
    with fitz.open(stream=data, filetype="pdf") as doc:
        page = doc[0]
        if page.get_text().strip():
            return data
        if not page.get_drawings():
            raise ValueError("Шрифт не отобразился. Выберите другой шрифт.")
        path = find_font()
        font = fitz.Font(fontfile=path) if path else fitz.Font("helv")
        for line, y in zip(lines, baselines):
            if not line.strip():
                continue
            if any(not font.has_glyph(ord(c)) for c in line):
                raise ValueError("Нет шрифта для текстового слоя. Выберите другой шрифт.")
            x = size/2
            pt = min(size, (page.rect.width-x)/font.text_length(line, fontsize=1),
                     y/font.ascender, (page.rect.height-y)/-font.descender)
            page.insert_text((x, y), line, fontsize=pt, render_mode=3,
                             fontname="SearchText" if path else "helv", fontfile=path)
        if not page.get_text().strip():
            raise ValueError("Не удалось сохранить текстовый слой.")
        return doc.tobytes(deflate=True)


def remember_layer(page, x, y, w, h, angle, style, data, src=None):
    doc = page.parent
    ref = page.get_contents()[-1]
    pt = fitz.Point(x,y)*page.derotation_matrix
    record = [pt.x, pt.y, w, h, angle-page.rotation, style]
    doc.xref_set_key(ref, "MiniAcroV1", fitz.get_pdf_str(json.dumps(record)))
    if not style:
        if src is None:
            src = doc.get_new_xref()
            doc.update_object(src, "<<>>")
            doc.update_stream(src, data)
        doc.xref_set_key(ref, "MiniAcroSource", f"{src} 0 R")
    return src


def object_records(page):
    for ref in reversed(page.get_contents()):
        try:
            kind, value = page.parent.xref_get_key(ref, "MiniAcroV1")
            if kind != "string":
                continue
            x, y, w, h, angle, style = json.loads(value)
            if not all(math.isfinite(v) for v in (x,y,w,h,angle)) or not (0<w<=5700 and 0<h<=5700):
                continue
            pt = fitz.Point(x, y) * page.rotation_matrix
            yield ref, QPointF(pt.x, pt.y), w, h, (angle + page.rotation + 180)%360-180, style
        except (ValueError, TypeError, RuntimeError):
            continue


def detach(page, ref):
    refs = page.get_contents()
    if ref not in refs:
        raise ValueError("Объект больше не найден")
    page.parent.xref_set_key(page.xref, "Contents",
        "[" + " ".join(f"{r} 0 R" for r in refs if r != ref) + "]")


class ImageItem(QGraphicsPixmapItem):
    def itemChange(self, change, value):
        owner = getattr(self, "owner", None)
        if owner and change == QGraphicsItem.ItemPositionHasChanged:
            owner.status()
        return super().itemChange(change,value)

    def __init__(self, pm):
        super().__init__(pm)
        self.setFlags(QGraphicsItem.ItemIsMovable | QGraphicsItem.ItemIsSelectable)
        self.setZValue(10)


def page_detail(page, zoom, dpr, visible):
    """Render a page-local viewport, aligned to physical pixel boundaries."""
    import cv2
    import numpy as np

    scale = zoom*dpr
    left = max(0, math.floor(visible.left()*dpr)-4)
    top = max(0, math.floor(visible.top()*dpr)-4)
    right = min(math.ceil(page.rect.width*scale), math.ceil(visible.right()*dpr)+4)
    bottom = min(math.ceil(page.rect.height*scale), math.ceil(visible.bottom()*dpr)+4)
    area = (right-left)*(bottom-top)
    if right <= left or bottom <= top or area > 12_000_000:
        return None
    factor = 2 if area <= 1_800_000 else 1
    clip = fitz.Rect(left/scale, top/scale, right/scale, bottom/scale)
    matrix = fitz.Matrix(scale*factor, scale*factor)
    pix = page.get_pixmap(matrix=matrix, clip=clip, colorspace=fitz.csRGB, alpha=False)
    if not pix.width or not pix.height:
        return None
    x, y = pix.x/factor, pix.y/factor
    pixels = np.frombuffer(pix.samples_mv, dtype=np.uint8).reshape(pix.height, pix.width, 3)
    if factor == 2:
        if pix.height % 2 or pix.width % 2:
            pixels = cv2.copyMakeBorder(pixels, 0, pix.height % 2, 0, pix.width % 2,
                                        cv2.BORDER_REPLICATE)
        pixels = cv2.resize(pixels, None, fx=.5, fy=.5, interpolation=cv2.INTER_AREA)
    if area <= 5_000_000:
        strength = .65 if factor == 2 else .35
        blurred = cv2.GaussianBlur(pixels, (3, 3), .75)
        pixels = cv2.addWeighted(pixels, 1+strength, blurred, -strength, 0)
    qt = QImage(pixels.data, pixels.shape[1], pixels.shape[0], pixels.strides[0], QImage.Format_RGB888)
    result = QPixmap.fromImage(qt.convertToFormat(QImage.Format_RGB32))
    result.setDevicePixelRatio(dpr)
    return result, QPointF(x/dpr, y/dpr)


class DetailLayer:
    """Keep the fast page preview during navigation, refine only settled views."""
    def __init__(self, owner):
        self.owner = owner
        self.enabled = True
        self.timer = QTimer(owner)
        self.timer.setSingleShot(True)
        self.timer.timeout.connect(self.refresh)
        for bar in (owner.view.horizontalScrollBar(), owner.view.verticalScrollBar()):
            bar.valueChanged.connect(self.schedule)
            bar.rangeChanged.connect(self.schedule)
        owner.view.viewport_changed.connect(self.schedule)

    def schedule(self, *_):
        if self.enabled:
            self.timer.start(110)

    def clear(self):
        for item in self.owner.scene.items():
            if item.zValue() == 1.5:
                self.owner.scene.removeItem(item)

    def toggle(self, enabled):
        self.enabled = enabled
        self.clear()
        self.schedule()

    def refresh(self):
        owner = self.owner
        if not self.enabled or not owner.isVisible() or not owner.isEnabled():
            return
        if owner.doc is None or owner.doc.is_closed or getattr(owner, "edit_ref", None):
            return
        view = owner.view
        if not view.transform().isIdentity():
            return
        visible = view.mapToScene(view.viewport().rect()).boundingRect()
        self.clear()
        if isinstance(owner, EditorTab):
            row = owner.thumbs.currentRow()
            if row < 0 or not hasattr(owner, "page_bounds"):
                return
            pages = {row: owner.page_bounds, **owner.neighbors}
        else:
            pages = {i: item.sceneBoundingRect() for i, item in owner.rendered.items()}
        for index, bounds in pages.items():
            region = visible.intersected(bounds)
            if region.isEmpty() or not 0 <= index < len(owner.doc):
                continue
            region.translate(-bounds.topLeft())
            try:
                patch = page_detail(owner.doc[index], owner.zoom, view.devicePixelRatioF(), region)
                if patch:
                    pm, offset = patch
                    item = owner.scene.addPixmap(pm)
                    item.setShapeMode(QGraphicsPixmapItem.BoundingRectShape)
                    item.setPos(bounds.topLeft()+offset)
                    item.setZValue(1.5)
                    item.setAcceptedMouseButtons(Qt.NoButton)
            except Exception:
                LOG.warning("PDF detail render failed", exc_info=True)


class PageView(QGraphicsView):
    viewport_changed = Signal()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.viewport_changed.emit()

    clicked = Signal(QPointF)
    zoom_delta = Signal(int)
    dragged = Signal(QPointF)
    gesture = None
    owner = None

    def handles(self):
        item = next((i for i in self.scene().items() if i.zValue()==10), None)
        if item is None:
            return []
        r = item.boundingRect()
        pts = [item.mapToScene(p) for p in (r.topLeft(), r.topRight(), r.bottomRight(), r.bottomLeft())]
        mid = (pts[0]+pts[1])/2
        v = mid-item.pos()
        turn = mid + v * (26/max(.01, math.hypot(v.x(),v.y())))
        if not self.sceneRect().contains(turn):
            turn = (pts[2]+pts[3])/2 - (turn-mid)
        return pts + [turn, item.pos()]

    def drawForeground(self, painter, rect):
        pts = self.handles()
        if isinstance(self.owner, EditorTab) and self.owner.doc and hasattr(self.owner, "page_bounds"):
            self.owner.paint_tools(painter)
        if isinstance(self.owner, EditorTab) and self.owner.guides:
            painter.save()
            r = getattr(self.owner, "page_bounds", self.sceneRect())
            painter.setPen(QPen(QColor("#6680a8"), 0, Qt.DashLine))
            for fraction in (0.25, 0.5, 0.75):
                painter.drawLine(QPointF(r.width()*fraction, 0),
                                 QPointF(r.width()*fraction, r.height()))
                painter.drawLine(QPointF(0, r.height()*fraction),
                                 QPointF(r.width(), r.height()*fraction))
            painter.restore()
        if not pts:
            return
        painter.save()
        painter.setPen(QPen(QColor("#1665cc"), 1.6))
        painter.setBrush(QColor("white"))
        for i in range(4):
            painter.drawLine(pts[i], pts[(i+1)%4])
        for pt in pts[:4]:
            painter.drawEllipse(pt, 5, 5)
        painter.setBrush(QColor("#16a078"))
        painter.drawEllipse(pts[4], 7, 7)
        painter.restore()

    def mouseReleaseEvent(self, e):
        if e.button() == Qt.LeftButton and isinstance(self.owner, EditorTab) and self.owner.shape_mode:
            start = self.owner.shape_start
            pos = self.mapToScene(e.position().toPoint())
            if start is not None and self.owner.shape_mode == "redact":
                bounds = self.owner.page_bounds
                pos = QPointF(max(0., min(bounds.width(), pos.x())), max(0., min(bounds.height(), pos.y())))
            if start is not None and (pos-start*self.owner.zoom).manhattanLength() > 4:
                self.owner.cursor_pt = pos
                self.owner.shape_click(pos)
            return
        if e.button() == Qt.LeftButton and isinstance(self.owner, EditorTab) and self.owner.shape_drag:
            self.owner.drag_shape(self.mapToScene(e.position().toPoint()), True)
            return
        if self.gesture:
            self.gesture = None
            self.viewport().update()
            return
        super().mouseReleaseEvent(e)

    def mouseDoubleClickEvent(self, e):
        if isinstance(self.owner, EditorTab) and self.owner.word and self.owner.has_ocr():
            self.owner.word_input.setFocus()
            self.owner.word_input.selectAll()
            return
        if isinstance(self.owner, EditorTab) and self.owner.selected_shape:
            self.owner.shape_drag = self.owner.drag_points = None
            self.owner.edit_shape()
            return
        if isinstance(self.owner, EditorTab) and not self.owner.staged:
            self.owner.select_object(self.mapToScene(e.position().toPoint()))
        if isinstance(self.owner, EditorTab) and self.owner.staged and self.owner.style:
            self.owner.edit_text()
            return
        if isinstance(self.owner, EditorTab) and self.owner.doc and not self.owner.staged:
            self.owner.replace_text(self.mapToScene(e.position().toPoint()))
            return
        super().mouseDoubleClickEvent(e)

    def mouseMoveEvent(self, e):
        if isinstance(self.owner, EditorTab) and self.owner.shape_drag:
            self.owner.drag_shape(self.mapToScene(e.position().toPoint()))
            return
        if isinstance(self.owner, EditorTab) and (self.owner.shape_mode or self.owner.text_mode):
            self.owner.cursor_pt = self.mapToScene(e.position().toPoint())
            self.viewport().update()
            return
        if self.gesture:
            index, center, start, angle, width, height = self.gesture
            v = self.mapToScene(e.position().toPoint()) - center
            if index == 4:
                delta = math.degrees(math.atan2(v.y(),v.x())-math.atan2(start.y(),start.x()))
                self.turn.setValue((angle+delta+180)%360-180)
            else:
                inv = QTransform().rotate(-angle)
                a, b = inv.map(start), inv.map(v)
                anchored = isinstance(self.owner, EditorTab)
                if anchored:
                    b = (a+b)/2
                if self.free_size():
                    self.width_spin.setValue(width * max(.01,b.x()/a.x()))
                    self.height_spin.setValue(height * max(.01,b.y()/a.y()))
                else:
                    scale = QPointF.dotProduct(a,b)/max(.001,QPointF.dotProduct(a,a))
                    self.width_spin.setValue(width * max(.01, scale))
                if anchored and self.owner.staged:
                    opposite = self.handles()[(index+2)%4]
                    self.owner.staged.setPos(self.owner.staged.pos() + (center-start) - opposite)
            self.viewport().update()
            return
        if e.buttons() & Qt.LeftButton:
            self.dragged.emit(self.mapToScene(e.position().toPoint()))
        super().mouseMoveEvent(e)

    def mousePressEvent(self, e):
        if e.button() == Qt.LeftButton:
            pos = self.mapToScene(e.position().toPoint())
            if isinstance(self.owner, EditorTab) and self.owner.flow:
                if self.owner.activate_neighbor(pos):
                    return
                if self.owner.doc and not self.owner.page_bounds.contains(pos):
                    return
            if isinstance(self.owner, EditorTab) and self.owner.shape_mode:
                self.owner.cursor_pt = pos
                self.owner.canvas_click(pos)
                return
            if isinstance(self.owner, EditorTab) and self.owner.pick_replacement(pos):
                e.accept()
                return
            pts = self.handles()
            for i, p in enumerate(pts[:5]):
                if (pos-p).manhattanLength() <= 13:
                    self.gesture = (i, pts[5], p-pts[5], self.turn.value(),
                                    self.width_spin.value(), self.height_spin.value())
                    return
            if (isinstance(self.owner, EditorTab) and not self.owner.text_mode
                    and self.owner.select_object(pos)):
                return
            if isinstance(self.owner, EditorTab) and self.owner.begin_shape_drag(pos):
                return
            self.clicked.emit(pos)
        super().mousePressEvent(e)

    def wheelEvent(self, e):
        delta = e.angleDelta().y() or e.pixelDelta().y()
        if e.modifiers() & Qt.ControlModifier and delta:
            self.zoom_delta.emit(1 if delta > 0 else -1)
            e.accept()
        elif isinstance(self.owner, EditorTab) and self.owner.doc and delta:
            bar = self.verticalScrollBar()
            direction = 1 if delta < 0 else -1
            if self.owner.flow and not self.owner.staged:
                super().wheelEvent(e)
                self.owner.activate_neighbor(self.mapToScene(self.viewport().rect().center()))
                return
            if (direction > 0 and bar.value() == bar.maximum()
                    or direction < 0 and bar.value() == bar.minimum()):
                old = self.owner.thumbs.currentRow()
                self.owner.step_page(direction)
                if old != self.owner.thumbs.currentRow():
                    bar.setValue(bar.minimum() if direction > 0 else bar.maximum())
                e.accept()
            else:
                super().wheelEvent(e)
        else:
            super().wheelEvent(e)


def opacity_field():
    spin = QSpinBox()
    spin.setRange(1, 100)
    spin.setSuffix(" %")
    spin.setValue(100)
    return spin


class TextDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Вставить текст")
        self.color = QColor(0, 0, 0)
        lay = QFormLayout(self)
        self.txt = QTextEdit("Текст")
        self.txt.setFixedHeight(90)
        self.size = QSpinBox()
        self.size.setRange(4, 200)
        self.size.setValue(14)
        self.cbtn = QPushButton("Выбрать цвет")
        self.cbtn.setToolTip("Выбрать цвет надписи")
        color_swatch(self.cbtn, self.color)
        self.cbtn.clicked.connect(self.pick)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Ok).setText("Применить")
        bb.button(QDialogButtonBox.Cancel).setText("Отмена")
        bb.button(QDialogButtonBox.Ok).setToolTip("Вставить надпись")
        bb.button(QDialogButtonBox.Cancel).setToolTip("Закрыть без вставки")
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addRow("Текст:", self.txt)
        self.family = QFontComboBox()
        lay.addRow("Шрифт:", self.family)
        lay.addRow("Кегль:", self.size)
        lay.addRow("Цвет:", self.cbtn)
        self.opacity = opacity_field()
        lay.addRow("Непрозрачность:", self.opacity)
        formats = QHBoxLayout()
        self.formats = [QCheckBox(label) for label in ("Жирный", "Курсив", "Подчёркнутый")]
        for checkbox in self.formats:
            formats.addWidget(checkbox)
        lay.addRow("Начертание:", formats)
        lay.addRow(bb)

    def pick(self):
        c = QColorDialog.getColor(self.color, self)
        if c.isValid():
            self.color = c
            color_swatch(self.cbtn, c)


class PageInfo(QLabel):
    """Длинное имя не растягивает окно. Полный текст виден при наведении."""

    def __init__(self):
        super().__init__()
        self.setTextFormat(Qt.PlainText)
        self.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        self.setText("Файл не открыт")

    def setText(self, text):
        self.setToolTip(text)
        super().setText(self.fontMetrics().elidedText(text, Qt.ElideMiddle, self.width()))

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.setText(self.toolTip())


def draw_pdf_shape(page, kind, start, end, color, width, opacity=1.):
    """Add native vector paths, independent of display zoom."""
    if abs(end-start) < .01:
        raise ValueError("Укажите две разные точки")
    if kind not in {"line", "rect", "oval", "arrow"}:
        raise ValueError("Неизвестная фигура")
    if kind in {"line", "arrow"}:
        shape = page.new_shape()
        shape.draw_line(start, end)
        if kind == "arrow":
            angle = math.atan2(end.y-start.y, end.x-start.x)
            length = min(12, abs(end-start)/3)
            for offset in (-.5, .5):
                tip = fitz.Point(end.x-length*math.cos(angle+offset),
                                 end.y-length*math.sin(angle+offset))
                shape.draw_line(tip, end)
        shape.finish(color=color, width=width, closePath=False, stroke_opacity=opacity)
        shape.commit()
    else:
        rect = fitz.Rect(start, end)
        rect.normalize()
        if rect.is_empty:
            raise ValueError("Фигура имеет нулевой размер")
        (page.draw_rect if kind == "rect" else page.draw_oval)(rect, color=color, width=width, stroke_opacity=opacity)

    ref = page.get_contents()[-1]
    record = [kind, list(start), list(end), list(color), width, opacity]
    page.parent.xref_set_key(ref, "MiniAcroShape", fitz.get_pdf_str(json.dumps(record)))


def rewrite_base_text(page):
    # MuPDF coalesces streams during redaction. Preserve independent MiniAcro layers.
    doc = page.parent
    layers = {record[0] for record in shape_records(page)}
    layers.update(record[0] for record in object_records(page))
    refs = page.get_contents()
    if layers:
        resources = doc.xref_get_key(page.xref, "Resources")[1]
        doc.xref_set_key(page.xref, "Contents",
                         "[" + " ".join(f"{r} 0 R" for r in refs if r not in layers) + "]")
    page.apply_redactions(images=0, graphics=0, text=0)
    if layers:
        if resources != "null":
            doc.xref_set_key(page.xref, "Resources", resources)
        merged = page.get_contents() + [r for r in refs if r in layers]
        doc.xref_set_key(page.xref, "Contents", "[" + " ".join(f"{r} 0 R" for r in merged) + "]")


def text_group(page, pos):
    """Only join consecutive, identically styled lines in a single PDF block."""
    blocks = page.get_text("dict", flags=0)["blocks"]
    hits = [(block, line, span) for block in blocks for line in block.get("lines", [])
            for span in line["spans"] if pos in fitz.Rect(span["bbox"])]
    if not hits or page.rotation:
        raise ValueError("Выберите горизонтальный текст на неповёрнутой странице.")
    block, line, span = min(hits, key=lambda hit: abs(hit[2]["origin"][1]-pos.y-hit[2]["size"]*.3))
    if line["dir"] != (1., 0.):
        raise ValueError("Редактирование наклонного текста не поддерживается.")
    lines = block["lines"]
    group = [span]
    if all(len(item["spans"]) == 1 and item["dir"] == (1., 0.) for item in lines):
        parts = [item["spans"][0] for item in lines]
        if all(all(item[k] == span[k] for k in ("font", "size", "color", "flags"))
               and abs(item["origin"][0]-span["origin"][0]) < 1 for item in parts) and all(
                .9*span["size"] <= b["origin"][1]-a["origin"][1] <= 1.65*span["size"]
                for a, b in itertools.pairwise(parts)):
            group = parts
    others = [fitz.Rect(s["bbox"]) for b in blocks for ln in b.get("lines", [])
              for s in ln["spans"] if all(s is not member for member in group)]
    return group, others


def reflow_text(page, pos, value):
    group, others = text_group(page, pos)
    if not value.strip() or len(value) > 8000 or any(not c.isprintable() and c != "\n" for c in value):
        raise ValueError("Введите печатный текст до 8000 символов.")
    source = group[0]
    boxes = [fitz.Rect(s["bbox"]) for s in group]
    if any(box.intersects(other) for other in others for box in boxes):
        raise ValueError("Исходный текст пересекается с соседней строкой.")
    x, y = source["origin"]
    size = source["size"]
    step = (group[-1]["origin"][1]-y)/(len(group)-1) if len(group)>1 else size*1.35
    font, resource, data, fallback = replacement_font(page, source, value.replace("\n", " "))
    if any(not font.has_glyph(ord(c)) for c in value if c != "\n"):
        raise ValueError("В шрифте отсутствуют символы.")
    right = page.rect.x1 - 2
    bottom = page.rect.y1
    original = fitz.Rect(boxes[0])
    for box in boxes[1:]:
        original |= box
    if len(group) > 1:
        right = min(right, original.x1 + 1)
    for box in others:
        if box.x0 >= original.x1 and box.y0 < original.y1 and box.y1 > original.y0:
            right = min(right, box.x0-1)
    obstacles = []
    for drawing in page.get_drawings():
        for segment in drawing["items"]:
            if segment[0] == "re":
                box = segment[1]
                if box.contains(original):
                    right, bottom = min(right, box.x1-1), min(bottom, box.y1-1)
                else:
                    obstacles.append(box)
            elif segment[0] == "l":
                a, b = segment[1:3]
                edge = fitz.Rect(a, b).normalize() + (-.5, -.5, .5, .5)
                if edge.x0 >= original.x1 and edge.y0 < original.y1 and edge.y1 > original.y0:
                    right = min(right, edge.x0-1)
                obstacles.append(edge)
    obstacles.extend(fitz.Rect(im["bbox"]) for im in page.get_image_info())
    lines = []
    space = font.text_length(" ", fontsize=size)
    for paragraph in value.split("\n"):
        line, width = "", 0.
        for word in paragraph.split(" "):
            length = font.text_length(word, fontsize=size)
            if length > right-x:
                raise ValueError("Слово не помещается. Добавьте перенос.")
            if line and width+space+length > right-x:
                lines.append(line)
                line, width = "", 0.
            width += length + (space if line else 0)
            line += (" " if line else "") + word
        lines.append(line)
    region = fitz.Rect(original)
    for i, line in enumerate(lines):
        baseline = y+i*step
        box = fitz.Rect(x, baseline-size*font.ascender, x+font.text_length(line, fontsize=size),
                        baseline-size*font.descender)
        if box.y1 > bottom or box.y0 < 0 or any(box.intersects(b) for b in others+obstacles):
            raise ValueError("Не хватает места до соседнего текста, рисунка или границы таблицы.")
        region |= box
    if any(page.annots(types=[fitz.PDF_ANNOT_REDACT])):
        raise ValueError("На странице есть неподтверждённое скрытие текста.")
    for _, center, w, h, angle, _ in object_records(page):
        outline = fitz.Rect(-w/2, -h/2, w/2, h/2) * fitz.Matrix(angle)
        outline += (center.x(), center.y(), center.x(), center.y())
        if region.intersects(outline):
            raise ValueError("Область занята объектом MiniAcro. Сначала переместите его.")
    for box in boxes:
        page.add_redact_annot(box, fill=False, cross_out=False)
    rewrite_base_text(page)
    if data:
        page.insert_font(fontname=resource, fontbuffer=data)
    rgb = tuple(c/255 for c in fitz.sRGB_to_rgb(source["color"]))
    for i, line in enumerate(lines):
        if line:
            page.insert_text((x, y+i*step), line, fontsize=size, fontname=resource, color=rgb)
    return region, font.name, fallback


def replace_simple_span(page, old, new, position=None):
    """Replace exactly one complete, unrotated span without altering graphics."""
    if not new.isprintable() or not old or page.rotation:
        raise ValueError("Поддерживается простая неповёрнутая строка без переносов.")
    spans = [(line, span) for block in page.get_text("dict")["blocks"]
             for line in block.get("lines", []) for span in line["spans"]]
    hits = [(line, span) for line, span in spans if old in span["text"] and (position is None or position in fitz.Rect(span["bbox"]))]
    if len(hits) != 1 or (position is None and hits[0][1]["text"].count(old) != 1):
        raise ValueError("Фрагмент должен встречаться на странице один раз.")
    line, span = hits[0]
    start = span["text"].find(old)
    if span["text"].count(old) > 1:
        raw = [item for block in page.get_text("rawdict", flags=0)["blocks"]
               for ln in block.get("lines", []) for item in ln["spans"]
               if item["bbox"] == span["bbox"]]
        if len(raw) != 1:
            raise ValueError("Не удалось определить границы фрагмента.")
        chars = raw[0]["chars"]
        offsets = [match.start() for match in re.finditer(re.escape(old), span["text"])
                   if any(position in fitz.Rect(c["bbox"])
                          for c in chars[match.start():match.end()])]
        if len(offsets) != 1:
            raise ValueError("Нажмите в середину нужного фрагмента.")
        start = offsets[0]
    new = span["text"][:start] + new + span["text"][start+len(old):]
    rect = fitz.Rect(span["bbox"])
    if line["dir"] != (1.0, 0.0):
        raise ValueError("Сложная строка не поддерживается.")
    if any(other is not span and rect.intersects(fitz.Rect(other["bbox"]))
           for _, other in spans):
        raise ValueError("Строка пересекается с другим текстом.")
    font, resource, data, substituted = replacement_font(page, span, new)
    if any(not font.has_glyph(ord(char)) for char in new):
        raise ValueError("В выбранном шрифте отсутствуют символы.")
    limit = page.rect.x1
    for _, other in spans:
        box = fitz.Rect(other["bbox"])
        if box.x0 >= rect.x1 and box.y0 < rect.y1 and box.y1 > rect.y0:
            limit = min(limit, box.x0-1)
    for drawing in page.get_drawings():
        for segment in drawing["items"]:
            if segment[0] == "l":
                a, b = segment[1:3]
                if abs(a.x-b.x) < .1 and a.x >= rect.x1 and min(a.y,b.y) < rect.y1 and max(a.y,b.y) > rect.y0:
                    limit = min(limit, a.x-1)
            elif segment[0] == "re" and segment[1].contains(rect):
                limit = min(limit, segment[1].x1-1)
    available = max(rect.width, limit-span["origin"][0])
    size = min(span["size"], available/max(.001, font.text_length(new, fontsize=1)))
    if size < .7*span["size"]:
        raise ValueError("Строка упрётся в соседний текст или границу. Разделите надпись.")
    if any(page.annots(types=[fitz.PDF_ANNOT_REDACT])):
        raise ValueError("Страница содержит неподтверждённое скрытие текста.")
    page.add_redact_annot(rect, fill=False, cross_out=False)
    rewrite_base_text(page)
    color = fitz.sRGB_to_rgb(span["color"])
    if data:
        page.insert_font(fontname=resource, fontbuffer=data)
    page.insert_text(span["origin"], new, fontsize=size, fontname=resource,
                     color=tuple(c/255 for c in color))
    return substituted, size, font.name


def replace_unique_image(doc, row, ref, data, *, shared=False):
    # MuPDF replaces an xref throughout the document. Refuse shared resources.
    occurrences = 0
    for page in doc:
        occurrences += sum(info["xref"] == ref for info in page.get_image_info(xrefs=True))
        if occurrences > 1 and not shared:
            raise ValueError("Изображение используется несколько раз в PDF.")
    if not occurrences or not any(info["xref"] == ref for info in doc[row].get_image_info(xrefs=True)):
        raise ValueError("Изображение не найдено.")
    doc[row].replace_image(ref, stream=data)


def redact_region(page, start, end):
    rect = fitz.Rect(start, end)
    rect.normalize()
    if rect.is_empty or not (rect & (page.rect * page.derotation_matrix)):
        raise ValueError("Пустая область.")
    redact_boxes(page, [rect & (page.rect * page.derotation_matrix)])


def redact_boxes(page, boxes):
    if any(page.annots(types=[fitz.PDF_ANNOT_REDACT])):
        raise ValueError("Страница содержит другие неподтверждённые области удаления.")
    if not boxes:
        raise ValueError("Выделите область замазки.")
    for rect in boxes:
        page.add_redact_annot(rect, fill=(1, 1, 1), cross_out=False)
    # Keep crossing table borders outside the white patch.
    page.apply_redactions(images=2, graphics=1, text=0)


def whiteout_rows(scope, ranges, count):
    if scope == 0:
        return range(count)
    if scope == 1:
        return [0]
    if scope == 2:
        return [count-1]
    return sorted({i for group in parse_ranges(ranges, count) for i in group})


def whiteout_page(page, zones):
    # Store percentages in the visible orientation, including rotated crop boxes.
    bounds = page.rect
    boxes = []
    for x, y, right, bottom in zones:
        if not (0 <= x < right <= 1 and 0 <= y < bottom <= 1):
            raise ValueError("Область выходит за границы листа.")
        rect = fitz.Rect(x*bounds.width, y*bounds.height, right*bounds.width, bottom*bounds.height)
        boxes.append(rect * page.derotation_matrix)
    redact_boxes(page, boxes)


def whiteout_copy(doc, target, zones, scope, ranges, cancelled):
    if doc.needs_pass:
        raise ValueError("Сначала снимите пароль с копии документа.")
    rows = whiteout_rows(scope, ranges, len(doc))
    for row in rows:
        if cancelled():
            return False
        whiteout_page(doc[row], zones)
    with tempfile.TemporaryDirectory(dir=target.parent) as folder:
        tmp = Path(folder) / "copy.pdf"
        doc.save(tmp, garbage=4, deflate=True)
        with fitz.open(tmp) as check:
            if len(check) != len(doc) or check.is_repaired:
                raise ValueError("Ошибка проверки копии PDF.")
        if cancelled():
            return False
        _move_new(tmp, target)
    return True


def paint_whiteout(painter, rect, active=True):
    painter.save()
    pen = QPen(QColor("#c32844" if active else "#2360c6"), 2, Qt.DashLine)
    pen.setCosmetic(True)
    painter.setPen(pen)
    painter.setBrush(QColor(255, 195, 205, 125) if active else QColor(255, 255, 255, 195))
    painter.drawRect(rect.normalized())
    painter.restore()


class WhiteoutView(QGraphicsView):
    updated = Signal()

    def __init__(self):
        super().__init__()
        self.setScene(QGraphicsScene(self))
        self.start = self.end = None
        self.zones = []
        self.preview = False
        self.setMouseTracking(True)
        self.viewport().setCursor(Qt.CrossCursor)
        self.setRenderHint(QPainter.SmoothPixmapTransform)

    def point(self, event):
        p = self.mapToScene(event.position().toPoint())
        rect = self.sceneRect()
        return QPointF(max(0., min(rect.width(), p.x())), max(0., min(rect.height(), p.y())))

    def hit(self, point):
        w, h = self.sceneRect().width(), self.sceneRect().height()
        for i in reversed(range(len(self.zones))):
            x, y, right, bottom = self.zones[i]
            if x*w <= point.x() <= right*w and y*h <= point.y() <= bottom*h:
                return i
        return None

    def mousePressEvent(self, event):
        if self.preview or not self.scene().items() or not self.sceneRect().contains(
                self.mapToScene(event.position().toPoint())):
            return
        pos = self.point(event)
        index = self.hit(pos)
        if event.button() == Qt.RightButton and index is not None:
            del self.zones[index]
            self.updated.emit()
        elif event.button() == Qt.LeftButton:
            self.start = self.end = pos
            self.moving = index
            self.viewport().update()

    def shifted(self):
        x, y, right, bottom = self.zones[self.moving]
        w, h = self.sceneRect().width(), self.sceneRect().height()
        dx = max(-x, min(1-right, (self.end.x()-self.start.x())/w))
        dy = max(-y, min(1-bottom, (self.end.y()-self.start.y())/h))
        return x+dx, y+dy, right+dx, bottom+dy

    def mouseMoveEvent(self, event):
        if self.start is not None:
            self.end = self.point(event)
            self.viewport().update()
        elif not self.preview:
            over = self.hit(self.point(event)) is not None
            self.viewport().setCursor(Qt.SizeAllCursor if over else Qt.CrossCursor)

    def mouseReleaseEvent(self, event):
        if self.start is None or event.button() != Qt.LeftButton:
            return
        self.end = self.point(event)
        a, b = self.start, self.end
        w, h = self.sceneRect().width(), self.sceneRect().height()
        if self.moving is not None:
            self.zones[self.moving] = self.shifted()
        elif abs(a.x()-b.x()) >= 1 and abs(a.y()-b.y()) >= 1:
            self.zones.append((min(a.x(), b.x())/w, min(a.y(), b.y())/h,
                               max(a.x(), b.x())/w, max(a.y(), b.y())/h))
        self.start = self.end = self.moving = None
        self.updated.emit()

    def drawForeground(self, painter, rect):
        from PySide6.QtCore import QRectF
        if self.preview:
            return
        w, h = self.sceneRect().width(), self.sceneRect().height()
        for index, zone in enumerate(self.zones):
            moving = self.start is not None and self.moving == index
            x, y, right, bottom = self.shifted() if moving else zone
            paint_whiteout(painter, QRectF(x*w, y*h, (right-x)*w, (bottom-y)*h), moving)
        if self.start is not None and self.moving is None:
            paint_whiteout(painter, QRectF(self.start, self.end))


class WhiteoutDialog(QDialog):
    def __init__(self, parent, files, scope, ranges):
        super().__init__(parent)
        self.files, self.scope, self.ranges = files, scope, ranges
        self.common, self.custom = [], {}
        self.setWindowTitle("Замазка • выделите одну или несколько областей")
        self.resize(QSize(950, 820).boundedTo(self.screen().availableGeometry().size()-QSize(30, 60)))
        layout = QVBoxLayout(self)
        top = QHBoxLayout()
        layout.addLayout(top)
        self.file = QComboBox()
        self.file.setMinimumWidth(140)
        self.file.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
        self.file.addItems([f.name for f in files])
        top.addWidget(self.file, 1)
        self.number = QSpinBox()
        self.number.setPrefix("Стр. ")
        top.addWidget(self.number)
        self.zoom = QComboBox()
        self.zoom.addItems(["Весь лист", "По ширине", "150 %", "250 %"])
        top.addWidget(self.zoom)
        self.individual = QCheckBox("Отдельно для файла")
        self.individual.setToolTip("Скопировать общие области для этого PDF. Снимите отметку, чтобы вернуть общую разметку.")
        top.addWidget(self.individual)
        self.view = WhiteoutView()
        layout.addWidget(self.view, 1)
        self.note = QLabel()
        self.note.setWordWrap(True)
        layout.addWidget(self.note)
        controls = QHBoxLayout()
        layout.addLayout(controls)
        undo = QPushButton("Убрать последнюю")
        reset = QPushButton("Очистить")
        self.result = QCheckBox("Показать результат")
        for widget in (undo, reset, self.result):
            controls.addWidget(widget)
        controls.addStretch()
        cancel = QPushButton("Отмена")
        self.save = QPushButton(f"Создать копии ({len(files)})")
        self.save.setObjectName("primary")
        for button in (undo, reset, cancel, self.save):
            button.setAutoDefault(False)
        controls.addWidget(cancel)
        controls.addWidget(self.save)
        cancel.clicked.connect(self.reject)
        self.save.clicked.connect(self.accept)
        self.file.currentIndexChanged.connect(self.switch)
        self.number.valueChanged.connect(self.refresh_preview)
        self.zoom.currentIndexChanged.connect(self.refresh_preview)
        self.individual.toggled.connect(self.individual_mode)
        self.result.toggled.connect(self.refresh_preview)
        self.view.updated.connect(self.update_note)
        undo.clicked.connect(lambda: self.remove_zone(False))
        reset.clicked.connect(lambda: self.remove_zone(True))
        self.switch()

    def zones(self):
        return self.custom.get(self.file.currentIndex(), self.common)

    def switch(self):
        i = self.file.currentIndex()
        self.individual.blockSignals(True)
        self.individual.setChecked(i in self.custom)
        self.individual.blockSignals(False)
        self.file.setToolTip(str(self.files[i]))
        self.refresh_preview(first=True)

    def individual_mode(self, enabled):
        i = self.file.currentIndex()
        if enabled:
            self.custom[i] = list(self.common)
        else:
            self.custom.pop(i, None)
        self.refresh_preview()

    def remove_zone(self, all_zones):
        if self.zones():
            del self.zones()[0 if all_zones else -1:]
        if self.result.isChecked():
            self.result.setChecked(False)
        else:
            self.refresh_preview()

    def update_note(self):
        count = len(self.zones())
        self.view.zones = self.zones()
        self.view.viewport().update()
        ready = bool(self.common) or len(self.custom) == len(self.files)
        self.save.setEnabled(ready and all(self.custom.values()))
        self.result.setEnabled(bool(count))
        self.note.setText(f"Областей: {count}  •  " +
                          ("Отдельная разметка" if self.individual.isChecked() else "Общая разметка") +
                          ". Координаты пропорциональны листу. Перетащите область или удалите правой кнопкой.")

    def showEvent(self, event):
        super().showEvent(event)
        self.refresh_preview()

    def refresh_preview(self, *_args, first=False):
        view = self.view
        view.start = view.end = view.moving = None
        view.scene().clear()
        if not self.zones():
            self.result.blockSignals(True)
            self.result.setChecked(False)
            self.result.blockSignals(False)
        view.preview = self.result.isChecked()
        self.save.setEnabled(False)
        try:
            with fitz.open(self.files[self.file.currentIndex()]) as doc:
                if doc.needs_pass:
                    raise ValueError("Сначала снимите пароль с копии PDF.")
                rows = whiteout_rows(self.scope, self.ranges, len(doc))
                self.number.blockSignals(True)
                self.number.setRange(1, len(doc))
                if first:
                    self.number.setValue(rows[0]+1)
                self.number.blockSignals(False)
                row = self.number.value()-1
                page = doc[row]
                view.preview = self.result.isChecked() or row not in rows
                if self.result.isChecked() and self.zones() and row in rows:
                    whiteout_page(page, self.zones())
                w, h = page.rect.width, page.rect.height
                scale = min(3., math.sqrt(6_000_000/max(1., w*h)))
                item = view.scene().addPixmap(qpixmap(page, scale))
                item.setTransformationMode(Qt.SmoothTransformation)
                item.setScale(1/scale)
                view.setSceneRect(0, 0, w, h)
                view.resetTransform()
                zoom = self.zoom.currentIndex()
                if not zoom:
                    view.fitInView(view.sceneRect(), Qt.KeepAspectRatio)
                else:
                    factor = [1., (view.viewport().width()-24)/w, 1.5, 2.5][zoom]
                    view.scale(factor, factor)
                view.viewport().setCursor(Qt.ArrowCursor if view.preview else Qt.CrossCursor)
                self.update_note()
                if row not in rows:
                    self.note.setText("Эта страница не входит в выбранный диапазон.")
        except (OSError, RuntimeError, ValueError) as exc:
            self.note.setText(str(exc))





def searchable_copy(doc, rows, target, language, progress, *, recognize=None, tessdata=None):
    """Write one page at a time and publish only a complete, verified PDF."""
    with tempfile.TemporaryDirectory(dir=target.parent) as folder:
        scratch = Path(folder) / "ocr.pdf"
        with fitz.open() as output:
            for index, row in enumerate(rows):
                if not progress(index):
                    return False
                page = doc[row]
                scale = min(300/72, math.sqrt(12_000_000/max(1., page.rect.get_area())))
                pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
                dpi = max(1, round(scale*72))
                pix.set_dpi(dpi, dpi)
                data = recognize(pix, language) if recognize else pix.pdfocr_tobytes(language=language, tessdata=tessdata or ocr_data(language))
                del pix
                with fitz.open(stream=data, filetype="pdf") as layer:
                    if len(layer) != 1:
                        raise ValueError("Ошибка распознавания страницы")
                    dest = output.new_page(width=page.rect.width, height=page.rect.height)
                    dest.show_pdf_page(dest.rect, layer, 0, keep_proportion=False)
            if not progress(len(rows)):
                return False
            output.save(scratch, deflate=True)
        with fitz.open(scratch) as check:
            if len(check) != len(rows):
                raise ValueError("Не все страницы записаны")
        _move_new(scratch, target)
    return True


def difference_preview(first, second):
    from PIL import Image, ImageChops
    pages = [page for page in (first, second) if page is not None]
    width = max(p.rect.width for p in pages)
    height = max(p.rect.height for p in pages)
    scale = min(2, 1400/max(1, width, height))
    size = (math.ceil(width*scale), math.ceil(height*scale))

    def render(page):
        canvas = Image.new("RGB", size, "white")
        if page is not None:
            pm = page.get_pixmap(matrix=fitz.Matrix(scale, scale), colorspace=fitz.csRGB)
            canvas.paste(Image.frombytes("RGB", (pm.width, pm.height), pm.samples))
        return canvas

    a, b = render(first), render(second)
    red, green, blue = ImageChops.difference(a, b).split()
    mask = ImageChops.lighter(red, ImageChops.lighter(green, blue)).point(lambda x: min(255, x*4))
    overlay = Image.blend(b, Image.new("RGB", size, "white"), .45)
    overlay.paste((225, 22, 65), mask=mask)
    return a, b, overlay


def view_changes(parent, left, right, summary):
    dialog = QDialog(parent)
    dialog.setWindowTitle("Сравнение PDF")
    layout = QVBoxLayout(dialog)
    row = QHBoxLayout()
    page = QSpinBox()
    page.setRange(1, max(len(left), len(right)))
    mode = QComboBox()
    mode.addItems(["Различия выделены красным", "Открытый PDF", "Второй PDF"])
    row.addWidget(QLabel("Страница"))
    row.addWidget(page)
    row.addWidget(mode)
    layout.addLayout(row)
    scene = QGraphicsScene(dialog)
    view = QGraphicsView(scene)
    view.setDragMode(QGraphicsView.ScrollHandDrag)
    view.setRenderHint(QPainter.SmoothPixmapTransform)
    layout.addWidget(view, 1)
    report = QTextEdit()
    report.setReadOnly(True)
    report.setMaximumHeight(105)
    report.setPlainText("\n".join(summary) or "В сводке различий нет.")
    layout.addWidget(report)

    def update():
        index = page.value()-1
        images = difference_preview(*(d[index] if index < len(d) else None for d in (left, right)))
        image = images[(mode.currentIndex()+2)%3]
        scene.clear()
        pix = QImage(image.tobytes(), image.width, image.height, image.width*3, QImage.Format_RGB888).copy()
        scene.addPixmap(QPixmap.fromImage(pix))
        scene.setSceneRect(0, 0, image.width, image.height)
        view.fitInView(scene.sceneRect(), Qt.KeepAspectRatio)

    page.valueChanged.connect(update)
    mode.currentIndexChanged.connect(update)
    dialog.resize(850, 820)
    dialog.show()
    update()
    dialog.exec()
    dialog.deleteLater()


def shape_records(page):
    for ref in page.get_contents():
        kind, data = page.parent.xref_get_key(ref, "MiniAcroShape")
        if kind != "string":
            continue
        try:
            name, a, b, color, width, *extra = json.loads(data)
            opacity = extra[0] if extra else 1.
            if (name in ("rect", "oval", "line", "arrow") and len(a) == len(b) == 2
                    and len(color) == 3 and all(0 <= x <= 1 for x in color)
                    and all(math.isfinite(x) and abs(x) < 100000 for x in a+b)
                    and .25 <= width <= 30 and 0 < opacity <= 1):
                yield ref, name, a, b, color, width, opacity
        except (ValueError, TypeError, OverflowError):
            LOG.warning("Invalid shape metadata", exc_info=True)


def compare_documents(first, second):
    """Compare text and low-resolution page pixels; bound per-page allocation."""
    if first.needs_pass or second.needs_pass:
        raise ValueError("Сравнение защищённых файлов не поддерживается.")
    result = []
    if len(first) != len(second):
        result.append(f"Число страниц: {len(first)} → {len(second)}")
    for row in range(min(len(first), len(second))):
        a, b = first[row], second[row]
        changes = []
        if a.get_text() != b.get_text():
            changes.append("текст")
        if a.rect != b.rect:
            changes.append("формат")
        scale = min(.5, 800/max(1, a.rect.width, a.rect.height, b.rect.width, b.rect.height))
        if a.get_pixmap(matrix=fitz.Matrix(scale, scale)).digest != b.get_pixmap(
                matrix=fitz.Matrix(scale, scale)).digest:
            changes.append("изображение страницы")
        if changes:
            result.append(f"Страница {row+1}: " + ", ".join(changes))
    return result


class ReadingView(QGraphicsView):
    zoom_request = Signal(int)
    viewport_changed = Signal()

    def wheelEvent(self, event):
        delta = event.angleDelta().y() or event.pixelDelta().y()
        if event.modifiers() & Qt.ControlModifier and delta:
            self.zoom_request.emit(1 if delta > 0 else -1)
            event.accept()
        else:
            super().wheelEvent(event)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.viewport_changed.emit()


class ContinuousReader(QDialog):
    """Continuous read-only mode. Only visible page rasters are retained."""
    def __init__(self, doc, initial_row, zoom, parent=None):
        super().__init__(parent)
        self.doc = doc
        self.zoom = zoom
        self.setWindowTitle("MiniAcro — непрерывное чтение")
        self.resize(1000, 750)
        self.positions = []
        self.rendered = {}
        self.scene = QGraphicsScene(self)
        self.view = ReadingView(self.scene)
        self.view.setBackgroundBrush(QColor("#cdd5df"))
        self.view.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform)
        self.view.setDragMode(QGraphicsView.ScrollHandDrag)
        self.view.setAlignment(Qt.AlignHCenter | Qt.AlignTop)
        self.timer = QTimer(self)
        self.timer.setSingleShot(True)
        self.timer.timeout.connect(self.render_visible)
        self.view.verticalScrollBar().valueChanged.connect(self.schedule)
        self.view.horizontalScrollBar().valueChanged.connect(self.schedule)
        self.view.viewport_changed.connect(self.schedule)
        self.view.zoom_request.connect(self.zoom_by)
        self.detail = DetailLayer(self)
        root = QVBoxLayout(self)
        root.addWidget(self.view, 1)
        bottom = QHBoxLayout()
        self.page_label = QLabel()
        bottom.addWidget(self.page_label, 1)
        for label, direction in (("−", -1), ("+", 1)):
            button = QPushButton(label)
            button.clicked.connect(lambda checked=False, d=direction: self.zoom_by(d))
            bottom.addWidget(button)
        self.zoom_field = QSpinBox()
        self.zoom_field.setRange(30, 600)
        self.zoom_field.setSuffix(" %")
        self.zoom_field.setKeyboardTracking(False)
        self.zoom_field.setValue(round(zoom*100))
        self.zoom_field.valueChanged.connect(lambda value: self.change_zoom(value/100))
        bottom.addWidget(self.zoom_field)
        close = QPushButton("Вернуться к редактированию")
        close.clicked.connect(self.accept)
        bottom.addWidget(close)
        root.addLayout(bottom)
        self.layout_pages()
        QTimer.singleShot(0, lambda: self.go_to(initial_row))

    def layout_pages(self):
        self.scene.clear()
        self.rendered.clear()
        self.positions = []
        sizes = [(page.rect.width*self.zoom, page.rect.height*self.zoom) for page in self.doc]
        widest = max((w for w, _ in sizes), default=1)
        y = 12.
        for w, h in sizes:
            x = (widest-w)/2
            self.positions.append((x, y, w, h))
            self.scene.addRect(x, y, w, h, QPen(Qt.NoPen), QColor("white"))
            y += h+18
        self.scene.setSceneRect(-12, 0, widest+24, y)
        self.schedule()

    def schedule(self, *_):
        self.timer.start(15)

    def go_to(self, row):
        if self.positions:
            x, y, w, _ = self.positions[max(0, min(row, len(self.positions)-1))]
            self.view.centerOn(x+w/2, y+self.view.viewport().height()/2)
            self.render_visible()

    def current_row(self):
        center = self.view.mapToScene(self.view.viewport().rect().center()).y()
        return min(range(len(self.positions)),
                   key=lambda row: abs(self.positions[row][1]+self.positions[row][3]/2-center),
                   default=0)

    def zoom_by(self, direction):
        self.change_zoom(self.zoom * (1.12 if direction > 0 else 1/1.12))

    def change_zoom(self, value):
        value = min(6., max(.3, value))
        if value == self.zoom:
            return
        row = self.current_row()
        self.zoom = value
        blocked = self.zoom_field.blockSignals(True)
        self.zoom_field.setValue(round(value*100))
        self.zoom_field.blockSignals(blocked)
        self.layout_pages()
        self.go_to(row)

    def render_visible(self):
        visible = self.view.mapToScene(self.view.viewport().rect()).boundingRect()
        rows = [row for row, (_, y, _, h) in enumerate(self.positions)
                if y+h >= visible.top()-40 and y <= visible.bottom()+40]
        for row in list(self.rendered):
            if row not in rows:
                self.scene.removeItem(self.rendered.pop(row))
        for row in rows:
            if row in self.rendered:
                continue
            x, y, w, h = self.positions[row]
            try:
                scale = min(self.zoom, self.zoom*math.sqrt(5_000_000/max(1., w*h)))
                pm = qpixmap(self.doc[row], scale)
                item = self.scene.addPixmap(pm)
                item.setTransform(QTransform().scale(w/pm.width(), h/pm.height()))
                item.setPos(x, y)
                item.setZValue(1)
                self.rendered[row] = item
            except (ValueError, RuntimeError):
                LOG.warning("Continuous reader render failed", exc_info=True)
        self.detail.schedule()
        self.page_label.setText(f"Стр. {self.current_row()+1}/{len(self.positions)}")


class EditorTab(QWidget):
    PAGE_CACHE_BYTES = 16 * 1024 * 1024
    THUMB_LIMIT = 128

    def __init__(self):
        super().__init__()
        self.doc: fitz.Document | None = None
        self.path: Path | None = None
        self.flow = False
        self.neighbors = {}
        self.zoom = 1.5
        self._revision = self._saved = object()
        self.undo_stack: list[tuple[object, bytes]] = []
        self.redo_stack: list[tuple[object, bytes]] = []
        self.staged: ImageItem | None = None
        self.image_data = None
        self.staged_orig: QPixmap | None = None
        self.text_mode = False
        self.shape_mode = None
        self.shape_start = None
        self.shape_color = QColor("#1764bd")
        self.shape_width = 1.5
        self.shape_opacity = 100
        self.selected_shape = self.cursor_pt = self.draft_text = None
        self.guides = False
        self.edit_ref = self.style = self.initial = None
        self._sync = False
        self._pages = OrderedDict()
        self._page_bytes = 0
        self._thumb_rows = set()
        self._pending_thumbs = OrderedDict()
        self._thumb_timer = QTimer(self)
        self._thumb_timer.setSingleShot(True)
        self._thumb_timer.setTimerType(Qt.PreciseTimer)
        self._thumb_timer.timeout.connect(self.fill_thumbs)
        self._full_save = False
        self._protected = False

        root = QVBoxLayout(self)
        root.setContentsMargins(0,0,0,0)
        root.setSpacing(0)

        def strip(name):
            widget = QWidget()
            widget.setObjectName(name)
            row = QHBoxLayout(widget)
            row.setContentsMargins(12,5,12,5)
            row.setSpacing(6)
            root.addWidget(widget)
            return row

        def command(row, label, slot, name=""):
            b = QPushButton(label)
            b.setObjectName(name)
            b.clicked.connect(slot)
            row.addWidget(b)
            return b

        files = strip("files")
        command(files,"Открыть",lambda: self.open_pdf())
        command(files,"Переименовать",self.rename_current)
        self.documents = QListWidget()
        self.documents.setObjectName("documents")
        self.documents.setTextElideMode(Qt.ElideMiddle)
        self.documents.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.documents.currentRowChanged.connect(self.switch_document)
        self.shape_drag = self.drag_points = None
        from PySide6.QtCore import QVariantAnimation
        self.shape_fade = QVariantAnimation(self)
        self.shape_fade.setDuration(150)
        self.shape_fade.setStartValue(.25)
        self.shape_fade.setEndValue(1.)
        self.shape_fade.valueChanged.connect(lambda _: self.view.viewport().update())
        self.shape_panel = QWidget()
        selected = QHBoxLayout(self.shape_panel)
        selected.setContentsMargins(0, 0, 0, 0)
        self.stroke_color = command(selected, "Цвет", self.choose_stroke)
        self.stroke_width = QDoubleSpinBox()
        self.stroke_width.setRange(.25, 30)
        self.stroke_width.setSingleStep(.25)
        self.stroke_width.setSuffix(" пт")
        self.stroke_alpha = opacity_field()
        for field, tip in ((self.stroke_width, "Толщина линии"), (self.stroke_alpha, "Непрозрачность")):
            field.setToolTip(tip)
            selected.addWidget(field)
            field.editingFinished.connect(self.finish_stroke)
        command(selected, "Размеры", self.edit_shape)
        command(selected, "Удалить фигуру", self.delete_shape, "danger")
        self.shape_panel.hide()
        files.addWidget(self.shape_panel)
        self.replace_hits = None
        self.word = self.ocr_key = None
        self.ocr_words = []
        self.word_panel = QWidget()
        words = QHBoxLayout(self.word_panel)
        words.setContentsMargins(0, 0, 0, 0)
        self.word_input = QLineEdit()
        self.word_input.setMaximumWidth(195)
        self.word_input.setToolTip("Измените выделенное слово или число и нажмите Enter")
        words.addWidget(self.word_input)
        self.word_input.returnPressed.connect(self.apply_word)
        command(words, "Заменить", self.apply_word, "primary")
        command(words, "Дублировать", self.duplicate_object)
        self.word_panel.hide()
        files.addWidget(self.word_panel)
        self.format_panel = QWidget()
        fmt = QHBoxLayout(self.format_panel)
        fmt.setContentsMargins(10, 3, 10, 3)
        self.label_input = QLineEdit()
        self.label_input.setPlaceholderText("Текст надписи")
        self.label_input.setMaximumWidth(280)
        fmt.addWidget(self.label_input, 1)
        self.label_font = QFontComboBox()
        self.label_font.setFixedWidth(150)
        fmt.addWidget(self.label_font)
        self.label_size = QSpinBox()
        self.label_size.setRange(4, 200)
        self.label_size.setSuffix(" пт")
        fmt.addWidget(self.label_size)
        self.label_color = command(fmt, "Цвет", self.pick_label_color)
        self.label_flags = []
        for name, tip in (("Ж", "Жирный"), ("К", "Курсив"), ("Ч", "Подчёркнутый")):
            button = command(fmt, name, self.format_label)
            button.setCheckable(True)
            button.setToolTip(tip)
            button.setFixedWidth(34)
            self.label_flags.append(button)
        self.label_alpha = opacity_field()
        self.label_alpha.setToolTip("Непрозрачность")
        fmt.addWidget(self.label_alpha)
        self.label_duplicate = command(fmt, "Дублировать", self.duplicate_object)
        self.label_input.textEdited.connect(self.format_label)
        self.label_input.editingFinished.connect(self.reset_blank_label)
        self.label_size.valueChanged.connect(self.format_label)
        self.label_font.currentFontChanged.connect(self.format_label)
        self.label_alpha.valueChanged.connect(self.format_label)
        self.format_panel.hide()
        self.loading_label = False
        root.addWidget(self.format_panel)

        selected.setContentsMargins(12, 4, 12, 4)

        files.addStretch()
        self.changes = QLabel()
        files.addWidget(self.changes)

        bar = strip("bar")
        command(bar,"↶",self.do_undo).setToolTip("Отменить • Ctrl+Z")
        command(bar,"↷",self.do_redo).setToolTip("Повторить • Ctrl+Y")
        self.tbtn = QPushButton("Текст")
        self.tbtn.setCheckable(True)
        self.tbtn.setToolTip("Выберите инструмент и щёлкните на странице")
        self.tbtn.toggled.connect(self.set_text_mode)
        bar.addWidget(self.tbtn)
        command(bar,"Изображение",self.pick_image)
        shapes = QPushButton("Фигуры")
        shape_menu = QMenu(shapes)
        for label, kind in (("Линия", "line"), ("Прямоугольник", "rect"),
                            ("Эллипс", "oval"), ("Стрелка", "arrow")):
            shape_menu.addAction(label, lambda checked=False, k=kind: self.start_shape(k))
        shape_menu.addSeparator()
        shape_menu.addAction("Цвет и толщина", self.shape_options)
        shape_menu.addAction("Изменить фигуру", self.edit_shape)
        shapes.setMenu(shape_menu)
        bar.addWidget(shapes)
        tools = QPushButton("Инструменты")
        tools_menu = QMenu(tools)
        for label, handler in (("Найти текст", self.find_text),
                               ("Заменить фрагмент", self.replace_text),
                               ("Заменить исходное изображение", self.replace_original_image),
                               ("OCR: распознать текст", self.ocr_page),
                               ("OCR: скопировать текст", self.ocr_report),
                               ("OCR: поисковая копия PDF", self.ocr_searchable),
                               ("Сравнить PDF", self.compare_pdf),
                               ("Направляющие", self.toggle_guides),
                               ("Дублировать выбранный объект", self.duplicate_object),
                               ("Замазка • удалить область", lambda: self.start_shape("redact")),
                               ("Восстановить копию", self.recover_copy)):
            tools_menu.addAction(label, handler)
        tools.setMenu(tools_menu)
        bar.addWidget(tools)
        self.ocr_button = command(bar, "OCR", self.ocr_page)
        self.ocr_button.setToolTip("Распознать слова и числа на скане для редактирования")
        self.font_btn = command(bar,"Абзац",self.edit_text)
        self.font_btn.hide()
        pages = QPushButton("Страницы")
        menu = QMenu(pages)
        for label, slot in (("Повернуть влево",lambda: self.rotate(-90)),
                            ("Повернуть вправо",lambda: self.rotate(90)),
                            ("Извлечь страницы",self.extract),("Разделить PDF на файлы",self.split),
                            ("Удалить страницу", self.del_page)):
            menu.addAction(label, slot)
        flow = menu.addAction("Непрерывная прокрутка")
        flow.setCheckable(True)
        flow.toggled.connect(self.toggle_flow)
        pages.setMenu(menu)
        bar.addWidget(pages)
        command(bar,"Объединить",self.merge)
        bar.addStretch()
        command(bar,"Сохранить как",self.save_as)
        command(bar,"Сохранить",self.save,"primary")
        self.ocr_task = None
        self.ocr_timer = QTimer(self)
        self.ocr_timer.setInterval(80)
        self.ocr_timer.timeout.connect(self.poll_ocr)
        self.ocr_panel = QWidget()
        progress = QHBoxLayout(self.ocr_panel)
        progress.setContentsMargins(12, 4, 12, 4)
        self.ocr_label = QLabel()
        progress.addWidget(self.ocr_label)
        self.ocr_progress = QProgressBar()
        progress.addWidget(self.ocr_progress, 1)
        self.ocr_cancel = command(progress, "Отменить OCR", lambda: self.stop_ocr())
        self.ocr_panel.hide()
        root.addWidget(self.ocr_panel)
        self.image_bar = QWidget()
        self.image_bar.setObjectName("properties")
        controls = self.controls = QBoxLayout(QBoxLayout.TopToBottom,self.image_bar)
        self.section = QLabel("Свойства")
        self.section.setObjectName("heading")
        controls.addWidget(self.section)
        self.iw, self.ih = QDoubleSpinBox(), QDoubleSpinBox()
        for title, spin in (("Ширина", self.iw), ("Высота", self.ih)):
            controls.addWidget(QLabel(title))
            spin.setRange(0.1, 2000)
            spin.setSuffix(" мм")
            spin.setToolTip(title + " изображения до поворота, в миллиметрах")
            spin.valueChanged.connect(self.resize_staged)
            controls.addWidget(spin)
        self.lock_ratio = QCheckBox("Пропорции")
        self.lock_ratio.setChecked(True)
        self.lock_ratio.setToolTip("Сохранять исходное соотношение ширины и высоты")
        self.lock_ratio.toggled.connect(self.resize_staged)
        controls.addWidget(self.lock_ratio)
        self.angle = angle_field()
        self.angle.valueChanged.connect(self.resize_staged)
        controls.addWidget(QLabel("Угол"))
        controls.addWidget(self.angle)
        for text, slot in (("Применить", self.commit_image), ("Удалить объект", self.delete_object), ("Отмена", self.cancel_object)):
            button = QPushButton(text)
            button.clicked.connect(slot)
            controls.addWidget(button)
            if text == "Применить":
                button.setObjectName("primary")
            elif text == "Удалить объект":
                button.setObjectName("danger")
        self.help_text = QLabel("Тяните за угол для изменения размера. Зелёная точка поворачивает объект.")
        self.help_text.setWordWrap(True)
        self.help_text.setObjectName("secondary")
        controls.addWidget(self.help_text)
        controls.addStretch()
        self.image_bar.hide()

        self.thumbs = QListWidget()
        self.thumbs.setIconSize(QSize(86, 116))
        self.thumbs.setFixedWidth(154)
        self.thumbs.setViewMode(QListWidget.ListMode)
        from PySide6.QtWidgets import QStyledItemDelegate, QStyleOptionViewItem
        class ThumbnailDelegate(QStyledItemDelegate):
            def initStyleOption(self, option, index):
                super().initStyleOption(option,index)
                option.decorationPosition = QStyleOptionViewItem.Top
                option.decorationAlignment = Qt.AlignCenter
                option.displayAlignment = Qt.AlignCenter
        self.thumbs.setItemDelegate(ThumbnailDelegate(self.thumbs))
        self.thumbs.setFlow(QListWidget.TopToBottom)
        self.thumbs.setWrapping(False)
        self.thumbs.setSpacing(4)
        self.thumbs.setUniformItemSizes(True)
        self.thumbs.setVerticalScrollMode(QAbstractItemView.ScrollPerItem)
        self.thumbs.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.thumbs.setDragDropMode(QAbstractItemView.InternalMove)
        self.thumbs.verticalScrollBar().valueChanged.connect(self._window_thumbs)
        self.thumbs.currentRowChanged.connect(self._select_page)
        self.thumbs.model().rowsMoved.connect(self.apply_order)
        self.scene = QGraphicsScene(self)
        self.view = PageView(self.scene)
        self.view.owner = self
        self.view.setMouseTracking(True)
        self.view.viewport().setMouseTracking(True)
        self.view.setViewportUpdateMode(QGraphicsView.FullViewportUpdate)
        self.view.setBackgroundBrush(QColor("#cdd5df"))
        self.view.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform)
        self.view.setDragMode(QGraphicsView.ScrollHandDrag)
        self.view.width_spin, self.view.height_spin, self.view.turn = self.iw, self.ih, self.angle
        self.view.free_size = lambda: not self.lock_ratio.isChecked()
        self.view.clicked.connect(self.canvas_click)
        self.animation = QVariantAnimation(self)
        self.animation.setDuration(125)
        self.animation.valueChanged.connect(lambda t: self.view.setTransform(QTransform().scale(t, t)))
        self.view.zoom_delta.connect(self.animated_zoom)
        self.detail = DetailLayer(self)
        self.animation.finished.connect(self.detail.schedule)
        quality = menu.addAction("Повышенная чёткость")
        quality.setCheckable(True)
        quality.setChecked(True)
        quality.toggled.connect(self.detail.toggle)
        self.work = QHBoxLayout()
        self.work.setSpacing(0)
        sidebar = QWidget()
        sidebar.setFixedWidth(198)
        left = QVBoxLayout(sidebar)
        left.setContentsMargins(6,6,6,6)
        heading = QHBoxLayout()
        heading.addWidget(QLabel("Документы"),1)
        close = command(heading,"×",self.close_current)
        close.setToolTip("Закрыть выбранный PDF • Ctrl+W")
        QShortcut(QKeySequence.Close, self, self.close_current)
        left.addLayout(heading)
        left.addWidget(self.documents,1)
        self.thumbs.setFixedWidth(186)
        left.addWidget(self.thumbs,2)
        self.work.addWidget(sidebar)
        self.work.addWidget(self.view,1)
        self.work.addWidget(self.image_bar)
        root.addLayout(self.work,1)
        bottom = strip("bottom")
        self.page_toggle = command(bottom,"Миниатюры",self.toggle_pages)
        self.page_toggle.setCheckable(True)
        self.page_toggle.setChecked(True)
        command(bottom,"‹",lambda: self.step_page(-1)).setToolTip("Предыдущая страница")
        command(bottom,"›",lambda: self.step_page(1)).setToolTip("Следующая страница")
        self.info = PageInfo()
        bottom.addWidget(self.info,1)
        command(bottom,"−",lambda: self.animated_zoom(-1))
        self.zoom_field = QSpinBox()
        self.zoom_field.setRange(30, 600)
        self.zoom_field.setSuffix(" %")
        self.zoom_field.setValue(round(self.zoom * 100))
        self.zoom_field.setKeyboardTracking(False)
        self.zoom_field.valueChanged.connect(lambda value: self.animate_to(value / 100))
        bottom.addWidget(self.zoom_field)
        command(bottom,"+",lambda: self.animated_zoom(1))
        command(bottom,"По ширине",self.fit_width)
        command(bottom,"Чтение",self.continuous_read)
        self.compact = None
        self.view.setBackgroundBrush(QColor("#cdd5df"))
        self.placeholder = QLabel("Откройте PDF или перетащите его сюда", self.view.viewport())
        self.placeholder.setAlignment(Qt.AlignCenter)
        self.placeholder.setAttribute(Qt.WA_TransparentForMouseEvents)
        self.placeholder.setObjectName("heading")
        self.placeholder.setStyleSheet("color:#43536a")
        self.page_positions = {}

        QShortcut(QKeySequence("Esc"), self, self.cancel_tool)
        QShortcut(QKeySequence.Find, self, self.find_text)
        QShortcut(QKeySequence("Ctrl+D"), self, self.duplicate_object)
        self.recovery_timer = QTimer(self)
        self.recovery_timer.setInterval(60000)
        self.recovery_timer.timeout.connect(self.write_recovery)
        self.recovery_timer.start()
        QShortcut(QKeySequence.Save, self, self.save)
        QShortcut(QKeySequence.Undo, self, self.do_undo)
        QShortcut(QKeySequence.Redo, self, self.do_redo)
        QShortcut(QKeySequence.Open, self, lambda: self.open_pdf())

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.placeholder.setGeometry(self.view.viewport().rect())
        self._window_thumbs()
        compact = self.width() < 1180 or self.height() < 505
        if self.compact == compact:
            return
        self.compact = compact
        self.page_toggle.setChecked(not compact)
        self.toggle_pages(not compact)
        self.section.setVisible(not compact)
        self.help_text.setVisible(not compact)
        self.controls.setDirection(QBoxLayout.LeftToRight if compact else QBoxLayout.TopToBottom)
        self.controls.setContentsMargins(*((8,5,8,5) if compact else (16,18,16,16)))
        self.image_bar.setMaximumWidth(16777215 if compact else 250)
        self.image_bar.setMinimumWidth(0 if compact else 250)
        if compact:
            self.layout().insertWidget(2,self.image_bar)
        else:
            self.work.addWidget(self.image_bar)
        self.image_bar.setVisible(self.staged is not None)

    def toggle_pages(self, enabled):
        self.thumbs.setVisible(enabled)
        if enabled:
            self._schedule_thumbs()
        else:
            self._thumb_timer.stop()
        QTimer.singleShot(0, self.center_hint)

    def center_hint(self):
        self.placeholder.setGeometry(self.view.viewport().rect())

    def step_page(self, delta):
        row = self.thumbs.currentRow()+delta
        if 0 <= row < self.thumbs.count():
            self.thumbs.setCurrentRow(row)

    def toggle_flow(self, enabled):
        if not self.commit_image():
            return
        self.shape_start = None
        self.flow = enabled
        if self.doc:
            self.show_page(self.thumbs.currentRow())
            self.view.verticalScrollBar().setValue(0)

    def layout_neighbors(self, row):
        self.detail.schedule()
        self.neighbors = {}
        if not self.flow or not self.doc:
            return
        current = self.page_bounds
        area = current
        for index in (row-1, row+1):
            if not 0 <= index < len(self.doc):
                continue
            page = self.doc[index]
            w, h = page.rect.width*self.zoom, page.rect.height*self.zoom
            scale = min(self.zoom, self.zoom*math.sqrt(2_000_000/max(1., w*h)))
            pm = qpixmap(page, scale)
            item = self.scene.addPixmap(pm)
            item.setTransformationMode(Qt.SmoothTransformation)
            item.setTransform(QTransform().scale(w/pm.width(), h/pm.height()))
            item.setPos((current.width()-w)/2, -h-16 if index < row else current.height()+16)
            item.setZValue(-1)
            self.neighbors[index] = item.sceneBoundingRect()
            area = area.united(item.sceneBoundingRect())
        self.scene.setSceneRect(area)

    def activate_neighbor(self, point):
        if not self.flow or not self.doc or self.staged or self.shape_start is not None:
            return False
        for index, rect in self.neighbors.items():
            if rect.contains(point):
                center = self.view.mapToScene(self.view.viewport().rect().center())
                self.thumbs.setCurrentRow(index)
                self.view.centerOn(center-rect.topLeft())
                return True
        return False

    def animated_zoom(self, direction):
        self.animate_to(self.zoom*(1.25 if direction > 0 else .8))

    def animate_to(self, value):
        old = self.zoom*self.view.transform().m11()
        self.animation.stop()
        self.view.resetTransform()
        self.set_zoom(value)
        if self.doc and not self.staged and self.isVisible():
            self.animation.setStartValue(old/self.zoom)
            self.animation.setEndValue(1.)
            self.animation.start()

    def continuous_read(self):
        if not self._need() or not self.commit_image():
            return
        reader = ContinuousReader(self.doc, self.thumbs.currentRow(), self.zoom, self)
        reader.detail.toggle(self.detail.enabled)
        reader.exec()
        row = reader.current_row()
        reader.timer.stop()
        reader.detail.timer.stop()
        reader.scene.clear()
        reader.deleteLater()
        self.thumbs.setCurrentRow(row)

    def fit_width(self):
        if self.doc:
            width = self.doc[self.thumbs.currentRow()].rect.width
            self.set_zoom((self.view.viewport().width()-36)/max(1,width))

    def status(self):
        self.changes.setText("●  Есть изменения" if self.doc and
                             (self._revision is not self._saved or self.pending()) else "")
        self.placeholder.setVisible(self.doc is None)

    def close_current(self):
        row = self.documents.currentRow()
        if row >= 0:
            self.close_document(row)

    def track_document(self, path, activate=True):
        bar = self.documents
        previous = bar.blockSignals(True)
        try:
            index = next((i for i in range(bar.count())
                          if bar.item(i).data(Qt.UserRole) == path), -1)
            if index < 0:
                item = QListWidgetItem(path.name)
                item.setData(Qt.UserRole, path)
                item.setToolTip(str(path))
                bar.addItem(item)
                index = bar.count() - 1
            if activate:
                bar.setCurrentRow(index)
                bar.scrollToItem(bar.item(index))
        finally:
            bar.blockSignals(previous)
        self.status()

    def rename_paths(self, mapping):
        by_path = {Path(old).absolute(): Path(new) for old,new in mapping.items()}
        def renamed(path):
            return by_path.get(path.absolute(),path) if path else path
        bar = self.documents
        for index in range(bar.count()):
            item = bar.item(index)
            path = renamed(item.data(Qt.UserRole))
            item.setData(Qt.UserRole,path)
            item.setText(path.name)
            item.setToolTip(str(path))
        self.page_positions = {renamed(p):n for p,n in self.page_positions.items()}
        if self.path != renamed(self.path):
            self.path = renamed(self.path)
            self._full_save = True
            self.info.setText(self.path.name)

    def switch_document(self, index):
        if index < 0:
            return
        path = self.documents.item(index).data(Qt.UserRole)
        if path and path != self.path:
            self.open_pdf(path)
            if self.path:
                self.track_document(self.path)

    def _release_document(self):
        self.stop_ocr(None)
        self.animation.stop()
        self.view.resetTransform()
        self._thumb_timer.stop()
        self.drop_staged()
        self.tbtn.setChecked(False)
        self.shape_mode = self.shape_start = self.cursor_pt = self.draft_text = None
        self.view.setDragMode(QGraphicsView.ScrollHandDrag)
        self.clear_shape()
        self.neighbors.clear()
        self.scene.clear()
        self.detail.timer.stop()
        self.undo_stack.clear()
        self.redo_stack.clear()
        self._invalidate_pages()
        self.doc.close()
        self.doc = self.path = None
        self.ocr_words = []
        self.ocr_key = None
        fitz.TOOLS.store_shrink(100)

    def close_document(self, index):
        bar = self.documents
        path = bar.item(index).data(Qt.UserRole)
        if path == self.path:
            if not self.confirm_close():
                return
            if self.path != path:
                return
            if bar.count()>1:
                target = bar.item(index-1 if index else 1).data(Qt.UserRole)
                self.open_pdf(target, confirmed=True)
                if self.path != target:
                    return
            else:
                self._release_document()
                self.refresh()
                self.status()
        self.page_positions.pop(path,None)
        bar.takeItem(index)

    def _select_page(self, row):
        self.shape_start = None
        if self._sync:
            return
        if self.staged and row != self.staged_row and not self.commit_image():
            self.thumbs.setCurrentRow(self.staged_row)
            return
        if not self.staged:
            self.show_page(row)
            if self.flow:
                self.view.verticalScrollBar().setValue(0)

    def confirm_close(self):
        if self.doc is None or (self._revision is self._saved and not self.pending()):
            self.clear_recovery()
            return True
        box = QMessageBox(self)
        box.setWindowTitle("Несохранённые изменения")
        box.setIcon(QMessageBox.Question)
        box.setTextFormat(Qt.PlainText)
        name = self.path.name if self.path else "документ"
        box.setText(f"Сохранить изменения в «{name}»?")
        if self.staged:
            box.setInformativeText("Объект останется доступен для редактирования в MiniAcro.")
        yes = box.addButton("Сохранить", QMessageBox.AcceptRole)
        no = box.addButton("Не сохранять", QMessageBox.DestructiveRole)
        cancel = box.addButton("Отмена", QMessageBox.RejectRole)
        yes.setToolTip("Записать изменения и продолжить")
        no.setToolTip("Закрыть документ и потерять несохранённые изменения")
        cancel.setToolTip("Вернуться к редактированию")
        box.setDefaultButton(yes)
        box.setEscapeButton(cancel)
        box.exec()
        if box.clickedButton() is no:
            self.clear_recovery()
            return True
        if box.clickedButton() is yes:
            self.save()
            return self.doc is not None and self._revision is self._saved and not self.pending()
        return False

    def open_pdf(self, path=None, confirmed=False):
        if dialog_open():
            return
        with FileDialogGuard():
            if not path:
                f, _ = QFileDialog.getOpenFileName(
                    self, "Открыть PDF", last_dir("open"), "PDF (*.pdf)")
                if not f:
                    return
                path = f
        if not confirmed and not self.confirm_close():
            return
        with FileDialogGuard():
            remember_dir("open", path)
            try:
                doc = fitz.open(str(path))
            except Exception as e:
                LOG.warning("Operation failed", exc_info=True)
                QMessageBox.critical(self, "Ошибка", str(e))
                return
            if doc.needs_pass:
                pwd, ok = QInputDialog.getText(self, "Пароль", "Документ защищён. Пароль:",
                                               QLineEdit.Password)
                if not ok or not doc.authenticate(pwd):
                    doc.close()
                    QMessageBox.warning(self, "Пароль", "Не подошёл.")
                    return
        try:
            if self.doc:
                self.clear_recovery()
                self.page_positions[self.path] = max(0,self.thumbs.currentRow())
                self._release_document()
            self._revision = self._saved = object()
            self.doc, self.path = doc, Path(path)
            self._full_save = False
            self._protected = bool(doc.needs_pass)
            self.refresh(self.page_positions.get(self.path,0))
            self.track_document(self.path)
        except Exception as e:
            LOG.warning("Operation failed", exc_info=True)
            try:
                doc.close()
            except Exception:
                LOG.warning("Failed to close PDF after open error", exc_info=True)
            if self.doc is doc:
                self.doc = None
                self.path = None
            QMessageBox.critical(self, "Ошибка", str(e))

    def _invalidate_pages(self):
        self._pages.clear()
        self._page_bytes = 0

    def _render_page(self, page, zoom=None):
        zoom = self.zoom if zoom is None else zoom
        ratio = min(2., max(1., self.view.devicePixelRatioF()))
        # Avoid oversized pixmaps at high zoom.
        ratio = min(ratio, math.sqrt(8_000_000/max(1., page.rect.width*page.rect.height*zoom*zoom)))
        pm = qpixmap(page, zoom*ratio)
        pm.setDevicePixelRatio(ratio)
        return pm

    def _page_pixmap(self, row):
        # Кэш принадлежит только открытой версии документа.
        key = (row, self.zoom, self.view.devicePixelRatioF())
        if key in self._pages:
            self._pages.move_to_end(key)
            return self._pages[key]
        pm = self._render_page(self.doc[row])
        limit = self.PAGE_CACHE_BYTES
        size = pm.width() * pm.height() * 4
        if size <= limit:
            while self._pages and (self._page_bytes + size > limit or len(self._pages) >= 4):
                _, old = self._pages.popitem(last=False)
                self._page_bytes -= old.width() * old.height() * 4
            self._pages[key] = pm
            self._page_bytes += size
        return pm

    def refresh(self, keep=0):
        self._thumb_timer.stop()
        self._pending_thumbs.clear()
        self._thumb_rows.clear()
        self._invalidate_pages()
        self._sync = True
        self.thumbs.clear()
        count = len(self.doc) if self.doc is not None else 0
        for i in range(count):
            item = QListWidgetItem(str(i + 1))
            item.setSizeHint(QSize(128, 145))
            self.thumbs.addItem(item)
        if count:
            self.thumbs.setCurrentRow(min(max(0, keep), count - 1))
        self._sync = False
        self.show_page(self.thumbs.currentRow())
        self._window_thumbs()

    def _window_thumbs(self, *_):
        if self._sync or self.doc is None:
            return
        count = self.thumbs.count()
        first = self.thumbs.verticalScrollBar().value()
        if count <= self.THUMB_LIMIT:
            rows = range(count)
        else:
            # Keep a short runway around the viewport even after scrollbar jumps.
            visible = self.thumbs.viewport().height() // 116 + 2
            span = min(self.THUMB_LIMIT, visible + 24)
            start = max(0, min(first - 8, count - span))
            rows = range(start, start + span)
        if self._thumb_rows == set(rows):
            return
        for row in self._thumb_rows.difference(rows):
            self.thumbs.item(row).setIcon(QIcon())
        self._thumb_rows = set(rows)
        self._pending_thumbs = OrderedDict.fromkeys(
            row for row in rows if self.thumbs.item(row).icon().isNull())
        self._schedule_thumbs()

    def showEvent(self, event):
        super().showEvent(event)
        self._schedule_thumbs()
        self.detail.schedule()

    def hideEvent(self, event):
        self._thumb_timer.stop()
        self.detail.timer.stop()
        super().hideEvent(event)

    def _schedule_thumbs(self):
        if self._pending_thumbs and not self.thumbs.isHidden() and self.isVisible() and self.isEnabled():
            self._thumb_timer.start(1)

    def fill_thumbs(self):
        if (self.doc is None or self.doc.is_closed or not self.isVisible()
                or not self.isEnabled()):
            return
        # Сначала видимые страницы. Между порциями Qt обрабатывает ввод.
        first = self.thumbs.verticalScrollBar().value()
        visible = range(first, first + self.thumbs.viewport().height() // 116 + 2)
        deadline = time.monotonic() + 0.004
        while self._pending_thumbs:
            row = next((i for i in visible if i in self._pending_thumbs), None)
            if row is None:
                row, _ = self._pending_thumbs.popitem(last=False)
            else:
                del self._pending_thumbs[row]
            try:
                page = self.doc[row]
                scale = min(86 / max(page.rect.width, 1), 116 / max(page.rect.height, 1), 0.13)
                self.thumbs.item(row).setIcon(QIcon(qpixmap(page, scale)))
            except Exception:
                LOG.warning("Thumbnail generation failed", exc_info=True)
            if time.monotonic() >= deadline:
                break
        self._schedule_thumbs()

    def show_page(self, i: int):
        self.replace_hits = None
        self.clear_word()
        if not self.has_ocr():
            self.ocr_key, self.ocr_words = None, []
        self.clear_shape()
        self.shape_start = None
        self.drop_staged()
        self.scene.clear()
        if self.doc is None or i < 0 or i >= len(self.doc):
            self.info.setText("Файл не открыт")
            return
        pm = self._page_pixmap(i)
        base = self.scene.addPixmap(pm)
        base.setShapeMode(QGraphicsPixmapItem.BoundingRectShape)
        base.setTransformationMode(Qt.SmoothTransformation)
        rect = self.doc[i].rect
        self.scene.setSceneRect(0, 0, rect.width*self.zoom, rect.height*self.zoom)
        self.page_bounds = self.scene.sceneRect()
        self.layout_neighbors(i)
        name = self.path.name if self.path else "новый"
        self.info.setText(f"Стр. {i+1}/{len(self.doc)}  ·  {self.zoom:.0%}  ·  {name}")

    def push_undo(self, snapshot=None):
        if self.doc:
            self._invalidate_pages()
            row = self.staged_row if self.staged else self.thumbs.currentRow()
            if row in self._thumb_rows:
                self.thumbs.item(row).setIcon(QIcon())
                self._pending_thumbs[row] = None
                self._schedule_thumbs()
            try:
                self.undo_stack.append((self._revision, snapshot or self.doc.tobytes(deflate=True)))
                del self.undo_stack[:-8]
            except Exception:
                LOG.warning("Unable to record undo state after edit", exc_info=True)
                self.undo_stack.clear()
            self.redo_stack.clear()

            self._revision = object()
            self.status()

    def do_undo(self):
        if self.staged:
            self.cancel_object()
            return
        if not self.undo_stack or self.doc is None:
            return
        revision, data = self.undo_stack[-1]
        try:
            new_doc = fitz.open(stream=data, filetype="pdf")
        except Exception as e:
            LOG.warning("Operation failed", exc_info=True)
            self.undo_stack.pop()
            QMessageBox.warning(self, "Отмена",
                                f"Не удалось восстановить состояние: {e}")
            return
        try:
            self.redo_stack.append((self._revision, self.doc.tobytes(deflate=True)))
            del self.redo_stack[:-8]
        except Exception:
            LOG.warning("Unable to record redo state during undo", exc_info=True)
            new_doc.close()
            QMessageBox.warning(self, "Отмена", "Не удалось сохранить текущее состояние. Документ оставлен без изменений.")
            return
        self.undo_stack.pop()
        old_doc = self.doc
        self.doc = new_doc
        self._revision = revision
        self.status()
        try:
            old_doc.close()
        except Exception:
            LOG.warning("Unable to close previous document during undo", exc_info=True)
        self.refresh(self.thumbs.currentRow())

    def do_redo(self):
        if self.staged:
            return
        if not self.redo_stack or self.doc is None:
            return
        revision, data = self.redo_stack[-1]
        try:
            new_doc = fitz.open(stream=data, filetype="pdf")
        except Exception as e:
            LOG.warning("Operation failed", exc_info=True)
            self.redo_stack.pop()
            QMessageBox.warning(self, "Повтор",
                                f"Не удалось применить: {e}")
            return
        try:
            self.undo_stack.append((self._revision, self.doc.tobytes(deflate=True)))
            del self.undo_stack[:-8]
        except Exception:
            LOG.warning("Unable to record undo state during redo", exc_info=True)
            new_doc.close()
            QMessageBox.warning(self, "Повтор", "Не удалось сохранить текущее состояние. Документ оставлен без изменений.")
            return
        self.redo_stack.pop()
        old_doc = self.doc
        self.doc = new_doc
        self._revision = revision
        self.status()
        try:
            old_doc.close()
        except Exception:
            LOG.warning("Unable to close previous document during redo", exc_info=True)
        self.refresh(self.thumbs.currentRow())

    def _need(self) -> bool:
        if self.doc is None:
            QMessageBox.information(self, "Нет файла", "Сначала открой PDF.")
            return False
        return True

    def _rows(self) -> list[int]:
        n = len(self.doc) if self.doc else 0
        rows = sorted({i.row() for i in self.thumbs.selectedIndexes() if i.row() < n})
        return rows or [r for r in (self.thumbs.currentRow(),) if 0 <= r < n]

    def rotate(self, delta):
        if not self._need() or not self.commit_image():
            return
        rows = self._rows()
        if not rows:
            return
        self.push_undo()
        for r in rows:
            p = self.doc[r]
            p.set_rotation((p.rotation + delta) % 360)
        self.refresh(self.thumbs.currentRow())

    def del_page(self):
        if not self._need() or not self.commit_image():
            return
        rows = sorted(self._rows(), reverse=True)
        if not rows:
            return
        if len(rows) >= len(self.doc):
            QMessageBox.warning(self, "Удалить", "Нельзя удалить все страницы документа.")
            return
        with FileDialogGuard():
            if QMessageBox.question(self, "Удалить",
                                    f"Удалить страниц: {len(rows)}?") != QMessageBox.Yes:
                return
        self.push_undo()
        deleted = 0
        try:
            for r in rows:
                self.doc.delete_page(r)
                deleted += 1
        except Exception as e:
            LOG.warning("Operation failed", exc_info=True)
            QMessageBox.critical(self, "Удалить",
                                 f"Удалено {deleted} из {len(rows)}.\n"
                                 f"{type(e).__name__}: {e}")
        self.refresh(max(0, rows[-1] - 1))

    def apply_order(self, *args):
        if self._sync or self.doc is None:
            return
        try:
            order = [int(self.thumbs.item(i).text()) - 1
                     for i in range(self.thumbs.count())]
        except (ValueError, AttributeError):
            self.refresh(self.thumbs.currentRow())
            return
        if sorted(order) != list(range(len(self.doc))):
            self.refresh(self.thumbs.currentRow())
            return
        if order == list(range(len(self.doc))):
            return
        self.push_undo()
        cur = self.thumbs.currentRow()
        self.doc.select(order)
        self.refresh(cur)

    def merge(self):
        if not self._need() or not self.commit_image():
            return
        with FileDialogGuard():
            fs, _ = QFileDialog.getOpenFileNames(
                self, "Добавить PDF", last_dir("open"), "PDF (*.pdf)")
            if not fs:
                return
            remember_dir("open", fs[0])
        self.push_undo()
        added = 0
        for f in fs:
            try:
                src = fitz.open(f)
            except Exception as e:
                LOG.warning("Operation failed", exc_info=True)
                QMessageBox.warning(self, "Пропущено", f"{Path(f).name}: {e}")
                continue
            if src.needs_pass:
                src.close()
                QMessageBox.warning(self, "Пропущено", f"{Path(f).name}: защищён паролем")
                continue
            self.doc.insert_pdf(src)
            added += len(src)
            src.close()
        if added:
            self.refresh(len(self.doc) - added)

    def extract(self):
        if not self._need() or not self.commit_image():
            return
        rows = sorted(self._rows())
        if not rows:
            return
        with FileDialogGuard():
            f, _ = QFileDialog.getSaveFileName(
                self, "Сохранить выбранные страницы",
                str(Path(last_dir("save") or ".") / "extract.pdf"), "PDF (*.pdf)")
            if not f:
                return
            remember_dir("save", f)
        if self.path and Path(f).resolve() == self.path.resolve():
            return QMessageBox.warning(self, "Извлечение", "Выбери другое имя для страниц.")
        try:
            with fitz.open() as nd:
                for r in rows:
                    nd.insert_pdf(self.doc, from_page=r, to_page=r)
                with output_file(Path(f)) as tmp:
                    nd.save(str(tmp), garbage=3, deflate=True)
        except Exception as exc:
            LOG.warning("Operation failed", exc_info=True)
            return QMessageBox.critical(self, "Извлечение", str(exc))
        QMessageBox.information(self, "Готово", f"Сохранено страниц: {len(rows)}")

    def split(self):
        if not self._need() or not self.commit_image():
            return
        with FileDialogGuard():
            s, ok = QInputDialog.getText(self, "Разрезать",
                                         "Диапазоны через запятую (напр. 1-3,4,5-8):",
                                         text=f"1-{len(self.doc)}")
            if not ok:
                return
            try:
                parts = parse_ranges(s, len(self.doc))
            except Exception as e:
                LOG.warning("Operation failed", exc_info=True)
                QMessageBox.warning(self, "Диапазоны", str(e))
                return
            d = QFileDialog.getExistingDirectory(self, "Куда сохранить части",
                                                 last_dir("save"))
            if not d:
                return
            remember_dir("save", d)
        stem = sanitize(self.path.stem) if self.path else "part"
        targets = [Path(d) / f"{stem}_{k:03}.pdf" for k in range(1, len(parts)+1)]
        if any(t.exists() for t in targets) and QMessageBox.question(
                self, "Разрезать", "Заменить существующие части?") != QMessageBox.Yes:
            return
        try:
            for target, pages in zip(targets, parts):
                with fitz.open() as nd:
                    nd.insert_pdf(self.doc, from_page=pages[0], to_page=pages[-1])
                    with output_file(target) as tmp:
                        nd.save(str(tmp), garbage=3, deflate=True)
        except Exception as exc:
            LOG.warning("Operation failed", exc_info=True)
            return QMessageBox.critical(self, "Разрезать", str(exc))
        QMessageBox.information(self, "Готово", f"Создано файлов: {len(parts)}")

    def pick_image(self):
        if not self._need():
            return
        with FileDialogGuard():
            f, _ = QFileDialog.getOpenFileName(
                self, "Картинка", last_dir("open"),
                "Изображения (*.png *.jpg *.jpeg *.bmp *.webp)")
            if not f:
                return
            remember_dir("open", f)
        self.stage_image(f)

    def stage_image(self, path):
        try:
            data = picture_bytes(path)
            pm = QPixmap()
            pm.loadFromData(data)
        except Exception as exc:
            LOG.warning("Operation failed", exc_info=True)
            QMessageBox.warning(self, "Картинка", str(exc))
            return
        if self.staged and not self.commit_image():
            return
        self.tbtn.setChecked(False)
        self.begin_object(data, pm)

    def begin_object(self, data, pm, style=None):
        self.clear_word()
        self.clear_shape()
        self.shape_mode = self.shape_start = None
        self.style = style
        self.font_btn.setVisible(bool(style))
        self.staged_row = self.thumbs.currentRow()
        self.image_data = data
        self.staged_orig = pm
        self.staged = ImageItem(pm)
        if style:
            self.show_label(style)
        timer = QTimer(self)
        item = self.staged
        item.setOpacity(.45)

        def reveal():
            if self.staged is item:
                item.setOpacity(min(1., item.opacity()+.11))
            if self.staged is not item or item.opacity() >= 1:
                timer.stop()
                timer.deleteLater()

        timer.timeout.connect(reveal)
        timer.start(20)
        self.scene.addItem(self.staged)
        self.thumbs.setDragEnabled(False)
        self.section.setText("Надпись" if style else "Изображение")
        self.image_bar.show()
        self.staged.setFlag(QGraphicsItem.ItemSendsGeometryChanges,True)
        self.staged.owner = self
        self.status()
        self.angle.setValue(0)
        self.lock_ratio.setChecked(True)
        page = self.doc[self.staged_row]
        width = min(60, page.rect.width / MM * .6, page.rect.height / MM * .6 * pm.width()/pm.height())
        self.iw.setValue(width)
        self.resize_staged()
        area = self.view.mapToScene(self.view.viewport().rect()).boundingRect().intersected(self.page_bounds)
        self.staged.setPos(area.center())
        self.view.setDragMode(QGraphicsView.NoDrag)
        self.info.setText("Перетащите объект мышью. Esc — отменить, Delete — удалить.")
        self.staged.setShapeMode(QGraphicsPixmapItem.BoundingRectShape)
        self.view.setFocus()

    def resize_staged(self, *_):
        if not self.staged:
            return
        if self.lock_ratio.isChecked():
            ratio = self.staged_orig.height() / self.staged_orig.width()
            spin, value = ((self.iw, self.ih.value()/ratio) if self.sender() is self.ih
                           else (self.ih, self.iw.value()*ratio))
            spin.blockSignals(True)
            spin.setValue(value)
            spin.blockSignals(False)
        center = self.staged.sceneBoundingRect().center()
        w, h = (spin.value()*MM*self.zoom for spin in (self.iw, self.ih))
        from PySide6.QtGui import QTransform
        pm = self.staged_orig
        self.staged.setOffset(-pm.width()/2, -pm.height()/2)
        self.staged.setTransformationMode(Qt.SmoothTransformation)
        self.staged.setTransform(QTransform().rotate(self.angle.value()).scale(
            w/pm.width(), h/pm.height()))
        self.staged.setPos(center)
        self.status()
        self.view.viewport().update()

    def drop_staged(self):
        self.view.gesture = None
        if self.staged:
            self.staged.owner = None
            self.scene.removeItem(self.staged)
            self.staged = self.staged_orig = self.image_data = None
            self.thumbs.setDragEnabled(True)
            self.image_bar.hide()
            self.status()
            self.info.setText("Картинка убрана")
            self.edit_ref = self.style = self.initial = None
            self.font_btn.hide()
            self.format_panel.hide()
            self.view.viewport().update()
        if not self.text_mode:
            self.view.setDragMode(QGraphicsView.ScrollHandDrag)

    def state(self):
        pt = self.staged.pos()/self.zoom
        return (round(pt.x(),4), round(pt.y(),4), self.iw.value(), self.ih.value(),
                self.angle.value(), self.style)

    def pending(self):
        return bool(self.staged and self.state() != self.initial)

    def cancel_object(self):
        if self.staged:
            self.show_page(self.staged_row)

    def delete_object(self):
        if self.selected_shape:
            self.delete_shape()
            return
        if self.staged:
            if self.edit_ref:
                self.push_undo()
                detach(self.doc[self.staged_row], self.edit_ref)
                self._full_save = True
            self.cancel_object()

    def select_object(self, pos):
        if self.doc is None:
            return False
        if self.staged:
            if self.staged.contains(self.staged.mapFromScene(pos)):
                return False
            if not self.commit_image():
                return True
        row = self.thumbs.currentRow()
        if row < 0:
            return False
        page = self.doc[row]
        for ref, center, w, h, angle, style in object_records(page):
            local = QTransform().rotate(-angle).map(pos/self.zoom-center)
            if abs(local.x()) > w/2 or abs(local.y()) > h/2:
                continue
            try:
                if style:
                    data, pm = self.text_preview(style)
                else:
                    kind, src = self.doc.xref_get_key(ref, "MiniAcroSource")
                    if kind != "xref":
                        continue
                    data = self.doc.xref_stream(int(src.split()[0]))
                    pm = QPixmap()
                    if not pm.loadFromData(data):
                        continue
                # Render a private copy so cancelling never mutates the original.
                with fitz.open(stream=self.doc.tobytes(), filetype="pdf") as clone:
                    detach(clone[row], ref)
                    background = self._render_page(clone[row])
            except Exception as exc:
                LOG.warning("Operation failed", exc_info=True)
                QMessageBox.warning(self, "Объект", str(exc))
                return True
            self.scene.clear()
            self.scene.addPixmap(background).setTransformationMode(Qt.SmoothTransformation)
            self.layout_neighbors(row)
            self.begin_object(data, pm, style)
            self.edit_ref = ref
            self.lock_ratio.setChecked(False)
            self.iw.setValue(w/MM)
            self.ih.setValue(h/MM)
            self.lock_ratio.setChecked(abs(w*pm.height()/pm.width()-h)<.1)
            self.angle.setValue(angle)
            self.staged.setPos(center*self.zoom)
            self.initial = self.state()
            self.status()
            return False
        return False

    def commit_image(self):
        if not self.staged:
            return True
        if not self.pending():
            self.cancel_object()
            return True
        row = self.staged_row
        x,y,w,h,angle,style = self.state()
        page = self.doc[row]
        old = self.doc.xref_get_key(page.xref, "Contents")[1]
        try:
            snapshot = self.doc.tobytes(deflate=True)
            if self.edit_ref:
                detach(page, self.edit_ref)
            put_picture(page, self.image_data, x, y, w*MM, h*MM, angle, bool(style))
            remember_layer(page, x, y, w*MM, h*MM, angle, style, self.image_data)
        except Exception as exc:
            LOG.warning("Operation failed", exc_info=True)
            self.doc.xref_set_key(page.xref, "Contents", old)
            QMessageBox.warning(self, "Вставка", str(exc))
            return False
        if self.edit_ref:
            self._full_save = True
        self.push_undo(snapshot)
        self.show_page(row)
        return True

    def notify(self, message):
        self.info.setText(message)
        if isinstance(self.window(), Main):
            self.window().statusBar().showMessage(message, 15000)

    def cancel_tool(self):
        self.clear_word()
        self.ocr_words, self.ocr_key = [], None
        self.clear_shape()
        self.draft_text = self.cursor_pt = None
        self.shape_mode = self.shape_start = None
        self.tbtn.setChecked(False)
        self.cancel_object()
        self.view.setDragMode(QGraphicsView.ScrollHandDrag)

    def clear_word(self):
        self.word = None
        self.word_panel.hide()
        self.word_input.clear()
        self.view.viewport().update()

    def has_ocr(self):
        return self.ocr_key == (self._revision, self.thumbs.currentRow())

    def select_word(self, pos):
        self.clear_word()
        if not self.doc or self.staged or not self.page_bounds.contains(pos):
            return
        page = self.doc[self.thumbs.currentRow()]
        pt = fitz.Point(pos.x()/self.zoom, pos.y()/self.zoom)*page.derotation_matrix
        words = self.ocr_words if self.has_ocr() else page_words(page)
        hits = [item for item in words if pt in item[0]]
        if not hits:
            if not words:
                self.notify("Текстовый слой не найден. Нажмите OCR, затем выберите слово.")
            return
        self.word = min(hits, key=lambda item: abs((item[0].y0+item[0].y1)/2-pt.y))
        self.word_input.setText(self.word[1])
        self.word_panel.show()
        self.word_input.setFocus()
        self.word_input.selectAll()
        self.notify("Выбрано одно совпадение. Введите замену сверху или нажмите «Дублировать».")
        self.view.viewport().update()

    def apply_word(self):
        if not self.word or not self.doc:
            return
        value = self.word_input.text()
        if value == self.word[1]:
            self.word_input.setFocus()
            self.word_input.selectAll()
            self.notify("Введите новое значение в поле слева от кнопки «Заменить».")
            return
        row = self.thumbs.currentRow()
        page = self.doc[row]
        words = self.ocr_words if self.has_ocr() else page_words(page)
        chosen = next((w for w in words if w[:2] == self.word[:2]), None)
        if not chosen:
            self.notify("Страница изменилась. Выберите слово ещё раз.")
            self.clear_word()
            return
        snapshot = self.doc.tobytes(deflate=True)
        clone = fitz.open(stream=snapshot, filetype="pdf")
        try:
            name, fallback, size = change_word(clone[row], chosen, value, words)
            box = chosen[0] * page.rotation_matrix
            clip = (box + (-40, -15, max(50, box.width), 15)) & page.rect
            scale = min(4., 520/clip.width, 160/clip.height)
            pix = clone[row].get_pixmap(matrix=fitz.Matrix(scale, scale), clip=clip)
            notice = "На скане выделенное место будет очищено белым. " if not chosen[2] else ""
            if fallback:
                notice += "Используется другой шрифт. "
            dialog = QMessageBox(QMessageBox.Question, "Замена одного совпадения",
                    f"{notice}{name}, {size:.1f} пт. Применить?",
                    QMessageBox.Yes | QMessageBox.No, self)
            dialog.setIconPixmap(QPixmap.fromImage(QImage(pix.samples, pix.width, pix.height,
                                         pix.stride, QImage.Format_RGB888).copy()))
            answer = dialog.exec()
            dialog.deleteLater()
            if answer != QMessageBox.Yes:
                clone.close()
                return
        except (RuntimeError, ValueError, OSError) as exc:
            clone.close()
            QMessageBox.warning(self, "Замена", str(exc))
            return
        self.doc.close()
        self.doc = clone
        self._full_save = True
        was_ocr = self.has_ocr()
        self.push_undo(snapshot)
        if was_ocr:
            self.ocr_words = [(w[0], value, w[2]) if w is chosen else w for w in words]
            self.ocr_key = self._revision, row
        self.show_page(row)
        self.notify("Изменено одно совпадение. Ctrl+Z — отменить.")

    def show_label(self, style):
        self.loading_label = True
        try:
            self.label_input.setEnabled("\n" not in style[0])
            self.label_input.setText(style[0].replace("\n", " "))
            self.label_font.setCurrentFont(QFont(style[1]))
            self.label_size.setValue(int(style[2]))
            self.label_ink = QColor(style[3])
            color_swatch(self.label_color, self.label_ink)
            for i, button in enumerate(self.label_flags, 4):
                button.setChecked(bool(style[i]) if len(style)>i else False)
            self.label_alpha.setValue(style[7] if len(style)>7 else 100)
            self.label_duplicate.setVisible(bool(self.staged))
            self.format_panel.show()
        finally:
            self.loading_label = False

    def reset_blank_label(self):
        if not self.label_input.text().strip() and (self.style or self.draft_text):
            self.label_input.setText((self.style or self.draft_text[2])[0])

    def pick_label_color(self):
        color = QColorDialog.getColor(self.label_ink, self)
        if color.isValid():
            self.label_ink = color
            color_swatch(self.label_color, color)
            self.format_label()

    def format_label(self, *_):
        if self.loading_label or not (self.style or self.draft_text):
            return
        old = self.style or self.draft_text[2]
        text = self.label_input.text() if self.label_input.isEnabled() else old[0]
        if not text.strip():
            self.notify("Введите текст надписи.")
            return
        style = [text, self.label_font.currentFont().family(), self.label_size.value(),
                 self.label_ink.name(), *(b.isChecked() for b in self.label_flags), self.label_alpha.value()]
        try:
            data, pm = self.text_preview(style)
        except (RuntimeError, ValueError) as exc:
            self.notify(str(exc))
            return
        if self.staged:
            corner = self.staged.mapToScene(self.staged.boundingRect().topLeft())
            factor = self.iw.value()/max(.01, self.staged_orig.width()/3/MM)
            self.style, self.image_data, self.staged_orig = style, data, pm
            self.staged.setPixmap(pm)
            self.lock_ratio.setChecked(True)
            self.iw.setValue(pm.width()/3/MM*factor)
            self.resize_staged()
            self.staged.setPos(self.staged.pos()+corner-self.staged.mapToScene(self.staged.boundingRect().topLeft()))
            self.status()
        else:
            self.draft_text = data, pm, style
        self.view.viewport().update()

    def duplicate_object(self):
        if self.word and self.doc:
            box, text, span = self.word
            flags = span["flags"] if span else 0
            size = max(4, min(200, round(span["size"] if span else box.height/.76)))
            family = span["font"].split("+")[-1] if span else self.font().family()
            style = [text, family, size, "#{:06x}".format(span["color"]) if span else "#000000",
                     bool(flags & 16), bool(flags & 2), False, 100]
            try:
                data, pm = self.text_preview(style)
            except (ValueError, RuntimeError) as exc:
                QMessageBox.warning(self, "Дублирование", str(exc))
                return
            page = self.doc[self.thumbs.currentRow()]
            rect = box * page.rotation_matrix
            self.begin_object(data, pm, style)
            self.iw.setValue(pm.width()/3/MM)
            self.resize_staged()
            x = min(page.rect.width-pm.width()/6, rect.x0+pm.width()/6)
            y = rect.y1+pm.height()/6+3
            if y+pm.height()/6 > page.rect.height:
                y = max(pm.height()/6, rect.y0-pm.height()/6-3)
            self.staged.setPos(QPointF(x,y)*self.zoom)
            self.notify("Копия создана. Перетащите её и нажмите «Применить».")
            return
        if self.selected_shape and self.doc:
            _, kind, a, b, color, width, opacity = self.selected_shape
            row = self.thumbs.currentRow()
            page = self.doc[row]
            bounds = page.rect * page.derotation_matrix
            dx = 10 if max(a[0], b[0])+10 <= bounds.x1 else -10
            dy = 10 if max(a[1], b[1])+10 <= bounds.y1 else -10
            snapshot = self.doc.tobytes(deflate=True)
            draw_pdf_shape(page, kind, fitz.Point(a[0]+dx, a[1]+dy), fitz.Point(b[0]+dx, b[1]+dy),
                           color, width, opacity)
            self.push_undo(snapshot)
            self.show_page(row)
            self.activate_shape(list(shape_records(page))[-1])
            return
        if not self.staged or not self.doc:
            self.notify("Нажмите на слово, число, надпись или картинку. Для скана сначала нажмите OCR.")
            return
        data, pixmap, style = self.image_data, self.staged_orig, self.style
        center = self.staged.pos()
        width, height, angle = self.iw.value(), self.ih.value(), self.angle.value()
        locked = self.lock_ratio.isChecked()
        if not self.commit_image():
            return
        self.begin_object(data, pixmap, style)
        self.lock_ratio.setChecked(False)
        self.iw.setValue(width)
        self.ih.setValue(height)
        self.angle.setValue(angle)
        self.lock_ratio.setChecked(locked)
        offset = QPointF(12, 12)*self.zoom
        if center.x()+offset.x()+self.staged.sceneBoundingRect().width()/2 > self.page_bounds.width():
            offset.setX(-offset.x())
        if center.y()+offset.y()+self.staged.sceneBoundingRect().height()/2 > self.page_bounds.height():
            offset.setY(-offset.y())
        self.staged.setPos(center + offset)
        self.status()

    def paint_tools(self, painter):
        from PySide6.QtCore import QRectF

        painter.save()
        painter.setClipRect(self.page_bounds)
        if self.word or self.has_ocr():
            painter.save()
            matrix = self.doc[self.thumbs.currentRow()].rotation_matrix
            for hit in self.ocr_words if self.has_ocr() else [self.word]:
                box = hit[0]*matrix
                r = QRectF(box.x0*self.zoom, box.y0*self.zoom, box.width*self.zoom, box.height*self.zoom)
                if self.word is hit:
                    painter.fillRect(r, QColor(35, 122, 245, 60))
                    painter.setPen(QPen(QColor("#1665cc"), 2))
                    painter.drawRect(r)
                else:
                    painter.setPen(QPen(QColor(0, 153, 135, 160), 1))
                    painter.drawLine(r.bottomLeft(), r.bottomRight())
            painter.restore()
        if self.selected_shape:
            _, _, a, b, *_ = self.selected_shape
            p, q = self.display_points(a, b)
            painter.setOpacity(self.shape_fade.currentValue())
            painter.setPen(QPen(QColor("#2171dd"), 1, Qt.DashLine))
            painter.drawRect(QRectF(p, q).normalized().adjusted(-4, -4, 4, 4))
            painter.setBrush(QColor("white"))
            for point in self.shape_handles():
                painter.drawEllipse(point, 4, 4)
            if self.drag_points:
                p, q = self.drag_points
                painter.setPen(QPen(QColor("#1685ef"), 2, Qt.DashLine))
                painter.setBrush(QColor(40, 130, 245, 35))
                kind = self.selected_shape[1]
                if kind == "rect":
                    painter.drawRect(QRectF(p, q).normalized())
                elif kind == "oval":
                    painter.drawEllipse(QRectF(p, q).normalized())
                else:
                    painter.drawLine(p, q)
        if self.shape_mode == "redact" and self.cursor_pt is not None and self.shape_start is None:
            painter.setPen(QPen(QColor("#c32844"), 2))
            pt = self.cursor_pt
            painter.drawLine(pt-QPointF(10, 0), pt+QPointF(10, 0))
            painter.drawLine(pt-QPointF(0, 10), pt+QPointF(0, 10))
        if self.shape_mode and self.shape_start is not None and self.cursor_pt is not None:
            p, q = self.shape_start*self.zoom, self.cursor_pt
            rect = QRectF(p, q).normalized()
            painter.setBrush(Qt.NoBrush)
            painter.setPen(QPen(self.shape_color, self.shape_width*self.zoom))
            painter.setOpacity(self.shape_opacity/100)
            if self.shape_mode == "redact":
                painter.setOpacity(1)
                paint_whiteout(painter, rect)
            elif self.shape_mode == "oval":
                painter.drawEllipse(rect)
            elif self.shape_mode == "rect":
                painter.drawRect(rect)
            else:
                painter.drawLine(p, q)
                if self.shape_mode == "arrow":
                    v = q-p
                    theta = math.atan2(v.y(), v.x())
                    length = min(12*self.zoom, math.hypot(v.x(), v.y())/3)
                    for angle in (theta-.5, theta+.5):
                        painter.drawLine(q, q-QPointF(math.cos(angle), math.sin(angle))*length)
        elif self.text_mode and self.cursor_pt is not None and self.draft_text:
            pm = self.draft_text[1]
            painter.setRenderHint(QPainter.SmoothPixmapTransform)
            painter.drawPixmap(QRectF(self.cursor_pt, QSizeF(pm.size())*(self.zoom/3)), pm, QRectF(pm.rect()))
        painter.restore()

    def display_points(self, a, b):
        matrix = self.doc[self.thumbs.currentRow()].rotation_matrix
        points = [fitz.Point(*v)*matrix for v in (a, b)]
        return [QPointF(pt.x, pt.y)*self.zoom for pt in points]

    def shape_handles(self):
        if not self.selected_shape:
            return []
        _, kind, a, b, *_ = self.selected_shape
        p, q = self.display_points(a, b)
        if kind in ("line", "arrow"):
            return [p, q]
        return [p, q, QPointF(p.x(), q.y()), QPointF(q.x(), p.y())]

    def activate_shape(self, record):
        self.clear_word()
        self.selected_shape = record
        _, _, _, _, rgb, width, opacity = record
        color_swatch(self.stroke_color, QColor.fromRgbF(*rgb))
        for field, value in ((self.stroke_width, width), (self.stroke_alpha, round(opacity*100))):
            field.blockSignals(True)
            field.setValue(value)
            field.blockSignals(False)
        self.shape_panel.show()
        self.shape_fade.start()
        self.view.setFocus()
        self.view.viewport().update()

    def choose_stroke(self):
        if self.selected_shape:
            color = QColorDialog.getColor(QColor.fromRgbF(*self.selected_shape[4]), self)
            if color.isValid():
                self.update_stroke(color)

    def update_stroke(self, color=None):
        if not self.selected_shape:
            return
        _, _, a, b, rgb, _, _ = self.selected_shape
        self.change_shape(a, b, color.getRgbF()[:3] if color else rgb,
                          self.stroke_width.value(), self.stroke_alpha.value()/100)

    def change_shape(self, a, b, rgb, width, opacity):
        ref, kind, *_ = self.selected_shape
        row = self.thumbs.currentRow()
        page = self.doc[row]
        snapshot = self.doc.tobytes(deflate=True)
        contents = self.doc.xref_get_key(page.xref, "Contents")[1]
        try:
            draw_pdf_shape(page, kind, fitz.Point(*a), fitz.Point(*b), rgb, width, opacity)
            replacement = list(shape_records(page))[-1]
            refs = page.get_contents()[:-1]
            refs[refs.index(ref)] = replacement[0]
            self.doc.xref_set_key(page.xref, "Contents",
                                   "[" + " ".join(f"{r} 0 R" for r in refs) + "]")
        except (ValueError, RuntimeError, IndexError) as exc:
            self.doc.xref_set_key(page.xref, "Contents", contents)
            self.notify(str(exc))
            self.view.viewport().update()
            return
        self._full_save = True
        self.push_undo(snapshot)
        self.show_page(row)
        self.activate_shape(replacement)

    def begin_shape_drag(self, pos):
        handles = self.shape_handles()
        handle = next((i for i, p in enumerate(handles) if (p-pos).manhattanLength() <= 10), None)
        if handle is None and not self.select_shape(pos):
            return False
        self.shape_drag = (pos, handle)
        self.drag_points = None
        return True

    def drag_shape(self, pos, finish=False):
        origin, handle = self.shape_drag
        p, q = self.shape_handles()[:2]
        bounds = self.page_bounds
        delta = pos-origin
        if handle is None:
            delta.setX(max(-min(p.x(), q.x()), min(delta.x(), bounds.right()-max(p.x(), q.x()))))
            delta.setY(max(-min(p.y(), q.y()), min(delta.y(), bounds.bottom()-max(p.y(), q.y()))))
            p, q = p+delta, q+delta
        else:
            x, y = (p, q, p, q)[handle], (p, q, q, p)[handle]
            x.setX(max(0., min(bounds.right(), x.x()+delta.x())))
            y.setY(max(0., min(bounds.bottom(), y.y()+delta.y())))
        self.drag_points = (p, q)
        self.view.viewport().update()
        if finish:
            self.shape_drag = self.drag_points = None
            if delta.manhattanLength() < 3:
                return
            matrix = self.doc[self.thumbs.currentRow()].derotation_matrix
            a, b = [list(fitz.Point(pt.x()/self.zoom, pt.y()/self.zoom)*matrix) for pt in (p, q)]
            self.change_shape(a, b, *self.selected_shape[4:])

    def finish_stroke(self):
        if self.selected_shape:
            width, alpha = self.selected_shape[-2:]
            if (round(width, 2), round(alpha*100)) != (self.stroke_width.value(), self.stroke_alpha.value()):
                self.update_stroke()

    def select_shape(self, pos):
        from PySide6.QtCore import QRectF
        from PySide6.QtGui import QPainterPath, QPainterPathStroker

        self.clear_shape()
        if not self.doc or self.staged or self.text_mode:
            return False
        for record in reversed(list(shape_records(self.doc[self.thumbs.currentRow()]))):
            _, kind, a, b, _, width, _ = record
            p, q = self.display_points(a, b)
            path = QPainterPath()
            if kind == "rect":
                path.addRect(QRectF(p, q).normalized())
            elif kind == "oval":
                path.addEllipse(QRectF(p, q).normalized())
            else:
                path.moveTo(p)
                path.lineTo(q)
            stroke = QPainterPathStroker()
            stroke.setWidth(width*self.zoom+12)
            if stroke.createStroke(path).contains(pos):
                self.activate_shape(record)
                return True
        return False

    def clear_shape(self):
        self.shape_drag = self.drag_points = None
        self.selected_shape = None
        self.shape_panel.hide()
        self.view.viewport().update()

    def delete_shape(self):
        if not self.selected_shape or not self.doc:
            return
        row = self.thumbs.currentRow()
        snapshot = self.doc.tobytes(deflate=True)
        detach(self.doc[row], self.selected_shape[0])
        self._full_save = True
        self.push_undo(snapshot)
        self.show_page(row)

    def start_shape(self, kind):
        self.clear_word()
        if not self._need() or not self.commit_image():
            return
        self.tbtn.setChecked(False)
        self.clear_shape()
        self.cursor_pt = None
        self.shape_mode, self.shape_start = kind, None
        self.view.setDragMode(QGraphicsView.NoDrag)
        self.notify("Протяните мышью по листу или укажите две точки. Esc — отмена.")

    def shape_options(self):
        color = QColorDialog.getColor(self.shape_color, self)
        if color.isValid():
            self.shape_color = color
        width, ok = QInputDialog.getDouble(self, "Фигуры", "Толщина (пт):",
                                           self.shape_width, .25, 30, 2)
        if ok:
            self.shape_width = width
        value, ok = QInputDialog.getInt(self, "Фигуры", "Непрозрачность, %", self.shape_opacity, 1, 100)
        if ok:
            self.shape_opacity = value

    def shape_click(self, pt):
        if not self.doc or not self.page_bounds.contains(pt):
            return
        if self.shape_start is None:
            self.shape_start = pt / self.zoom
            self.notify("Область: укажите вторую точку.")
            return
        a, b = self.shape_start, pt / self.zoom
        kind = self.shape_mode
        self.view.viewport().repaint()
        if kind != "redact":
            self.cancel_tool()
        if (a-b).manhattanLength() < 1:
            return
        row = self.thumbs.currentRow()
        page = self.doc[row]
        start = fitz.Point(a.x(), a.y()) * page.derotation_matrix
        end = fitz.Point(b.x(), b.y()) * page.derotation_matrix
        color = self.shape_color.getRgbF()[:3]
        snapshot = self.doc.tobytes(deflate=True)
        if kind == "redact":
            if self._protected:
                self.cancel_tool()
                self.notify("Сначала сохраните отдельную незащищённую копию.")
                return
            answer = QMessageBox.question(self, "Замазка",
                    "Очистить выделенное место и заполнить белым? Текст и части изображений "
                    "в области будут удалены. Пересекающие линии могут сохраниться под заливкой. "
                    "Метаданные и другие копии данных не удаляются.")
            self.cancel_tool()
            if answer != QMessageBox.Yes:
                return
            clone = fitz.open(stream=snapshot, filetype="pdf")
            try:
                redact_region(clone[row], start, end)
            except (ValueError, RuntimeError) as exc:
                clone.close()
                QMessageBox.warning(self, "Удаление области", str(exc))
                return
            self.doc.close()
            self.doc = clone
            self._full_save = True
            self.push_undo(snapshot)
            self.show_page(row)
            return
        try:
            draw_pdf_shape(page, kind, start, end, color, self.shape_width, self.shape_opacity/100)
        except (ValueError, RuntimeError) as exc:
            QMessageBox.warning(self, "Фигура", str(exc))
            return
        self.push_undo(snapshot)
        self.show_page(row)
        self.activate_shape(list(shape_records(page))[-1])

    def toggle_guides(self):
        self.guides = not self.guides
        self.view.viewport().update()

    def rename_current(self):
        if not self._need() or not self.path:
            return
        if self._protected or self.pending() or self._revision is not self._saved:
            self.notify("Сначала сохраните документ. Защищённые PDF переименовывайте после закрытия.")
            return
        old = self.path
        name, ok = QInputDialog.getText(self, "Переименовать PDF", "Новое имя:", text=old.stem)
        name = name.strip()
        if not ok or not name:
            return
        if ILLEGAL.search(name) or name in (".", "..") or name.endswith((".", " ")):
            QMessageBox.warning(self, "Имя", "Введите допустимое имя без пути.")
            return
        target = old.with_name(name if name.lower().endswith(".pdf") else name + ".pdf")
        if target == old:
            return
        row = self.thumbs.currentRow()
        data = self.doc.tobytes()
        self.doc.close()
        self.doc = None
        try:
            apply_plan([(old, target)], None)
        except (ValueError, OSError, RuntimeError) as exc:
            self.doc = fitz.open(stream=data, filetype="pdf")
            self._full_save = True
            QMessageBox.warning(self, "Переименование", str(exc))
            return
        self.rename_paths({old: target})
        try:
            self.doc = fitz.open(str(target))
        except (ValueError, RuntimeError, OSError):
            self.doc = fitz.open(stream=data, filetype="pdf")
            self._full_save = True
        self.refresh(row)
        self.notify("Переименовано: " + target.name)

    def find_text(self):
        if not self._need() or not self.commit_image():
            return
        query, ok = QInputDialog.getText(self, "Поиск", "Текст:")
        if not ok or not query.strip():
            return
        first = max(0, self.thumbs.currentRow())
        for row in (*range(first, len(self.doc)), *range(first)):
            page = self.doc[row]
            hits = page.search_for(query)
            if hits:
                self.thumbs.setCurrentRow(row)
                self.show_page(row)
                for hit in hits:
                    r = hit * page.rotation_matrix
                    mark = self.scene.addRect(r.x0*self.zoom, r.y0*self.zoom,
                                              r.width*self.zoom, r.height*self.zoom,
                                              QPen(QColor("#c88500")))
                    mark.setBrush(QColor(255, 202, 44, 80))
                    mark.setZValue(2)
                self.view.centerOn(hits[0].x0*self.zoom, hits[0].y0*self.zoom)
                self.notify(f"Страница {row+1}: найдено {len(hits)}")
                return
        self.notify("Текст не найден.")

    def inline_text(self, row, pos):
        page = self.doc[row]
        try:
            group, _ = text_group(page, pos)
        except ValueError as exc:
            self.notify(str(exc))
            return
        original = " ".join(s["text"] for s in group)
        viewport = self.view.viewport()
        panel = QDialog(self, Qt.Dialog | Qt.FramelessWindowHint)
        panel.setObjectName("editParagraph")
        panel.setStyleSheet("QDialog#editParagraph {border: 1px solid #5389d8;}")
        panel.setWindowTitle("Редактирование абзаца")
        layout = QVBoxLayout(panel)
        field = QTextEdit()
        field.setAcceptRichText(False)
        field.setPlainText(original)
        font = QFont(group[0]["font"].split("+")[-1])
        font.setPixelSize(max(14, min(32, round(group[0]["size"]*self.zoom))))
        field.setFont(font)
        field.setFixedHeight(104)
        layout.addWidget(field)
        preview = QLabel()
        preview.setFixedHeight(116)
        layout.addWidget(preview)
        note = QLabel("Введите текст. Перенос по словам выполняется автоматически.")
        note.setWordWrap(True)
        layout.addWidget(note)
        controls = QHBoxLayout()
        controls.addStretch()
        cancel = QPushButton("Отмена")
        apply = QPushButton("Применить")
        controls.addWidget(cancel)
        controls.addWidget(apply)
        layout.addLayout(controls)
        apply.setEnabled(False)
        cancel.clicked.connect(panel.reject)
        apply.clicked.connect(panel.accept)
        QShortcut(QKeySequence("Ctrl+Return"), panel, lambda: apply.click())
        panel.setFixedWidth(min(570, max(320, viewport.width()-10)))
        snapshot = self.doc.tobytes(deflate=True)
        candidate = None
        timer = QTimer(panel)
        timer.setSingleShot(True)

        def refresh():
            nonlocal candidate
            value = field.toPlainText()
            if value == original:
                return
            try:
                candidate = fitz.open(stream=snapshot, filetype="pdf")
                rect, name, fallback = reflow_text(candidate[row], pos, value)
                rect = (rect + (-4, -4, 4, 4)) & page.rect
                scale = min(3., (panel.width()-38)/rect.width, 114/rect.height)
                pix = candidate[row].get_pixmap(matrix=fitz.Matrix(scale, scale), clip=rect)
                preview.setPixmap(QPixmap.fromImage(QImage(pix.samples, pix.width, pix.height,
                                                            pix.stride, QImage.Format_RGB888).copy()))
                note.setText(("Замена шрифта — " if fallback else "Исходный шрифт — ") + name)
                apply.setEnabled(True)
            except (ValueError, RuntimeError) as exc:
                note.setText(str(exc))

        def changed():
            nonlocal candidate
            if candidate is not None:
                candidate.close()
                candidate = None
            apply.setEnabled(False)
            preview.clear()
            note.setText("Предпросмотр")
            timer.start(240)

        field.textChanged.connect(changed)
        timer.timeout.connect(refresh)
        panel.adjustSize()
        box = group[0]["bbox"]
        anchor = self.view.mapFromScene(QPointF(box[0], box[1])*self.zoom)
        panel.move(viewport.mapToGlobal(type(anchor)(
            max(0, min(anchor.x()-14, viewport.width()-panel.width())),
            max(0, min(anchor.y()-14, viewport.height()-panel.height())))))
        field.setFocus()
        field.selectAll()
        accepted = panel.exec()
        timer.stop()
        panel.deleteLater()
        if accepted and candidate is not None and apply.isEnabled():
            self.doc.close()
            self.doc = candidate
            self._full_save = True
            self.push_undo(snapshot)
            self.show_page(row)
        elif candidate is not None:
            candidate.close()

    def pick_replacement(self, pos):
        if not self.replace_hits or not self.doc or self.staged or self.text_mode:
            return False
        term, boxes = self.replace_hits
        page = self.doc[self.thumbs.currentRow()]
        pt = fitz.Point(pos.x()/self.zoom, pos.y()/self.zoom)*page.derotation_matrix
        for box in boxes:
            if pt in box:
                self.select_word(pos)
                self.replace_at(term, pt)
                return True
        return False

    def replace_text(self, point=None):
        if not self._need() or not self.commit_image():
            return
        page = self.doc[self.thumbs.currentRow()]
        pos = None
        if isinstance(point, QPointF):
            pos = fitz.Point(point.x()/self.zoom, point.y()/self.zoom)*page.derotation_matrix
            return self.inline_text(self.thumbs.currentRow(), pos)
        if self.word:
            self.word_input.setFocus()
            self.word_input.selectAll()
            self.notify("Введите новое значение в поле сверху и нажмите Enter.")
            return
        old, ok = QInputDialog.getText(self, "Замена", "Фрагмент на текущей странице:")
        if not ok or not old.strip():
            return
        matches = page.search_for(old)
        if not matches:
            self.notify("Фрагмент не найден в текстовом слое страницы.")
            return
        if len(matches) > 1:
            self.show_page(self.thumbs.currentRow())
            self.replace_hits = old, matches
            for match in matches:
                box = match * page.rotation_matrix
                mark = self.scene.addRect(box.x0*self.zoom, box.y0*self.zoom, box.width*self.zoom,
                                          box.height*self.zoom, QPen(QColor("#cc8700")))
                mark.setBrush(QColor(255, 202, 44, 80))
            first = matches[0]*page.rotation_matrix
            self.view.centerOn(first.x0*self.zoom, first.y0*self.zoom)
            self.notify(f"Совпадений: {len(matches)}. Нажмите на нужное слово или число.")
            return
        self.replace_at(old, pos)

    def replace_at(self, old, pos):
        page = self.doc[self.thumbs.currentRow()]
        new, ok = QInputDialog.getText(self, "Замена", "Новый текст:", text=old)
        if not ok or not new.strip() or new == old:
            return
        row = self.thumbs.currentRow()
        snapshot = self.doc.tobytes(deflate=True)
        clone = fitz.open(stream=snapshot, filetype="pdf")
        try:
            fallback, size, font = replace_simple_span(clone[row], old, new, pos)
            notice = "В исходном шрифте нет нужных символов или он недоступен. " if fallback else ""
            dialog = QMessageBox(QMessageBox.Question, "Замена текста",
                    f"{notice}Шрифт {font}, {size:.1f} пт. Применить замену?",
                    QMessageBox.Yes | QMessageBox.No, self)
            hits = [box for box in page.search_for(old) if pos is None or pos in box]
            if hits:
                clip = (hits[0] + (-15, -12, 340, 12)) & page.rect
                scale = min(3., 620/clip.width, 200/clip.height)
                preview = clone[row].get_pixmap(matrix=fitz.Matrix(scale, scale), clip=clip)
                dialog.setIconPixmap(QPixmap.fromImage(QImage(preview.samples, preview.width,
                        preview.height, preview.stride, QImage.Format_RGB888).copy()))
            if dialog.exec() != QMessageBox.Yes:
                clone.close()
                return
        except (ValueError, RuntimeError) as exc:
            clone.close()
            QMessageBox.warning(self, "Замена", str(exc))
            return
        self.doc.close()
        self.doc = clone
        self._full_save = True
        self.push_undo(snapshot)
        self.show_page(row)

    def replace_original_image(self):
        if not self._need() or not self.commit_image():
            return
        if self._protected:
            self.notify("Для защищённого PDF требуется отдельная незащищённая копия.")
            return
        row = self.thumbs.currentRow()
        page = self.doc[row]
        images = [image for image in page.get_image_info(xrefs=True) if image["xref"]]
        if not images:
            self.notify("На странице нет доступных исходных изображений.")
            return
        labels = [f'{i+1}: {image["width"]}×{image["height"]} px, '
                  f'x={image["bbox"][0]:.0f}, y={image["bbox"][1]:.0f}'
                  for i, image in enumerate(images)]
        label, ok = QInputDialog.getItem(self, "Заменить изображение", "Исходное изображение:",
                                         labels, 0, False)
        if not ok:
            return
        ref = images[labels.index(label)]["xref"]
        filename, _ = QFileDialog.getOpenFileName(self, "Новое изображение", "",
                                                    "Изображения (*.png *.jpg *.jpeg *.bmp *.webp)")
        if not filename:
            return
        snapshot = self.doc.tobytes(deflate=True)
        clone = fitz.open(stream=snapshot, filetype="pdf")
        try:
            count = sum(info["xref"] == ref for p in clone for info in p.get_image_info(xrefs=True))
            if count > 1 and QMessageBox.question(self, "Повторяющееся изображение",
                    f"Заменить все вхождения в документе ({count})?") != QMessageBox.Yes:
                clone.close()
                return
            replace_unique_image(clone, row, ref, picture_bytes(filename), shared=count > 1)
        except (ValueError, RuntimeError, OSError) as exc:
            clone.close()
            QMessageBox.warning(self, "Изображение", str(exc))
            return
        self.doc.close()
        self.doc = clone
        self._full_save = True
        self.push_undo(snapshot)
        self.show_page(row)

    def stop_ocr(self, message="Распознавание отменено"):
        task, self.ocr_task = self.ocr_task, None
        self.ocr_timer.stop()
        self.ocr_panel.hide()
        self.ocr_button.setEnabled(True)
        if task:
            try:
                task.close()
            except (OSError, ValueError):
                LOG.warning("OCR cleanup failed", exc_info=True)
            if message:
                self.notify(message)

    def start_ocr(self, rows, language, target=None, report=False):
        if self.ocr_task:
            self.notify("OCR уже выполняется. Дождитесь результата или нажмите «Отменить OCR».")
            return
        self.ocr_task = OcrTask(self, rows, language, target, report)
        self.ocr_label.setText("OCR • Подготовка документа")
        self.ocr_progress.setRange(0, 0)
        self.ocr_button.setEnabled(False)
        self.ocr_panel.show()
        self.ocr_timer.start()

    def poll_ocr(self):
        task = self.ocr_task
        if not task:
            return
        if not self.doc or task.key[0] is not self._revision or (
                not task.target and task.key[1] != self.thumbs.currentRow()):
            self.stop_ocr("OCR отменён — страница или документ изменились.")
            return
        try:
            if task.process is None:
                task.start(self)
                return
            done = task.poll()
            seconds = int(time.monotonic()-task.started)
            if task.index < 0:
                status = "Запуск распознавания"
            elif task.index == len(task.rows):
                status = "Проверка копии"
            else:
                status = f"Страница {task.rows[task.index]+1}"
                if len(task.rows) > 1:
                    status += f"  •  {task.index+1} из {len(task.rows)}"
                    self.ocr_progress.setRange(0, len(task.rows))
                    self.ocr_progress.setValue(task.index)
            mode = "Повтор OCR (до 180 dpi)" if task.retry else "OCR"
            self.ocr_label.setText(f"{mode}  •  {status}  •  {seconds} с")
            if not done:
                return
            if task.target:
                _move_new(task.output, task.target)
                self.stop_ocr("Поисковая копия сохранена: " + task.target.name)
                return
        except (OSError, RuntimeError, ValueError, MemoryError) as exc:
            if isinstance(exc, OcrDisconnected) and not task.target and not task.retry:
                self.stop_ocr(None)
                self.start_ocr(task.rows, task.language, report=task.report)
                self.ocr_task.retry = True
                self.ocr_label.setText("Повтор OCR по копии страницы")
                return
            LOG.warning("OCR failed", exc_info=True)
            self.stop_ocr("Ошибка OCR: " + str(exc))
            if isinstance(exc, OcrDisconnected) and task.retry:
                try:
                    native = page_words(self.doc[task.rows[0]])
                except (RuntimeError, ValueError, MemoryError, fitz.mupdf.FzErrorBase):
                    LOG.warning("PDF text extraction failed", exc_info=True)
                    native = []
                if native:
                    self.ocr_words, self.ocr_key = native, task.key
                    self.view.viewport().update()
                    self.notify(f"Текстовый слой PDF — {len(native)} слов. Нажмите на нужное слово.")
                    QMessageBox.warning(self, "OCR", f"{exc}\nПоказан встроенный текст PDF. "
                                        "Текст внутри изображений мог остаться нераспознанным.")
                    if task.report:
                        self.ocr_report()
                    return
            QMessageBox.warning(self, "OCR", str(exc))
            return
        self.stop_ocr(None)
        if not task.words:
            self.notify("OCR не нашёл слов на странице.")
            QMessageBox.information(self, "OCR", "Слова не найдены. Проверьте качество и поворот скана.")
            return
        self.ocr_words = task.words
        self.ocr_key = task.key
        self.view.viewport().update()
        self.notify(f"OCR: найдено слов и чисел — {len(task.words)}. Нажмите на подчёркнутое слово.")
        if task.report:
            self.ocr_report()

    def ocr_page(self, *, report=False):
        if not self._need() or not self.commit_image():
            return
        self.cancel_tool()
        self.start_ocr([self.thumbs.currentRow()], "rus+eng", report=report)

    def ocr_report(self):
        if not self.has_ocr():
            self.ocr_page(report=True)
            return
        if self.has_ocr():
            lines = []
            previous = None
            for box, value, _ in self.ocr_words:
                if previous is None or box.x0 < previous.x0 or box.y0 >= previous.y1:
                    lines.append([])
                lines[-1].append(value)
                previous = box
            self.show_report("Распознанный текст", "\n".join(" ".join(line) for line in lines))

    def ocr_searchable(self):
        if not self._need() or not self.commit_image():
            return
        if self._protected:
            self.notify("Для защищённых документов сначала сохраните отдельную копию.")
            return
        scope, ok = QInputDialog.getItem(self, "OCR", "Страницы:",
                                         ["Весь документ", "Текущая", "Выбранные"], 0, False)
        if not ok:
            return
        rows = {"Весь документ": range(len(self.doc)), "Текущая": [self.thumbs.currentRow()],
                "Выбранные": self._rows()}[scope]
        if QMessageBox.question(self, "OCR", f"Создать отдельный PDF ({len(rows)} стр.) с "
                "поисковым текстовым слоем? Страница станет растровой, оригинал не изменится.") != QMessageBox.Yes:
            return
        lang, ok = QInputDialog.getItem(self, "OCR", "Язык:", ["rus+eng", "eng", "rus"], 0, False)
        if not ok:
            return
        name, _ = QFileDialog.getSaveFileName(self, "Поисковая копия", "", "PDF (*.pdf)")
        if not name:
            return
        target = Path(name)
        if target.suffix.lower() != ".pdf":
            target = target.with_suffix(".pdf")
        if target.exists() or (self.path and target.resolve() == self.path.resolve()):
            QMessageBox.warning(self, "OCR", "Выберите новое имя; существующий файл не заменяется.")
            return
        self.start_ocr(rows, lang, target=target)

    def show_report(self, title, result):
        dialog = QDialog(self)
        dialog.setWindowTitle(title)
        layout = QVBoxLayout(dialog)
        edit = QTextEdit()
        edit.setPlainText(result)
        edit.setReadOnly(True)
        layout.addWidget(edit)
        buttons = QDialogButtonBox(QDialogButtonBox.Close)
        buttons.button(QDialogButtonBox.Close).setText("Закрыть")
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(buttons)
        dialog.resize(640, 450)
        dialog.exec()
        dialog.deleteLater()

    def compare_pdf(self):
        if not self._need() or not self.commit_image():
            return
        name, _ = QFileDialog.getOpenFileName(self, "Сравнить с PDF", "", "PDF (*.pdf)")
        if not name:
            return
        try:
            with fitz.open(name) as other:
                result = compare_documents(self.doc, other)
                view_changes(self, self.doc, other, result)
        except (ValueError, RuntimeError, OSError) as exc:
            QMessageBox.warning(self, "Сравнение", str(exc))
            return


    def edit_shape(self):
        if not self._need() or not self.commit_image():
            return
        row = self.thumbs.currentRow()
        records = list(shape_records(self.doc[row]))
        if not records:
            self.notify("На листе нет фигур с сохранёнными свойствами.")
            return
        labels = {"rect": "Прямоугольник", "oval": "Эллипс", "line": "Линия", "arrow": "Стрелка"}
        dialog = QDialog(self)
        dialog.setWindowTitle("Фигуры на странице")
        form = QFormLayout(dialog)
        select = QComboBox()
        for i, (_, kind, a, b, _, _, _) in enumerate(records):
            select.addItem(f"{i+1}. {labels[kind]} ({a[0]/MM:.1f}, {a[1]/MM:.1f} мм)")
        if self.selected_shape in records:
            select.setCurrentIndex(records.index(self.selected_shape))
        form.addRow("Фигура", select)
        fields = []
        for label in ("Начало X", "Начало Y", "Конец X", "Конец Y", "Толщина"):
            spin = QDoubleSpinBox()
            spin.setDecimals(3)
            spin.setRange(*((.25, 30) if label == "Толщина" else (-40000, 40000)))
            spin.setSuffix(" пт" if label == "Толщина" else " мм")
            fields.append(spin)
            form.addRow(label, spin)
        color = QPushButton()
        form.addRow("Цвет", color)
        opacity = opacity_field()
        form.addRow("Непрозрачность", opacity)

        def refresh():
            _, _, a, b, rgb, width, alpha = records[select.currentIndex()]
            opacity.setValue(round(alpha*100))
            for spin, value in zip(fields, [v/MM for v in a+b]+[width]):
                spin.setValue(value)
            color.setText(QColor.fromRgbF(*rgb).name())
            color_swatch(color, QColor(color.text()))

        def choose():
            chosen = QColorDialog.getColor(QColor(color.text()), dialog)
            if chosen.isValid():
                color.setText(chosen.name())
                color_swatch(color, chosen)

        color.clicked.connect(choose)
        select.currentIndexChanged.connect(refresh)
        refresh()
        delete = QCheckBox("Удалить выбранную фигуру")
        form.addRow(delete)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("Применить")
        buttons.button(QDialogButtonBox.Cancel).setText("Отмена")
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        form.addRow(buttons)
        accepted = dialog.exec()
        dialog.deleteLater()
        if not accepted:
            return
        ref, kind, *_ = records[select.currentIndex()]
        coords = [s.value()*MM for s in fields[:4]]
        snapshot = self.doc.tobytes(deflate=True)
        clone = fitz.open(stream=snapshot, filetype="pdf")
        try:
            page = clone[row]
            detach(page, ref)
            if not delete.isChecked():
                draw_pdf_shape(page, kind, fitz.Point(*coords[:2]), fitz.Point(*coords[2:]),
                               QColor(color.text()).getRgbF()[:3], fields[-1].value(), opacity.value()/100)
        except (RuntimeError, ValueError) as exc:
            clone.close()
            QMessageBox.warning(self, "Фигуры", str(exc))
            return
        self.doc.close()
        self.doc = clone
        self._full_save = True
        self.push_undo(snapshot)
        self.show_page(row)

    def recovery_data(self):
        data = self.doc.tobytes(deflate=True)
        if not self.pending():
            return data
        with fitz.open(stream=data, filetype="pdf") as clone:
            page = clone[self.staged_row]
            if self.edit_ref:
                detach(page, self.edit_ref)
            x, y, w, h, angle, style = self.state()
            put_picture(page, self.image_data, x, y, w*MM, h*MM, angle, bool(style))
            remember_layer(page, x, y, w*MM, h*MM, angle, style, self.image_data)
            return clone.tobytes(deflate=True)

    def recovery_dir(self):
        return Path(QStandardPaths.writableLocation(QStandardPaths.AppDataLocation)) / "recovery"

    def write_recovery(self):
        # Recovery is local, never uploads or decrypts protected PDFs.
        if (not self.doc or not self.path or self._protected or not self.isEnabled()
                or not self.isVisible()):
            return
        if self._revision is self._saved and not self.pending():
            self.clear_recovery()
            return
        try:
            directory = self.recovery_dir()
            directory.mkdir(mode=0o700, parents=True, exist_ok=True)
            if not getattr(self, "_recovery_file", None):
                self._recovery_file = directory / (uuid.uuid4().hex + ".pdf")
            with tempfile.NamedTemporaryFile(dir=directory, delete=False) as handle:
                temp = Path(handle.name)
                try:
                    handle.write(self.recovery_data())
                except BaseException:
                    handle.close()
                    temp.unlink(missing_ok=True)
                    raise
            try:
                os.replace(temp, self._recovery_file)
            finally:
                temp.unlink(missing_ok=True)
        except (ValueError, RuntimeError, OSError):
            LOG.warning("Recovery snapshot failed", exc_info=True)

    def clear_recovery(self):
        path = getattr(self, "_recovery_file", None)
        if path:
            try:
                path.unlink(missing_ok=True)
            except OSError:
                LOG.warning("Recovery cleanup failed", exc_info=True)
            self._recovery_file = None

    def recover_copy(self):
        name, _ = QFileDialog.getOpenFileName(self, "Восстановить отдельную копию",
                                              str(self.recovery_dir()), "PDF (*.pdf)")
        if name:
            self.open_pdf(name)

    def set_text_mode(self, on):
        if on:
            self.shape_mode = self.shape_start = None
        if on and not self.commit_image():
            self.tbtn.setChecked(False)
            return
        self.text_mode = on
        self.clear_word()
        self.clear_shape()
        if on:
            if not self._need():
                self.tbtn.setChecked(False)
                return
            style = ["Текст", self.font().family(), 14, "#000000", False, False, False, 100]
            self.draft_text = (*self.text_preview(style), style)
            self.show_label(style)
            self.label_input.setFocus()
            self.label_input.selectAll()
            self.notify("Введите надпись сверху, настройте шрифт и нажмите на лист.")
        else:
            self.draft_text = None
            if not self.staged:
                self.format_panel.hide()
        self.view.viewport().update()
        self.view.setDragMode(QGraphicsView.NoDrag if on else QGraphicsView.ScrollHandDrag)

    def canvas_click(self, pt):
        if self.shape_mode:
            self.shape_click(pt)
            return
        if self.text_mode and self.doc and self.page_bounds.contains(pt):
            if not self.label_input.text().strip():
                self.notify("Сначала введите надпись.")
                return
            draft = self.draft_text
            self.tbtn.setChecked(False)
            if draft:
                data, pm, style = draft
                self.begin_object(data, pm, style)
                self.iw.setValue(pm.width()/3/MM)
                self.resize_staged()
                self.staged.setPos(pt + QPointF(pm.width()/6, pm.height()/6)*self.zoom)
                self.status()
        elif self.doc and not self.staged and not self.text_mode:
            self.select_word(pt)

    def text_preview(self, style):
        data = lettering(style)
        with fitz.open(stream=data, filetype="pdf") as pdf:
            pix = pdf[0].get_pixmap(matrix=fitz.Matrix(3,3), alpha=True)
            pm = QPixmap.fromImage(QImage(pix.samples, pix.width, pix.height, pix.stride,
                                          QImage.Format_RGBA8888_Premultiplied).copy())
        return data, pm

    def edit_text(self, point=None):
        dlg = TextDialog(self)
        if self.style:
            text, family, size, color = self.style[:4]
            for checkbox, checked in zip(dlg.formats, self.style[4:]):
                checkbox.setChecked(checked)
            dlg.txt.setPlainText(text)
            if len(self.style) >= 8:
                dlg.opacity.setValue(self.style[7])
            dlg.family.setCurrentFont(QFont(family))
            dlg.size.setValue(size)
            dlg.color = QColor(color)
            color_swatch(dlg.cbtn, dlg.color)
            dlg.setWindowTitle("Изменить надпись")
        with FileDialogGuard():
            accepted = dlg.exec()
            dlg.deleteLater()
            if accepted != QDialog.Accepted or not dlg.txt.toPlainText().strip():
                return
        style = [dlg.txt.toPlainText(), dlg.family.currentFont().family(),
                 dlg.size.value(), dlg.color.name(),
                 *(checkbox.isChecked() for checkbox in dlg.formats), dlg.opacity.value()]
        try:
            data, pm = self.text_preview(style)
        except Exception as exc:
            LOG.warning("Operation failed", exc_info=True)
            QMessageBox.warning(self, "Текст", str(exc))
            return
        if not self.staged and self.text_mode:
            self.draft_text = data, pm, style
            self.cursor_pt = self.view.mapToScene(self.view.viewport().rect().center())
            self.notify("Наведите надпись на лист и щёлкните для размещения. Esc — отмена.")
            return
        if self.staged:
            self.show_label(style)
            self.style, self.image_data, self.staged_orig = style, data, pm
            center = self.staged.pos()
            self.staged.setPixmap(pm)
        else:
            self.begin_object(data, pm, style)
            center = point + QPointF(pm.width()/6, pm.height()/6)*self.zoom
        self.lock_ratio.setChecked(True)
        self.iw.setValue(pm.width()/3/MM)
        self.resize_staged()
        self.staged.setPos(center)
        self.status()

    def zoom_by(self, d):
        self.set_zoom(self.zoom * (1.25 if d > 0 else 0.8))

    def set_zoom(self, value):
        zoom = min(6.0, max(0.3, value))
        if zoom == self.zoom:
            return
        item = self.staged
        if item:
            center = item.pos() / self.zoom
            self.scene.removeItem(item)
            self.staged = None
        anchor = self.view.mapToScene(self.view.viewport().rect().center()) / self.zoom
        self.zoom = zoom
        blocked = self.zoom_field.blockSignals(True)
        self.zoom_field.setValue(round(zoom * 100))
        self.zoom_field.blockSignals(blocked)
        self.show_page(self.thumbs.currentRow())
        self.view.centerOn(anchor * zoom)
        if item:
            if self.edit_ref:
                with fitz.open(stream=self.doc.tobytes(), filetype="pdf") as clone:
                    detach(clone[self.staged_row], self.edit_ref)
                    self.scene.clear()
                    self.scene.addPixmap(self._render_page(clone[self.staged_row], zoom))
                    self.layout_neighbors(self.staged_row)
            self.staged = item
            self.scene.addItem(item)
            item.setPos(center * zoom)
            self.resize_staged()
            self.view.setDragMode(QGraphicsView.NoDrag)

    def save(self):
        if not self._need() or not self.commit_image():
            return
        try:
            if self.path and (self._full_save or not self.doc.name) and not self._protected:
                self._write_pdf(self.path)
                return
            if (self.path and not self._full_save and self.doc.name
                    and self.doc.can_save_incrementally()):
                self.doc.saveIncr()
                self._saved = self._revision
                self.clear_recovery()
                self.status()
                msg, box = str(self.path), QMessageBox.information
            else:
                self.save_as()
                return
        except Exception as e:
            LOG.warning("Operation failed", exc_info=True)
            msg, box = f"{type(e).__name__}: {e}", QMessageBox.critical
        with FileDialogGuard():
            box(self, "Сохранено" if box is QMessageBox.information else "Ошибка", msg)

    def save_as(self):
        if not self._need() or not self.commit_image():
            return
        with FileDialogGuard():
            f, _ = QFileDialog.getSaveFileName(
                self, "Сохранить как",
                str(self.path or (Path(last_dir("save") or ".") / "document.pdf")),
                "PDF (*.pdf)")
            if not f:
                return
            remember_dir("save", f)
        target = Path(f)
        if target.suffix.lower() != ".pdf":
            target = target.with_suffix(".pdf")
            if target.exists() and QMessageBox.question(
                    self, "Перезапись", f"Заменить {target}?") != QMessageBox.Yes:
                return
        if self._protected:
            if self.path and target.resolve() == self.path.resolve():
                return QMessageBox.warning(self, "Пароль",
                    "Для полной перезаписи защищённого PDF выбери другое имя.")
            if QMessageBox.question(self, "Пароль",
                    "Сохранить отдельную копию без пароля?") != QMessageBox.Yes:
                return
        self._write_pdf(target)

    def _write_pdf(self, target: Path):
        try:
            data = self.doc.tobytes(garbage=4, deflate=True)
        except Exception as e:
            LOG.warning("Operation failed", exc_info=True)
            with FileDialogGuard():
                QMessageBox.critical(self, "Ошибка", f"{type(e).__name__}: {e}")
            return
        tmp = target.with_name(f".__tmp_{uuid.uuid4().hex}.pdf")
        try:
            tmp.write_bytes(data)
        except Exception as e:
            LOG.warning("Operation failed", exc_info=True)
            try:
                tmp.unlink(missing_ok=True)
            except OSError:
                pass
            with FileDialogGuard():
                QMessageBox.critical(self, "Ошибка", f"{type(e).__name__}: {e}")
            return
        # Закрываем документ ДО подмены файла: на Windows иначе «файл занят»
        old_doc = self.doc
        self.doc = None
        try:
            old_doc.close()
        except Exception:
            LOG.warning("Failed to close document before replacing file", exc_info=True)
        try:
            os.replace(tmp, target)
        except Exception as e:
            LOG.warning("Operation failed", exc_info=True)
            try:
                tmp.unlink(missing_ok=True)
            except OSError:
                pass
            try:
                self.doc = fitz.open(stream=data, filetype="pdf")
            except Exception:
                LOG.warning("Operation failed", exc_info=True)
                self.doc = None
                self.path = None
            self.refresh(self.thumbs.currentRow())
            with FileDialogGuard():
                QMessageBox.critical(self, "Ошибка", f"{type(e).__name__}: {e}")
            return
        try:
            new_doc = fitz.open(str(target))
        except Exception:
            LOG.warning("Operation failed", exc_info=True)
            # Файл записан, но не открывается — держим вкладку живой из снимка
            try:
                new_doc = fitz.open(stream=data, filetype="pdf")
            except Exception as e:
                LOG.warning("Operation failed", exc_info=True)
                self.doc = None
                self.path = None
                self.refresh()
                with FileDialogGuard():
                    QMessageBox.critical(self, "Ошибка",
                                         f"Файл записан:\n{target}\n\n"
                                         f"Но открыть не удалось: {e}")
                return
        self.doc = new_doc
        self._saved = self._revision
        self.clear_recovery()
        self.path, self.undo_stack, self.redo_stack = target, [], []
        self.track_document(target)
        self._full_save = self._protected = False
        self.refresh(self.thumbs.currentRow())
        with FileDialogGuard():
            QMessageBox.information(self, "Сохранено", str(target))


class RenameTab(QWidget):
    def __init__(self):
        super().__init__()
        self.files: list[Path] = []
        self.plan = []
        self._plan_error = ""
        root = QVBoxLayout(self)
        bar = QHBoxLayout()
        for t, s in (("Добавить файлы", self.add_files), ("Добавить папку", self.add_folder),
                     ("Убрать выбранные", self.remove_sel), ("Очистить", self.clear),
                     ("📋 Экспорт списка", self.export_list)):
            b = QPushButton(t)
            b.clicked.connect(s)
            bar.addWidget(b)
        bar.addStretch()
        root.addLayout(bar)
        g = QGroupBox("Переименование")
        g.setFixedWidth(330)
        f = QFormLayout(g)
        self.tpl = QLineEdit("{name}")
        self.pat = QLineEdit()
        self.rep = QLineEdit()
        self.pre = QLineEdit()
        self.suf = QLineEdit()
        self.case = QComboBox()
        self.case.addItems(["как есть", "lower", "upper"])
        self.tr = QCheckBox("Кириллица → латиница")
        self.start = QSpinBox()
        self.start.setRange(0, 99999)
        self.start.setValue(1)
        f.addRow("Шаблон:", self.tpl)
        f.addRow("Regex найти:", self.pat)
        f.addRow("Заменить на:", self.rep)
        f.addRow("Префикс:", self.pre)
        f.addRow("Суффикс:", self.suf)
        f.addRow("Регистр:", self.case)
        f.addRow("Старт нумерации:", self.start)
        f.addRow("", self.tr)
        hints = QLabel("Поля шаблона\n{name}  {i:03}  {date}  {exif_date}\n{pages}  {title}  {head}  {parent}  {ext}")
        hints.setObjectName("secondary")
        f.addRow(hints)
        body = QHBoxLayout()
        listing = QVBoxLayout()
        body.addLayout(listing,1)
        body.addWidget(g)
        root.addLayout(body,1)
        self.filter_edit = QLineEdit()
        self.filter_edit.setPlaceholderText("🔍 Фильтр по имени...")
        self.filter_edit.textChanged.connect(self._apply_filter)
        listing.addWidget(self.filter_edit)
        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(["Исходное имя", "Новое имя", "Размер"])
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        self.table.setShowGrid(False)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        listing.addWidget(self.table,1)
        b2 = QHBoxLayout()
        for t, s in (("Предпросмотр", self.preview), ("Переименовать", self.apply),
                     ("↩ Откатить по логу", self.undo)):
            b = QPushButton(t)
            b.clicked.connect(s)
            b2.addWidget(b)
        self.status = QLabel("Файлов: 0")
        b2.addWidget(self.status)
        b2.addStretch()
        root.addLayout(b2)
        # Live-превью с debounce 300ms
        self._preview_timer = QTimer(self)
        self._preview_timer.setSingleShot(True)
        self._preview_timer.setInterval(300)
        self._preview_timer.timeout.connect(self.preview)
        for w in (self.tpl, self.pat, self.rep, self.pre, self.suf):
            w.textChanged.connect(self._schedule_preview)
        self.case.currentTextChanged.connect(self._schedule_preview)
        self.tr.toggled.connect(self._schedule_preview)
        self.start.valueChanged.connect(self._schedule_preview)

    def _schedule_preview(self):
        self._preview_timer.start()

    def _apply_filter(self, text: str):
        text = text.lower()
        for r in range(self.table.rowCount()):
            item = self.table.item(r, 0)
            if item:
                self.table.setRowHidden(r, text not in item.text().lower())

    def add_files(self):
        fs, _ = QFileDialog.getOpenFileNames(
            self, "Файлы", last_dir("open"),
            "Документы (*.pdf *.docx *.doc *.rtf *.odt *.jpg *.jpeg *.png)")
        if fs:
            remember_dir("open", fs[0])
            self.files = sorted(set(self.files) | {Path(f) for f in fs})
            self.preview()

    def add_folder(self):
        d = QFileDialog.getExistingDirectory(self, "Папка", last_dir("open"))
        if d:
            remember_dir("open", d)
            self.files = sorted(set(self.files)
                                | set(iter_files(Path(d), PDF_EXT | DOC_EXT | IMG_EXT)))
            self.preview()

    def add_paths(self, paths):
        self.files = sorted(set(self.files) | {p for p in paths
                                               if p.suffix.lower() in PDF_EXT | DOC_EXT | IMG_EXT})
        self.preview()

    def remove_sel(self):
        rows = {i.row() for i in self.table.selectedIndexes()
                if not self.table.isRowHidden(i.row())}
        keep = [p for k, p in enumerate(self.files) if k not in rows]
        self.files = keep
        self.preview()

    def clear(self):
        self.files = []
        self.preview()

    def export_list(self):
        if not self.files:
            return
        f, _ = QFileDialog.getSaveFileName(
            self, "Экспорт списка", last_dir("save") or "",
            "CSV (*.csv);;Текст (*.txt)")
        if not f:
            return
        remember_dir("save", f)
        p = Path(f)
        if p.suffix.lower() == ".csv":
            with open(p, "w", newline="", encoding="utf-8-sig") as fh:
                w = csv.writer(fh)
                w.writerow(["Исходное", "Новое"])
                mapping = dict(self.plan)
                for fp in self.files:
                    w.writerow([fp.name, mapping.get(fp, fp).name])
        else:
            p.write_text("\n".join(fp.name for fp in self.files), encoding="utf-8")
        QMessageBox.information(self, "Экспорт", f"Сохранено: {p}")

    def preview(self):
        self._preview_timer.stop()
        self._plan_error = ""
        try:
            self.plan = build_plan(self.files, self.tpl.text(), self.pat.text(),
                                   self.rep.text(), self.pre.text(), self.suf.text(),
                                   self.case.currentText(), self.tr.isChecked(),
                                   self.start.value())
        except Exception as e:
            LOG.warning("Operation failed", exc_info=True)
            self.plan = []
            self._plan_error = str(e)
        self.table.setRowCount(len(self.files))
        mapping = dict(self.plan)
        for r, p in enumerate(self.files):
            self.table.setItem(r, 0, QTableWidgetItem(p.name))
            self.table.setItem(r, 1, QTableWidgetItem(mapping.get(p, p).name))
            try:
                self.table.setItem(r, 2, QTableWidgetItem(fmt_size(p.stat().st_size)))
            except OSError:
                self.table.setItem(r, 2, QTableWidgetItem("—"))
        if self._plan_error:
            self.status.setStyleSheet("color:#c33")
            self.status.setText(f"⚠ {self._plan_error}")
        else:
            self.status.setStyleSheet("")
            self.status.setText(f"Файлов: {len(self.files)} | к переименованию: {len(self.plan)}")
        self._apply_filter(self.filter_edit.text())

    def apply(self):
        self.preview()
        if self._plan_error:
            return QMessageBox.warning(self, "Правила", self._plan_error)
        if not self.plan:
            return QMessageBox.information(self, "Нечего делать", "Изменений нет.")
        if QMessageBox.question(self, "Подтвердить",
                                f"Переименовать файлов: {len(self.plan)}?") != QMessageBox.Yes:
            return
        log = self.plan[0][0].parent / f"rename_{datetime.now():%Y%m%d_%H%M%S_%f}.csv"
        try:
            apply_plan(self.plan, log)
        except Exception as e:
            LOG.warning("Operation failed", exc_info=True)
            return QMessageBox.critical(self, "Ошибка", str(e))
        mapping = dict(self.plan)
        self.files = [mapping.get(p, p) for p in self.files]
        if isinstance(self.window(), Main):
            self.window().editor.rename_paths(mapping)
        self.preview()
        QMessageBox.information(self, "Готово",
                                f"Переименовано: {len(mapping)}\nЛог отката: {log}")

    def undo(self):
        f, _ = QFileDialog.getOpenFileName(self, "Лог переименования",
                                           last_dir("open"), "CSV (*.csv)")
        if f:
            try:
                n, skipped = undo_log(Path(f))
            except Exception as exc:
                LOG.warning("Operation failed", exc_info=True)
                return QMessageBox.critical(self, "Откат", str(exc))
            self.files = []
            self.preview()
            msg = f"Возвращено имён: {n}"
            if skipped:
                msg += f" (пропущено: {skipped})"
            QMessageBox.information(self, "Откат", msg)


def facsimile_docx(source, target):
    """Keep the original page layout for forms and scanned documents."""
    from io import BytesIO

    from docx import Document
    from docx.enum.section import WD_SECTION
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls
    from docx.shared import Pt

    doc = Document()
    with fitz.open(str(source)) as pdf:
        for index, page in enumerate(pdf):
            width, height = page.rect.width, page.rect.height
            section = doc.add_section(WD_SECTION.NEW_PAGE) if index else doc.sections[0]
            section.page_width, section.page_height = Pt(width), Pt(height)
            section.left_margin = section.right_margin = Pt(0)
            section.top_margin = section.bottom_margin = Pt(0)
            section.header_distance = section.footer_distance = Pt(0)
            scale = min(2.5, 4000 / max(width, height))
            image = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
            paragraph = doc.add_paragraph()
            fmt = paragraph.paragraph_format
            fmt.space_before = fmt.space_after = Pt(0)
            fmt.line_spacing = Pt(1)
            run = paragraph.add_run()
            run.font.size = Pt(1)
            # Anchor to the physical page. Inline images shift with font metrics in Writer.
            inline = run.add_picture(BytesIO(image.tobytes("png")), width=Pt(width), height=Pt(height))._inline
            anchor = parse_xml(f"""
                <wp:anchor {nsdecls('wp')} distT="0" distB="0" distL="0" distR="0"
                    simplePos="0" relativeHeight="0" behindDoc="1" locked="0"
                    layoutInCell="1" allowOverlap="1">
                    <wp:simplePos x="0" y="0"/>
                    <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>
                    <wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>
                </wp:anchor>""")
            anchor.append(inline.extent)
            anchor.append(parse_xml(f'<wp:wrapNone {nsdecls("wp")}/>'))
            anchor.extend(list(inline))
            inline.getparent().replace(inline, anchor)
    doc.save(str(target))


def source_lines(source):
    """Map unique horizontal text lines to their original underline positions."""
    lines = {}
    with fitz.open(str(source)) as pdf:
        for page in pdf:
            rules = [d["rect"] for d in page.get_drawings()
                     if d["rect"].height <= 1.5 and d["rect"].width >= 3]
            for block in page.get_text("rawdict", flags=fitz.TEXTFLAGS_RAWDICT & ~fitz.TEXT_PRESERVE_IMAGES)["blocks"]:
                for line in block.get("lines", []):
                    if line["dir"][0] < .99:
                        continue
                    left, _, right, _ = line["bbox"]
                    chars = []
                    marked = set()
                    for span in line["spans"]:
                        base = span["origin"][1]
                        nearby = [r for r in rules if 0.2 < r.y0 - base <= span["size"] * .2
                                  and r.x0 >= left - 3 and r.x1 <= right + 3]
                        for char in span["chars"]:
                            mid = (char["bbox"][0] + char["bbox"][2])/2
                            if any(r.x0 <= mid <= r.x1 for r in nearby):
                                marked.add(len(chars))
                            chars.append(char["c"])
                    key = "".join(chars).rstrip()
                    lines[key] = (marked, right - left >= .8 * page.rect.width) if key not in lines else None
    return lines


def editable_docx(source, target):
    from copy import deepcopy
    from itertools import groupby

    from docx import Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.text.paragraph import Paragraph
    from docx.text.run import Run
    from pdf2docx import Converter

    converter = Converter(str(source))
    try:
        converter.convert(str(target), line_break_free_space_ratio=0.02, ignore_page_error=False)
    finally:
        converter.close()
    lines = source_lines(source)
    doc = Document(str(target))
    for node in doc.element.body.iter(qn("w:p")):
        paragraph = Paragraph(node, doc)
        text = paragraph.text.rstrip()
        match = lines.get(text)
        if match is None or not text:
            continue
        marked, near_edge = match
        offset = 0
        for run in paragraph.runs:
            content = run.text
            start = offset
            offset += len(content)
            if not content or any(child.tag not in (qn("w:rPr"), qn("w:t")) for child in run._r):
                continue
            if near_edge and len(text) >= 55:
                props = run._r.get_or_add_rPr()
                if props.find(qn("w:w")) is None:
                    scale = OxmlElement("w:w")
                    scale.set(qn("w:val"), "97")
                    props.append(scale)
            if not marked or run.underline or not any(i in marked for i in range(start, offset)):
                continue
            for underlined, group in groupby(range(start, offset), key=marked.__contains__):
                fragment = deepcopy(run._r)
                run._r.addprevious(fragment)
                part = Run(fragment, paragraph)
                part.text = "".join(content[i-start] for i in group)
                if underlined:
                    part.underline = True
            paragraph._p.remove(run._r)
    doc.save(str(target))


class ConvertTab(QWidget):
    """Конвертация PDF ⇄ Word. Пачки по 20, fallback по одному при таймауте."""

    def __init__(self):
        super().__init__()
        self.files: list[Path] = []
        self.worker = None
        self._start_time: float | None = None
        root = QVBoxLayout(self)
        top = QFormLayout()
        self.mode = QComboBox()
        self.mode.addItems(["PDF → DOCX", "DOCX/DOC → PDF", "RTF/ODT → PDF"])
        self.mode.currentIndexChanged.connect(self.sync_mode)
        self.engine = QComboBox()
        self.engine.addItems(["auto", "libreoffice", "word"])
        self.out = QLineEdit(str(default_output("output")))
        ob = QPushButton("Обзор")
        ob.clicked.connect(self.pick_out)
        oh = QHBoxLayout()
        oh.addWidget(self.out)
        oh.addWidget(ob)
        top.addRow("Направление:", self.mode)
        engines = QHBoxLayout()
        engines.addWidget(self.engine)
        self.office_btn = QPushButton("Указать LibreOffice")
        self.office_btn.clicked.connect(self.choose_office)
        engines.addWidget(self.office_btn)
        top.addRow("Движок Word → PDF", engines)
        self.layout_mode = QComboBox()
        self.layout_mode.addItems(["Редактируемый текст", "Точный вид — страницы как изображения"])
        top.addRow("Формат DOCX", self.layout_mode)
        top.addRow("Папка результата:", oh)
        root.addLayout(top)
        bar = QHBoxLayout()
        for t, s in (("Добавить файлы", self.add_files), ("Добавить папку", self.add_folder),
                     ("Очистить", self.clear), ("📋 Экспорт списка", self.export_list)):
            b = QPushButton(t)
            b.clicked.connect(s)
            bar.addWidget(b)
        self.run = QPushButton("Запустить")
        self.run.clicked.connect(self.start)
        bar.addWidget(self.run)
        self.stop_btn = QPushButton("Остановить")
        self.stop_btn.setEnabled(False)
        self.stop_btn.clicked.connect(self.stop_worker)
        bar.addWidget(self.stop_btn)
        bar.addStretch()
        root.addLayout(bar)
        self.filter_edit = QLineEdit()
        self.filter_edit.setPlaceholderText("🔍 Фильтр по имени...")
        self.filter_edit.textChanged.connect(self._apply_filter)
        root.addWidget(self.filter_edit)
        self.list = QListWidget()
        root.addWidget(self.list, 1)
        pb_row = QHBoxLayout()
        self.pb = QProgressBar()
        pb_row.addWidget(self.pb, 1)
        self.eta_label = QLabel("Осталось: --:--")
        pb_row.addWidget(self.eta_label)
        root.addLayout(pb_row)
        self.log = QTextEdit()
        self.log.setReadOnly(True)
        self.log.setFixedHeight(160)
        self.log.document().setMaximumBlockCount(5000)
        root.addWidget(self.log)
        self.sync_mode()

    def stop_worker(self):
        if self.worker and self.worker.isRunning():
            self.worker.requestInterruption()
            self.log.append("⏹ Запрошено прерывание — ждём текущую пачку…")

    def _apply_filter(self, text: str):
        text = text.lower()
        for r in range(self.list.count()):
            item = self.list.item(r)
            if item:
                item.setHidden(text not in item.text().lower())

    def exts(self):
        return (PDF_EXT, {".docx", ".doc"}, {".rtf", ".odt"})[self.mode.currentIndex()]

    def choose_office(self):
        name = "soffice.exe" if sys.platform == "win32" else "soffice"
        path, _ = QFileDialog.getOpenFileName(
            self, f"Выберите {name} из папки LibreOffice/program", "",
            "LibreOffice (soffice.exe soffice.com)" if sys.platform == "win32" else "LibreOffice (soffice libreoffice)")
        if not path:
            return
        if Path(path).name.lower() not in {"soffice", "soffice.exe", "soffice.com", "libreoffice"} or not os.access(path, os.X_OK):
            QMessageBox.warning(self, "LibreOffice", f"Выберите исполняемый файл {name}.")
            return
        SETTINGS.setValue("office/executable", path)
        self.engine.setCurrentIndex(1)
        self.log.append(f"LibreOffice — {path}")

    def sync_mode(self):
        word = self.mode.currentIndex() != 0
        self.engine.setEnabled(word)
        self.office_btn.setEnabled(word)
        self.layout_mode.setEnabled(not word)
        self.filter_edit.clear()
        self.reload()

    def reload(self):
        self.list.clear()
        exts = self.exts()
        for p in self.files:
            if p.suffix.lower() not in exts:
                continue
            try:
                sz = fmt_size(p.stat().st_size)
            except OSError:
                sz = "—"
            self.list.addItem(f"{p.name}   ({sz})")
        self._apply_filter(self.filter_edit.text())

    def add_files(self):
        pat = ("PDF (*.pdf)", "Word (*.docx *.doc)", "RTF/ODT (*.rtf *.odt)")[self.mode.currentIndex()]
        fs, _ = QFileDialog.getOpenFileNames(self, "Файлы", last_dir("open"), pat)
        if fs:
            remember_dir("open", fs[0])
            self.add_paths([Path(f) for f in fs])

    def add_folder(self):
        folder = QFileDialog.getExistingDirectory(self, "Добавить папку с документами", last_dir("open"))
        if folder:
            remember_dir("open", folder)
            self.add_paths([Path(folder)])

    def add_paths(self, paths):
        extensions = self.exts()
        matches = set()
        errors = []
        for source in paths:
            source = Path(source)
            if source.is_dir():
                for root, _, names in os.walk(source, onerror=errors.append):
                    for name in names:
                        if not name.startswith("~$") and Path(name).suffix.lower() in extensions:
                            candidate = Path(root) / name
                            if candidate.is_file():
                                matches.add(candidate)
            elif source.is_file() and not source.name.startswith("~$") and source.suffix.lower() in extensions:
                matches.add(source)
        added = matches.difference(self.files)
        self.files = sorted(set(self.files) | matches)
        self.filter_edit.clear()
        self.reload()
        if matches:
            self.log.append(f"Найдено {len(matches)}, добавлено {len(added)}, в очереди {self.list.count()}")
        else:
            self.log.append("Подходящие файлы не найдены. Форматы " + ", ".join(sorted(extensions)))
        for error in errors[:3]:
            self.log.append(str(error))

    def clear(self):
        self.files = [p for p in self.files if p.suffix.lower() not in self.exts()]
        self.reload()

    def export_list(self):
        files = [p for p in self.files if p.suffix.lower() in self.exts()]
        if not files:
            return
        f, _ = QFileDialog.getSaveFileName(
            self, "Экспорт списка", last_dir("save") or "", "Текст (*.txt)")
        if not f:
            return
        remember_dir("save", f)
        Path(f).write_text("\n".join(p.name for p in files), encoding="utf-8")
        QMessageBox.information(self, "Экспорт", f"Сохранено: {f}")

    def pick_out(self):
        d = QFileDialog.getExistingDirectory(self, "Папка результата", last_dir("out"))
        if d:
            remember_dir("out", d)
            self.out.setText(d)

    def _update_progress(self, i: int, n: int):
        if self.pb.maximum() != n:
            self.pb.setMaximum(n)
        self.pb.setValue(i)
        if self._start_time is not None and i > 0:
            elapsed = time.time() - self._start_time
            per = elapsed / i
            rem = per * (n - i)
            m, s = divmod(int(rem), 60)
            self.eta_label.setText(f"Осталось: {m:02d}:{s:02d}")

    def start(self):
        if self.worker and self.worker.isRunning():
            return
        exts = self.exts()
        files = [p for p in self.files if p.suffix.lower() in exts]
        if not files:
            return QMessageBox.information(self, "Пусто", "Добавь файлы.")
        engine = self.engine.currentText()
        exact = self.layout_mode.currentIndex() == 1
        office = find_soffice() if self.mode.currentIndex() != 0 else None
        if engine == "libreoffice" and self.mode.currentIndex() != 0 and not office:
            QMessageBox.information(self, "LibreOffice",
                "Установите LibreOffice Writer или нажмите «Указать LibreOffice» и выберите "
                "файл soffice.exe из папки program. Если установлен Microsoft Word, выберите word.")
            return
        to_docx = self.mode.currentIndex() == 0
        # Коллизии имён результата: одинаковые stem из разных папок затрут друг друга
        by_stem: dict[str, list[Path]] = {}
        for f in files:
            by_stem.setdefault(sanitize(f.stem).lower(), []).append(f)
        dups = {k: v for k, v in by_stem.items() if len(v) > 1}
        if dups:
            ex_hint = "docx" if to_docx else "pdf"
            msg = (f"Одинаковые имена результата ({ex_hint}) — файлы затрут друг друга:\n"
                   + "\n".join(f"  {k}: " + ", ".join(str(p.parent) for p in v)
                               for k, v in list(dups.items())[:8]))
            return QMessageBox.warning(self, "Конфликт имён", msg)
        out = output_dir(self, self.out)
        if out is None:
            return
        ext = ".docx" if to_docx else ".pdf"
        existing = sum((out / (sanitize(f.stem) + ext)).exists() for f in files)
        if existing and QMessageBox.question(self, "Перезапись",
                f"Заменить существующие файлы ({existing})?") != QMessageBox.Yes:
            return
        self.log.clear()
        self.pb.setValue(0)
        self._start_time = time.time()
        self.eta_label.setText("Осталось: --:--")
        self.run.setEnabled(False)
        self.stop_btn.setEnabled(True)
        CHUNK = 20
        BATCH_TIMEOUT = 180
        SINGLE_TIMEOUT = 60

        def job(w: Worker):
            n = len(files)
            if to_docx:
                bad = 0
                for i, p in enumerate(files, 1):
                    if w.isInterruptionRequested():
                        w.log.emit("Прервано пользователем")
                        return
                    w.log.emit(f"[{i}/{n}] {p.name}")
                    try:
                        target = out / (sanitize(p.stem) + ".docx")
                        with fitz.open(p) as source:
                            if source.needs_pass:
                                raise ValueError("PDF защищён. Сначала снимите пароль в пакетных операциях.")
                        with tempfile.TemporaryDirectory(dir=out) as folder:
                            tmp = Path(folder) / "document.docx"
                            convert_page = facsimile_docx if exact else editable_docx
                            convert_page(p, tmp)
                            if not tmp.stat().st_size:
                                raise ValueError("Конвертер создал пустой файл")
                            saved = publish_conversion(tmp, target)
                            w.log.emit(f"Сохранено: {saved}")
                    except Exception as e:
                        LOG.warning("Operation failed", exc_info=True)
                        bad += 1
                        w.log.emit(f"   {p} → {out} • {type(e).__name__}: {conversion_error(e)}")
                    w.report_progress(i, n)
                if bad:
                    raise RuntimeError(f"Не удалось конвертировать файлов: {bad} из {n}")
                w.log.emit(f"Готово. Ошибок: {bad}")
                return
            eng = engine
            if eng == "auto":
                eng = "libreoffice" if office else "word"
            w.log.emit(f"Движок: {eng}")
            if eng == "word":
                if platform.system() == "Linux":
                    raise RuntimeError(
                        "docx2pdf работает только на Windows/macOS (нужен "
                        "установленный MS Word). На Linux установи "
                        "LibreOffice и выбери движок libreoffice.")
                try:
                    from docx2pdf import convert
                except ImportError:
                    raise RuntimeError("Нет docx2pdf. Выполни: pip install docx2pdf")
                bad = 0
                for i, p in enumerate(files, 1):
                    if w.isInterruptionRequested():
                        w.log.emit("Прервано пользователем")
                        return
                    w.log.emit(f"[{i}/{n}] {p.name}")
                    try:
                        with tempfile.TemporaryDirectory(dir=out) as folder:
                            tmp = Path(folder) / "word.pdf"
                            convert(str(p.resolve()), str(tmp.resolve()))
                            saved = publish_pdf(tmp, out / (sanitize(p.stem) + ".pdf"))
                            w.log.emit(f"Сохранено: {saved}")
                    except Exception as e:
                        LOG.warning("Operation failed", exc_info=True)
                        bad += 1
                        w.log.emit(f"   {p} → {out} • {type(e).__name__}: {conversion_error(e)}")
                    w.report_progress(i, n)
                if bad:
                    raise RuntimeError(f"Не удалось конвертировать файлов: {bad} из {n}")
                w.log.emit(f"Готово. Ошибок: {bad}")
                return
            exe = office
            if not exe:
                raise RuntimeError(
                    "LibreOffice не найден. Установи его или выбери движок word.")
            exe = str(Path(exe).resolve(strict=True))

            def target_of(p: Path) -> Path:
                return out / (sanitize(p.stem) + ".pdf")

            def run_batch(batch: list[Path], timeout: int):
                # LibreOffice использует исходное имя, включая пробелы, до sanitize().
                with tempfile.TemporaryDirectory(dir=out) as folder:
                    base = Path(folder).resolve()
                    dest = base / "pdf"
                    dest.mkdir()
                    cmd = [exe, f"-env:UserInstallation={(base / 'profile').as_uri()}",
                           "--headless", "--norestore", "--convert-to", "pdf",
                           "--outdir", str(dest), *(str(p.resolve()) for p in batch)]
                    try:
                        result = subprocess.run(cmd, shell=False, check=False, capture_output=True, timeout=timeout,  # nosec B603 # argument list, absolute file paths, no shell
                                                env=office_environment())
                    except subprocess.TimeoutExpired:
                        return None
                    if result.stderr:
                        w.log.emit("LibreOffice: " + result.stderr.decode(errors="replace").strip()[:500])
                    if result.returncode:
                        w.log.emit(f"   LibreOffice: код {result.returncode}")
                    good = []
                    for src in batch:
                        if w.isInterruptionRequested():
                            break
                        try:
                            saved = publish_pdf(dest / (src.stem + ".pdf"), target_of(src))
                            w.log.emit(f"Сохранено: {saved}")
                            good.append(src)
                        except Exception as exc:
                            LOG.warning("Operation failed", exc_info=True)
                            w.log.emit(f"   {src} → {out} • {type(exc).__name__}: {conversion_error(exc)}")
                    return good

            ok = 0
            failed: list[Path] = []
            k = 0
            total_batches = (n + CHUNK - 1) // CHUNK
            while k < n:
                if w.isInterruptionRequested():
                    w.log.emit("Прервано пользователем")
                    break
                batch = files[k:k + CHUNK]
                batch_num = k // CHUNK + 1
                w.log.emit(f"Пачка {batch_num}/{total_batches}: {len(batch)} файл(ов)")
                good = run_batch(batch, BATCH_TIMEOUT)
                if w.isInterruptionRequested():
                    break
                if good is None:
                    w.log.emit(f"   ТАЙМАУТ пачки ({BATCH_TIMEOUT}с) — по одному файлу")
                    for j, p in enumerate(batch):
                        if w.isInterruptionRequested():
                            w.log.emit("Прервано пользователем")
                            break
                        w.log.emit(f"   [{k + j + 1}/{n}] {p.name}")
                        if run_batch([p], SINGLE_TIMEOUT):
                            ok += 1
                        else:
                            failed.append(p)
                            w.log.emit("      Не удалось создать PDF")
                        w.report_progress(k + j + 1, n)
                else:
                    ok += len(good)
                    good_set = set(good)
                    for p in batch:
                        if p not in good_set:
                            failed.append(p)
                            w.log.emit(f"   НЕ СОЗДАН: {p.name}")
                    w.report_progress(min(k + CHUNK, n), n)
                k += CHUNK
            w.log.emit(f"\nГотово. Успешно: {ok} / {n}")
            if failed:
                w.log.emit(f"Не удалось: {len(failed)}")
                for p in failed[:30]:
                    w.log.emit(f"   {p.name}")
                if len(failed) > 30:
                    w.log.emit(f"   ... и ещё {len(failed) - 30}")
                try:
                    fl = out / "failed_list.txt"
                    fl.write_text("\n".join(str(p.resolve()) for p in failed),
                                  encoding="utf-8")
                    w.log.emit(f"Полный список: {fl}")
                except Exception as e:
                    LOG.warning("Operation failed", exc_info=True)
                    w.log.emit(f"   (не смог записать failed_list.txt: {e})")
                raise RuntimeError(f"Не удалось конвертировать файлов: {len(failed)} из {n}")

        self.worker = Worker(job)
        self.worker.log.connect(self.log.append)
        self.worker.progress.connect(self._update_progress)
        self.worker.finished_ok.connect(self.done)
        win = self.window()
        if isinstance(win, Main):
            win.prepare_job(self)
        self.worker.start()

    def done(self, ok, msg):
        self.run.setEnabled(True)
        self.stop_btn.setEnabled(False)
        self.log.append(msg)
        self.eta_label.setText(msg if ok else "Ошибка")
        if getattr(self.window(), "_closing", False):
            return
        if ok:
            if isinstance(self.window(), Main):
                self.window().statusBar().showMessage("Конвертация: " + msg, 15000)
        else:
            QMessageBox.critical(self, "Конвертация", msg)


class StampTab(QWidget):
    def __init__(self):
        super().__init__()
        self.files: list[Path] = []
        self.positions = {}
        self.fit_sheet = True
        self.stamp_path: str | None = None
        self.stamp_ratio: float = 1.0
        self.pos_cx: float = 0.80
        self.pos_cy: float = 0.85
        self.pos_w: float = 0.15
        self.pos_h: float = 0.15
        self.stretch: bool = False
        self.rotations: dict[Path, dict[int, int]] = {}
        self._orig_rot_cache: dict[Path, list[int]] = {}
        self.doc: fitz.Document | None = None
        self.cur_path: Path | None = None
        self.cur_page: int = 0
        self.zoom: float = 1.5
        self.worker: Worker | None = None
        self._apply_ok = 0
        self._apply_total = 0
        self._loading_preset = False
        self._start_time: float | None = None
        root = QVBoxLayout(self)
        top = QHBoxLayout()
        for t, s in (("Добавить файлы", self.add_files), ("Добавить папку", self.add_folder),
                     ("Очистить", self.clear), ("📋 Экспорт списка", self.export_list)):
            b = QPushButton(t)
            b.clicked.connect(s)
            top.addWidget(b)
        top.addStretch()
        self.stamp_btn = QPushButton("Выбрать картинку")
        self.stamp_btn.clicked.connect(self.pick_stamp)
        top.addWidget(self.stamp_btn)
        root.addLayout(top)
        pr = QHBoxLayout()
        pr.addWidget(QLabel("Шаблон:"))
        self.preset_combo = QComboBox()
        self.preset_combo.setMinimumWidth(108)
        self.preset_combo.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
        self.preset_combo.currentTextChanged.connect(self.on_preset_selected)
        pr.addWidget(self.preset_combo)
        b = QPushButton("Сохранить шаблон")
        b.clicked.connect(self.save_preset)
        pr.addWidget(b)
        b = QPushButton("🗑")
        b.clicked.connect(self.delete_preset)
        pr.addWidget(b)
        pr.addStretch()
        self.stamp_angle = angle_field()
        self.stamp_angle.valueChanged.connect(self._update_ghost)
        pr.addWidget(QLabel("Угол картинки"))
        pr.addWidget(self.stamp_angle)
        self.opacity = QSpinBox()
        self.opacity.setRange(5,100)
        self.opacity.setValue(100)
        self.opacity.setSuffix("%")
        self.opacity.valueChanged.connect(self._update_ghost)
        pr.addWidget(QLabel("Непрозрачность"))
        pr.addWidget(self.opacity)
        self.pages_choice = QComboBox()
        self.pages_choice.addItems(["Все страницы", "Только первая", "Только последняя"])
        self.pages_choice.setToolTip("Выберите страницы для вставки в каждом документе")
        self.pages_choice.currentIndexChanged.connect(self._change_scope)
        pr.addWidget(self.pages_choice)
        root.addLayout(pr)
        opts = QHBoxLayout()
        self.individual = QCheckBox("Отдельная позиция для этого PDF")
        self.individual.setToolTip("Включите и передвиньте картинку только в выбранном файле. Снимите отметку для возврата к общей позиции.")
        self.individual.toggled.connect(self._toggle_position)
        self.individual.setEnabled(False)
        opts.addWidget(self.individual)
        tip = QLabel("Щёлкните на листе или перетащите картинку. X и Y отсчитываются от левого верхнего угла.")
        tip.setWordWrap(True)
        opts.addWidget(tip, 1)
        root.addLayout(opts)
        sp = QSplitter()
        left = QWidget()
        ll = QVBoxLayout(left)
        ll.setContentsMargins(0, 0, 0, 0)
        self.filter_edit = QLineEdit()
        self.filter_edit.setPlaceholderText("🔍 Фильтр по имени...")
        self.filter_edit.textChanged.connect(self._apply_filter)
        ll.addWidget(self.filter_edit)
        self.file_list = QListWidget()
        self.file_list.currentRowChanged.connect(self.on_file_selected)
        ll.addWidget(self.file_list, 1)
        sp.addWidget(left)
        right = QWidget()
        rl = QVBoxLayout(right)
        rl.setContentsMargins(0, 0, 0, 0)
        pc = QHBoxLayout()
        pc.addWidget(QLabel("Центр X:"))
        self.sx = QDoubleSpinBox()
        self.sx.setRange(0.0, 1.0); self.sx.setSingleStep(0.01); self.sx.setDecimals(2)
        self.sx.setValue(self.pos_cx); self.sx.valueChanged.connect(self.on_spin_changed)
        pc.addWidget(self.sx)
        pc.addWidget(QLabel("Y:"))
        self.sy = QDoubleSpinBox()
        self.sy.setRange(0.0, 1.0); self.sy.setSingleStep(0.01); self.sy.setDecimals(2)
        self.sy.setValue(self.pos_cy); self.sy.valueChanged.connect(self.on_spin_changed)
        pc.addWidget(self.sy)
        pc.addWidget(QLabel("Ширина:"))
        self.sw = QDoubleSpinBox()
        self.sw.setRange(0.02, 1.0); self.sw.setSingleStep(0.01); self.sw.setDecimals(2)
        self.sw.setValue(self.pos_w); self.sw.valueChanged.connect(self.on_spin_changed)
        pc.addWidget(self.sw)
        pc.addWidget(QLabel("Высота:"))
        self.sh = QDoubleSpinBox()
        self.sh.setRange(0.02, 1.0); self.sh.setSingleStep(0.01); self.sh.setDecimals(2)
        self.sh.setValue(self.pos_h); self.sh.setEnabled(False)
        self.sh.valueChanged.connect(self.on_spin_changed)
        pc.addWidget(self.sh)
        self.stretch_cb = QCheckBox("Растянуть")
        self.stretch_cb.toggled.connect(self.on_stretch_toggled)
        pc.addWidget(self.stretch_cb)
        pc.addStretch()
        rl.addLayout(pc)
        self.scene = QGraphicsScene(self)
        self.view = PageView(self.scene)
        self.view.owner = self
        self.view.setViewportUpdateMode(QGraphicsView.FullViewportUpdate)
        self.view.setBackgroundBrush(QColor("#cdd5df"))
        self.view.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform)
        self.view.setDragMode(QGraphicsView.NoDrag)
        self.view.width_spin, self.view.height_spin, self.view.turn = self.sw, self.sh, self.stamp_angle
        self.view.free_size = lambda: self.stretch_cb.isChecked()
        self.view.clicked.connect(self.on_canvas_click)
        self.view.dragged.connect(self.on_canvas_click)
        self.view.zoom_delta.connect(self.zoom_by)
        rl.addWidget(self.view, 1)
        nav = QHBoxLayout()
        p1 = QPushButton("←")
        p1.clicked.connect(lambda: self.change_page(-1))
        nav.addWidget(p1)
        self.page_lbl = QLabel("— / —")
        nav.addWidget(self.page_lbl)
        p2 = QPushButton("→")
        p2.clicked.connect(lambda: self.change_page(1))
        nav.addWidget(p2)
        nav.addSpacing(24)
        r1 = QPushButton("⟲ −90°")
        r1.clicked.connect(lambda: self.rotate_page(-90))
        nav.addWidget(r1)
        r2 = QPushButton("⟳ +90°")
        r2.clicked.connect(lambda: self.rotate_page(90))
        nav.addWidget(r2)
        r3 = QPushButton("↺ Сброс")
        r3.clicked.connect(self.reset_rotations)
        nav.addWidget(r3)
        fit = QPushButton("Весь лист")
        fit.clicked.connect(self.fit_page)
        nav.addWidget(fit)
        nav.addStretch()
        rl.addLayout(nav)
        sp.addWidget(right)
        sp.setSizes([220, 900])
        root.addWidget(sp, 1)
        bot = QHBoxLayout()
        bot.addWidget(QLabel("Куда:"))
        self.out_edit = QLineEdit(str(default_output("stamped")))
        bot.addWidget(self.out_edit, 1)
        ob = QPushButton("Обзор")
        ob.clicked.connect(self.pick_out)
        bot.addWidget(ob)
        self.apply_btn = QPushButton("Вставить во все PDF")
        self.apply_btn.clicked.connect(self.apply_all)
        bot.addWidget(self.apply_btn)
        self.stop_btn = QPushButton("Остановить")
        self.stop_btn.setEnabled(False)
        self.stop_btn.clicked.connect(self.stop_worker)
        bot.addWidget(self.stop_btn)
        root.addLayout(bot)
        pb_row = QHBoxLayout()
        self.pb = QProgressBar()
        pb_row.addWidget(self.pb, 1)
        self.eta_label = QLabel("Осталось: --:--")
        pb_row.addWidget(self.eta_label)
        root.addLayout(pb_row)
        self.log = QTextEdit()
        self.log.setReadOnly(True)
        self.log.setFixedHeight(80)
        self.log.document().setMaximumBlockCount(5000)
        root.addWidget(self.log)
        for key, delta in (("Left", -1), ("Right", 1)):
            sc = QShortcut(QKeySequence(key), self.view,
                           lambda d=delta: self.change_page(d))
            sc.setContext(Qt.WidgetShortcut)
        self._refresh_presets_combo()

    def stop_worker(self):
        if self.worker and self.worker.isRunning():
            self.worker.requestInterruption()
            self.log.append("⏹ Запрошено прерывание — ждём текущий файл…")

    def _apply_filter(self, text: str):
        text = text.lower()
        for r in range(self.file_list.count()):
            item = self.file_list.item(r)
            if item:
                item.setHidden(text not in item.text().lower())

    def export_list(self):
        if not self.files:
            return
        f, _ = QFileDialog.getSaveFileName(
            self, "Экспорт списка", last_dir("save") or "", "Текст (*.txt)")
        if not f:
            return
        remember_dir("save", f)
        Path(f).write_text("\n".join(str(p) for p in self.files), encoding="utf-8")
        QMessageBox.information(self, "Экспорт", f"Сохранено: {f}")

    def _refresh_presets_combo(self, select: str | None = None):
        self._loading_preset = True
        cur = select or self.preset_combo.currentText()
        self.preset_combo.clear()
        self.preset_combo.addItem("(нет)")
        for name in sorted(self._load_presets().keys()):
            self.preset_combo.addItem(name)
        if cur and cur in [self.preset_combo.itemText(i)
                           for i in range(self.preset_combo.count())]:
            self.preset_combo.setCurrentText(cur)
        else:
            self.preset_combo.setCurrentIndex(0)
        self._loading_preset = False

    def _load_presets(self) -> dict:
        if not PRESETS_FILE.exists():
            return {}
        try:
            return json.loads(PRESETS_FILE.read_text(encoding="utf-8")).get("presets", {})
        except Exception:
            LOG.debug("Optional operation failed; using fallback", exc_info=True)
            return {}

    def _write_presets(self, presets: dict):
        try:
            PRESETS_FILE.write_text(
                json.dumps({"presets": presets}, ensure_ascii=False, indent=2),
                encoding="utf-8")
        except Exception as e:
            LOG.warning("Operation failed", exc_info=True)
            QMessageBox.warning(self, "Пресеты", f"Не смог сохранить: {e}")

    def save_preset(self):
        name, ok = QInputDialog.getText(self, "Сохранить пресет", "Имя пресета:")
        if not ok or not name.strip():
            return
        name = name.strip()
        presets = self._load_presets()
        presets[name] = {
            "stamp_path": self.stamp_path,
            "cx": self.pos_cx, "cy": self.pos_cy,
            "w": self.pos_w, "h": self.pos_h,
            "stretch": self.stretch,
            "angle": self.stamp_angle.value(),
            "pages": self.pages_choice.currentIndex(),
        }
        self._write_presets(presets)
        self._refresh_presets_combo(select=name)

    def delete_preset(self):
        name = self.preset_combo.currentText()
        if not name or name == "(нет)":
            return
        if QMessageBox.question(self, "Удалить",
                                f"Удалить пресет «{name}»?") != QMessageBox.Yes:
            return
        presets = self._load_presets()
        presets.pop(name, None)
        self._write_presets(presets)
        self._refresh_presets_combo()

    def on_preset_selected(self, name: str):
        if self._loading_preset or not name or name == "(нет)":
            return
        p = self._load_presets().get(name)
        if not p:
            return
        self.pos_cx = float(p.get("cx", 0.80))
        self.pos_cy = float(p.get("cy", 0.85))
        self.pos_w = float(p.get("w", 0.15))
        self.pos_h = float(p.get("h", 0.15))
        self.stretch = bool(p.get("stretch", False))
        for w, v in ((self.sx, self.pos_cx), (self.sy, self.pos_cy),
                     (self.sw, self.pos_w), (self.sh, self.pos_h)):
            w.blockSignals(True); w.setValue(v); w.blockSignals(False)
        self.sh.setEnabled(self.stretch)
        self.stretch_cb.blockSignals(True)
        self.stretch_cb.setChecked(self.stretch)
        self.stretch_cb.blockSignals(False)
        self.stamp_angle.setValue(float(p.get("angle", 0)))
        self.pages_choice.setCurrentIndex(int(p.get("pages", 0)))
        self._sync_position()
        sp = p.get("stamp_path")
        if sp and Path(sp).exists():
            pm = QPixmap(sp)
            if not pm.isNull():
                self.stamp_path = sp
                self.stamp_ratio = pm.height() / max(1, pm.width())
                self.stamp_btn.setText(f"Картинка: {Path(sp).name[:25]}")
            else:
                self.stamp_path = None
                self.stamp_btn.setText("Выбрать картинку")
        else:
            self.stamp_path = None
            self.stamp_btn.setText("Выбрать картинку")
        self._update_ghost()

    def _reload_list(self):
        cur = self.file_list.currentRow()
        self.file_list.blockSignals(True)
        self.file_list.clear()
        for p in self.files:
            self.file_list.addItem(p.name)
        self.file_list.blockSignals(False)
        if self.files:
            self.file_list.setCurrentRow(min(max(0, cur), len(self.files) - 1))
        else:
            if self.doc:
                self.doc.close()
            self.doc = None
            self.cur_path = None
            self.scene.clear()
            self.page_lbl.setText("— / —")
        paths = set(self.files)
        self.positions = {p: xy for p, xy in self.positions.items() if p in paths}
        self._sync_position()
        self._apply_filter(self.filter_edit.text())

    def add_files(self):
        fs, _ = QFileDialog.getOpenFileNames(
            self, "PDF для картинки", last_dir("open"), "PDF (*.pdf)")
        if fs:
            remember_dir("open", fs[0])
            self.files = sorted(set(self.files) | {Path(f) for f in fs})
            self._reload_list()

    def add_folder(self):
        d = QFileDialog.getExistingDirectory(self, "Папка с PDF", last_dir("open"))
        if d:
            remember_dir("open", d)
            self.files = sorted(set(self.files) | set(iter_files(Path(d), PDF_EXT)))
            self._reload_list()

    def add_paths(self, paths):
        pdfs = {p for p in paths if p.suffix.lower() == ".pdf"}
        if pdfs:
            self.files = sorted(set(self.files) | pdfs)
            self._reload_list()

    def clear(self):
        self.files = []
        self.positions.clear()
        self.rotations.clear()
        self._orig_rot_cache.clear()
        self._reload_list()

    def on_file_selected(self, row: int):
        if row < 0 or row >= len(self.files):
            if self.doc:
                self.doc.close()
            self.doc = None
            self.cur_path = None
            self.scene.clear()
            self.page_lbl.setText("— / —")
            return
        path = self.files[row]
        if self.cur_path == path and self.doc:
            return
        try:
            if self.doc:
                self.doc.close()
            doc = fitz.open(str(path))
            if doc.needs_pass:
                pwd, ok = QInputDialog.getText(self, "Пароль",
                                               f"{path.name} защищён. Пароль:",
                                               QLineEdit.Password)
                if not ok or not doc.authenticate(pwd):
                    doc.close()
                    self.doc = None
                    self.cur_path = None
                    self.scene.clear()
                    self.page_lbl.setText("— / —")
                    # сброс выделения: иначе повторный клик по этой же строке не сработает
                    self.file_list.setCurrentRow(-1)
                    QMessageBox.warning(self, "Пароль", f"Не подошёл: {path.name}")
                    return
            start = len(doc)-1 if self.pages_choice.currentIndex() == 2 else 0
            self.doc, self.cur_path, self.cur_page = doc, path, start
            self._sync_position()
            if path not in self._orig_rot_cache:
                self._orig_rot_cache[path] = [doc[i].rotation for i in range(len(doc))]
            self.render_page()
        except Exception as e:
            LOG.warning("Operation failed", exc_info=True)
            QMessageBox.critical(self, "Ошибка", f"{path.name}: {e}")
            self.doc = None
            self.cur_path = None

    def _center(self):
        return self.positions.get(self.cur_path, (self.pos_cx, self.pos_cy))

    def _sync_position(self):
        self.individual.blockSignals(True)
        self.individual.setChecked(self.cur_path in self.positions)
        self.individual.setEnabled(self.doc is not None)
        self.individual.blockSignals(False)
        for spin, value in zip((self.sx, self.sy), self._center()):
            spin.blockSignals(True)
            spin.setValue(value)
            spin.blockSignals(False)

    def _toggle_position(self, on):
        if self.cur_path is not None:
            if on:
                self.positions[self.cur_path] = self._center()
            else:
                self.positions.pop(self.cur_path, None)
            self._sync_position()
            self._update_ghost()

    def _set_center(self, x, y):
        if self.cur_path in self.positions:
            self.positions[self.cur_path] = x, y
        else:
            self.pos_cx, self.pos_cy = x, y

    def _stamp_rect_pt(self, page: fitz.Page) -> fitz.Rect:
        pw, ph = page.rect.width, page.rect.height
        w_pt = pw * self.pos_w
        h_pt = ph * self.pos_h if self.stretch else w_pt * self.stamp_ratio
        x, y = self._center()
        x0 = x * pw - w_pt / 2
        y0 = y * ph - h_pt / 2
        return fitz.Rect(x0, y0, x0 + w_pt, y0 + h_pt)

    def _change_scope(self, index):
        if self.doc is not None and index:
            self.cur_page = 0 if index == 1 else len(self.doc)-1
            self.render_page()
        else:
            self._update_ghost()

    def fit_page(self):
        self.fit_sheet = True
        self.render_page()

    def render_page(self):
        self.scene.clear()
        if self.doc is None or not (0 <= self.cur_page < len(self.doc)):
            self.page_lbl.setText("— / —")
            return
        page = self.doc[self.cur_page]
        self._apply_rotation_to_page(page)
        if self.fit_sheet:
            viewport = self.view.viewport()
            self.zoom = min(2.0, max(0.01, min((viewport.width()-6)/max(1, page.rect.width),
                                             (viewport.height()-6)/max(1, page.rect.height))))
        pm = qpixmap(page, self.zoom)
        self.scene.addPixmap(pm).setShapeMode(QGraphicsPixmapItem.BoundingRectShape)
        self.scene.setSceneRect(0, 0, pm.width(), pm.height())
        if self.stamp_path:
            self._draw_stamp_ghost(page)
        self.page_lbl.setText(f"{self.cur_page + 1} / {len(self.doc)}")

    def _apply_rotation_to_page(self, page: fitz.Page):
        if self.cur_path is None:
            return
        orig = self._orig_rot_cache.get(self.cur_path)
        if not orig or self.cur_page >= len(orig):
            return
        delta = self.rotations.get(self.cur_path, {}).get(self.cur_page, 0)
        desired = (orig[self.cur_page] + delta) % 360
        if page.rotation != desired:
            page.set_rotation(desired)

    def _draw_stamp_ghost(self, page: fitz.Page):
        mode = self.pages_choice.currentIndex()
        if (mode == 1 and self.cur_page != 0) or (mode == 2 and self.cur_page != len(self.doc)-1):
            return
        pm = QPixmap(self.stamp_path)
        if pm.isNull():
            return
        r = self._stamp_rect_pt(page)
        x0, y0 = r.x0 * self.zoom, r.y0 * self.zoom
        w_px, h_px = r.width * self.zoom, r.height * self.zoom
        from PySide6.QtGui import QTransform
        item = QGraphicsPixmapItem(pm)
        item.setOffset(-pm.width()/2, -pm.height()/2)
        item.setTransform(QTransform().rotate(self.stamp_angle.value()).scale(
            w_px/pm.width(), h_px/pm.height()))
        item.setTransformationMode(Qt.SmoothTransformation)
        item.setPos(x0 + w_px/2, y0 + h_px/2)
        item.setOpacity(self.opacity.value()/100)
        item.setZValue(10)
        self.scene.addItem(item)

    def _update_ghost(self):
        # Положение и размер печати не меняют фон PDF.
        if self.doc is None or self.doc.is_closed:
            return
        for item in self.scene.items():
            if item.zValue() == 10:
                self.scene.removeItem(item)
        if self.stamp_path:
            self._draw_stamp_ghost(self.doc[self.cur_page])

    def on_canvas_click(self, pt: QPointF):
        if self.doc is None:
            return
        page = self.doc[self.cur_page]
        pw, ph = page.rect.width, page.rect.height
        if not self.scene.sceneRect().contains(pt):
            return
        cx = max(0.0, min(1.0, pt.x() / (pw * self.zoom)))
        cy = max(0.0, min(1.0, pt.y() / (ph * self.zoom)))
        self._set_center(cx, cy)
        self.sx.blockSignals(True); self.sx.setValue(cx); self.sx.blockSignals(False)
        self.sy.blockSignals(True); self.sy.setValue(cy); self.sy.blockSignals(False)
        self._update_ghost()

    def on_spin_changed(self):
        if self.sender() in (self.sx, self.sy):
            self._set_center(self.sx.value(), self.sy.value())
        self.pos_w = self.sw.value()
        self.pos_h = self.sh.value()
        self._update_ghost()

    def on_stretch_toggled(self, on: bool):
        self.stretch = on
        self.sh.setEnabled(on)
        self._update_ghost()

    def change_page(self, delta: int):
        if self.doc is None:
            return
        n = self.cur_page + delta
        if 0 <= n < len(self.doc):
            self.cur_page = n
            self.render_page()

    def rotate_page(self, delta: int):
        if self.doc is None or self.cur_path is None:
            return
        d = self.rotations.setdefault(self.cur_path, {})
        d[self.cur_page] = (d.get(self.cur_page, 0) + delta) % 360
        self.render_page()

    def reset_rotations(self):
        if self.cur_path is not None:
            self.rotations.pop(self.cur_path, None)
        self.render_page()

    def zoom_by(self, d: int):
        self.set_zoom(self.zoom * (1.25 if d > 0 else 0.8))

    def set_zoom(self, value):
        zoom = min(6.0, max(0.3,value))
        if zoom == self.zoom:
            return
        self.fit_sheet = False
        self.zoom = zoom
        self.render_page()

    def pick_stamp(self):
        f, _ = QFileDialog.getOpenFileName(
            self, "Картинка для всех PDF", last_dir("stamp"),
            "Изображения (*.png *.jpg *.jpeg *.bmp *.webp)")
        if not f:
            return
        remember_dir("stamp", f)
        pm = QPixmap(f)
        if pm.isNull():
            return QMessageBox.warning(self, "Печать", "Не удалось загрузить изображение.")
        self.stamp_path = f
        self.stamp_ratio = pm.height() / max(1, pm.width())
        self.stamp_btn.setText(f"Картинка: {Path(f).name[:25]}")
        self.stamp_btn.setToolTip("Выбрать другое изображение. Сейчас " + Path(f).name)
        self._update_ghost()

    def pick_out(self):
        d = QFileDialog.getExistingDirectory(self, "Куда сохранить", last_dir("out"))
        if d:
            remember_dir("out", d)
            self.out_edit.setText(d)

    def _update_progress(self, i: int, n: int):
        if self.pb.maximum() != n:
            self.pb.setMaximum(n)
        self.pb.setValue(i)
        if self._start_time is not None and i > 0:
            elapsed = time.time() - self._start_time
            per = elapsed / i
            rem = per * (n - i)
            m, s = divmod(int(rem), 60)
            self.eta_label.setText(f"Осталось: {m:02d}:{s:02d}")

    def apply_all(self):
        if self.worker and self.worker.isRunning():
            return
        if not self.files:
            return QMessageBox.information(self, "Пусто", "Добавь PDF-файлы.")
        if not self.stamp_path:
            return QMessageBox.information(self, "Нет картинки", "Выберите изображение для вставки.")
        if not Path(self.stamp_path).exists():
            return QMessageBox.warning(self, "Печать",
                                       f"Файл не найден: {self.stamp_path}")
        by_name: dict[str, list[Path]] = {}
        for f in self.files:
            by_name.setdefault(f.name.casefold(), []).append(f)
        col = {n: ps for n, ps in by_name.items() if len(ps) > 1}
        if col:
            msg = "Одинаковые имена из разных папок — переименуй вручную:\n" + \
                  "\n".join(f"  {n}: " + ", ".join(str(p.parent) for p in ps)
                            for n, ps in list(col.items())[:8])
            return QMessageBox.warning(self, "Конфликт имён", msg)
        out = output_dir(self, self.out_edit)
        if out is None:
            return
        overwriting = [f for f in self.files if (out / f.name).resolve() == f.resolve()]
        if overwriting and QMessageBox.question(
                self, "Перезапись",
                f"Будет перезаписано в исходной папке: {len(overwriting)} файл(ов).\n"
                f"Продолжить?") != QMessageBox.Yes:
            return
        files = list(self.files)
        try:
            tmp_image = None
            try:
                if self.opacity.value()<100:
                    tmp_image = make_transparent_png(self.stamp_path, self.opacity.value()/100)
                    if not tmp_image:
                        raise ValueError("Не удалось изменить прозрачность")
                stamp_data = picture_bytes(tmp_image or self.stamp_path)
            finally:
                if tmp_image:
                    Path(tmp_image).unlink(missing_ok=True)
        except Exception as exc:
            LOG.warning("Operation failed", exc_info=True)
            QMessageBox.warning(self, "Картинка", str(exc))
            return
        positions = self.positions.copy()
        angle = self.stamp_angle.value()
        mode = self.pages_choice.currentIndex()
        stamp_ratio = self.stamp_ratio
        stretch = self.stretch
        pos = (self.pos_cx, self.pos_cy, self.pos_w, self.pos_h)
        rotations_copy = {p: dict(d) for p, d in self.rotations.items()}
        orig_cache = {p: list(r) for p, r in self._orig_rot_cache.items()}
        self._apply_ok = 0
        self._apply_total = len(files)
        self._apply_dir = out
        self._in_place = set(overwriting)
        if self.cur_path in self._in_place and self.doc is not None:
            self.doc.close()
            self.doc = self.cur_path = None
            self.scene.clear()
        self._start_time = time.time()
        self.eta_label.setText("Осталось: --:--")
        self.apply_btn.setEnabled(False)
        self.stop_btn.setEnabled(True)
        self.file_list.setEnabled(False)
        self._paused_widgets = [widget for widget in self.findChildren(QWidget)
                                if isinstance(widget, (QPushButton, QComboBox, QDoubleSpinBox,
                                                       QCheckBox, PageView, QLineEdit))
                                and widget is not self.stop_btn and widget.isEnabled()]
        for widget in self._paused_widgets:
            widget.setEnabled(False)
        self.log.clear()
        self.pb.setMaximum(len(files))
        self.pb.setValue(0)

        def job(w: Worker):
            ok = 0
            n = len(files)
            for i, f in enumerate(files, 1):
                if w.isInterruptionRequested():
                    w.log.emit("Прервано пользователем")
                    break
                w.log.emit(f"[{i}/{n}] {f.name}")
                try:
                    doc = fitz.open(str(f))
                    try:
                        if doc.needs_pass:
                            raise RuntimeError("защищён паролем")
                        src_ref = None
                        deltas = rotations_copy.get(f, {})
                        orig = orig_cache.get(f) or [doc[j].rotation for j in range(len(doc))]
                        for pi in range(len(doc)):
                            page = doc[pi]
                            final_rot = (orig[pi] + deltas.get(pi, 0)) % 360
                            if page.rotation != final_rot:
                                page.set_rotation(final_rot)
                            if (mode == 1 and pi != 0) or (mode == 2 and pi != len(doc)-1):
                                continue
                            pw, ph = page.rect.width, page.rect.height
                            w_pt = pw * pos[2]
                            h_pt = ph * pos[3] if stretch else w_pt * stamp_ratio
                            cx, cy = positions.get(f, pos[:2])
                            put_picture(page, stamp_data, cx * pw, cy * ph, w_pt, h_pt, angle)
                            src_ref = remember_layer(page, cx*pw, cy*ph, w_pt, h_pt,
                                                     angle, None, stamp_data, src_ref)
                        target = out / f.name
                        _save_as(doc, target, garbage=3, deflate=True)
                        ok += 1
                    finally:
                        try:
                            if not doc.is_closed:
                                doc.close()
                        except Exception:
                            LOG.warning("Failed to close PDF after batch image insertion", exc_info=True)
                except Exception as e:
                    LOG.warning("Operation failed", exc_info=True)
                    w.log.emit(f"   ОШИБКА: {conversion_error(e)}")
                w.report_progress(i, n)
            w.result_count.emit(ok)
            w.log.emit(f"\nИтого: {ok} из {n}")
            if ok != n and not w.isInterruptionRequested():
                raise RuntimeError(f"Обработано {ok} из {n}. Подробности в журнале.")

        self.worker = Worker(job)
        self.worker.log.connect(self.log.append)
        self.worker.progress.connect(self._update_progress)
        self.worker.result_count.connect(lambda n: setattr(self, '_apply_ok', n))
        self.worker.finished_ok.connect(self._apply_done)
        win = self.window()
        if isinstance(win, Main):
            win.prepare_job(self)
        self.worker.start()

    def _apply_done(self, ok: bool, msg: str):
        self.apply_btn.setEnabled(True)
        self.stop_btn.setEnabled(False)
        for widget in self._paused_widgets:
            widget.setEnabled(True)
        self.file_list.setEnabled(True)
        if self._in_place:
            for path in self._in_place:
                self._orig_rot_cache.pop(path, None)
                self.rotations.pop(path, None)
            if self.doc is None and not getattr(self.window(), "_closing", False):
                self.on_file_selected(self.file_list.currentRow())
        self.eta_label.setText(msg if ok else "Ошибка")
        if getattr(self.window(), "_closing", False):
            return
        if ok:
            QMessageBox.information(
                self, "Картинка в несколько PDF",
                f"Обработано: {self._apply_ok} из {self._apply_total}\n"
                f"Результат в: {self._apply_dir}")
        else:
            QMessageBox.critical(self, "Картинка в несколько PDF", msg)


class BatchTab(QWidget):
    def __init__(self):
        super().__init__()
        self.files: list[Path] = []
        self.worker: Worker | None = None
        self._start_time: float | None = None
        root = QVBoxLayout(self)
        top = QHBoxLayout()
        self.mode = QComboBox()
        self.mode.addItems([
            "Объединить все в один PDF",          # 0
            "Сквозная нумерация страниц (Bates)",  # 1
            "Текстовый водяной знак",              # 2
            "Картинка-водяной знак",               # 3
            "Обрезка полей",                       # 4
            "Установить или снять пароль",        # 5
            "Сжатие и очистка",                    # 6
            "Экспорт страниц в PNG/JPG",           # 7
            "Извлечение текста (PDF → TXT)",       # 8
            "Редактировать метаданные",            # 9
            "Замазка • удалить области",           # 10
        ])
        self.mode.currentIndexChanged.connect(
            lambda _: self.opts.setCurrentIndex(self.mode.currentIndex()))
        top.addWidget(self.mode)
        for t, s in (("Добавить файлы", self.add_files), ("Добавить папку", self.add_folder),
                     ("Очистить", self.clear), ("📋 Экспорт списка", self.export_list)):
            b = QPushButton(t)
            b.clicked.connect(s)
            top.addWidget(b)
        self.run = QPushButton("Запустить")
        self.run.clicked.connect(self.start)
        top.addWidget(self.run)
        self.stop_btn = QPushButton("Остановить")
        self.stop_btn.setEnabled(False)
        self.stop_btn.clicked.connect(self.stop_worker)
        top.addWidget(self.stop_btn)
        top.addStretch()
        root.addLayout(top)
        self.opts = QStackedWidget()
        self.opts.addWidget(self._page_merge())
        self.opts.addWidget(self._page_bates())
        self.opts.addWidget(self._page_watermark())
        self.opts.addWidget(QWidget())  # Handled by StampTab
        self.opts.addWidget(self._page_crop())
        self.opts.addWidget(self._page_encrypt())
        self.opts.addWidget(self._page_compress())
        self.opts.addWidget(self._page_export_image())
        self.opts.addWidget(self._page_extract_text())
        self.opts.addWidget(self._page_metadata())
        mask = QWidget()
        form = QFormLayout(mask)
        self.mask_scope = QComboBox()
        self.mask_scope.addItems(["Все страницы", "Первая страница", "Последняя страница", "Диапазон"])
        form.addRow("Замазка на страницах", self.mask_scope)
        self.mask_ranges = QLineEdit()
        self.mask_ranges.setPlaceholderText("Например, 1, 3-5")
        form.addRow("Номера страниц", self.mask_ranges)
        form.setRowVisible(self.mask_ranges, False)
        self.mask_scope.currentIndexChanged.connect(lambda i: form.setRowVisible(self.mask_ranges, i == 3))
        info = QLabel("Нажмите «Запустить», выделите области мышью и проверьте результат. "
                      "Копии получат суффикс «_замазка». Белая заливка не гарантирует удаление всех скрытых данных.")
        info.setWordWrap(True)
        form.addRow(info)
        self.opts.addWidget(mask)
        root.addWidget(self.opts)
        self.filter_edit = QLineEdit()
        self.filter_edit.setPlaceholderText("🔍 Фильтр по имени...")
        self.filter_edit.textChanged.connect(self._apply_filter)
        root.addWidget(self.filter_edit)
        self.list = QListWidget()
        root.addWidget(self.list, 1)
        bot = QHBoxLayout()
        bot.addWidget(QLabel("Куда:"))
        self.out_edit = QLineEdit(str(default_output("batch_out")))
        bot.addWidget(self.out_edit, 1)
        ob = QPushButton("Обзор")
        ob.clicked.connect(self.pick_out)
        bot.addWidget(ob)
        root.addLayout(bot)
        pb_row = QHBoxLayout()
        self.pb = QProgressBar()
        pb_row.addWidget(self.pb, 1)
        self.eta_label = QLabel("Осталось: --:--")
        pb_row.addWidget(self.eta_label)
        root.addLayout(pb_row)
        self.log = QTextEdit()
        self.log.setReadOnly(True)
        self.log.setFixedHeight(80)
        self.log.document().setMaximumBlockCount(5000)
        root.addWidget(self.log)

    def stop_worker(self):
        if self.worker and self.worker.isRunning():
            self.worker.requestInterruption()
            self.log.append("⏹ Запрошено прерывание…")

    def _apply_filter(self, text: str):
        text = text.lower()
        for r in range(self.list.count()):
            item = self.list.item(r)
            if item:
                item.setHidden(text not in item.text().lower())

    def _page_merge(self):
        w = QWidget()
        f = QFormLayout(w)
        self.m_name = QLineEdit("merged.pdf")
        f.addRow("Итоговый файл:", self.m_name)
        return w

    def _page_bates(self):
        w = QWidget()
        f = QFormLayout(w)
        self.b_prefix = QLineEdit("")
        self.b_start = QSpinBox(); self.b_start.setRange(1, 99999999); self.b_start.setValue(1)
        self.b_digits = QSpinBox(); self.b_digits.setRange(1, 10); self.b_digits.setValue(4)
        self.b_size = QSpinBox(); self.b_size.setRange(6, 72); self.b_size.setValue(10)
        self.b_pos = QComboBox()
        self.b_pos.addItems(["Низ по центру", "Верх по центру", "Низ справа", "Верх справа"])
        f.addRow("Префикс:", self.b_prefix)
        f.addRow("Начать с:", self.b_start)
        f.addRow("Цифр в номере:", self.b_digits)
        f.addRow("Кегль:", self.b_size)
        f.addRow("Позиция:", self.b_pos)
        return w

    def _page_watermark(self):
        w = QWidget()
        f = QFormLayout(w)
        self.wm_text = QLineEdit("КОНФИДЕНЦИАЛЬНО")
        self.wm_size = QSpinBox(); self.wm_size.setRange(8, 200); self.wm_size.setValue(48)
        self.wm_opacity = QDoubleSpinBox()
        self.wm_opacity.setRange(0.05, 1.0)
        self.wm_opacity.setSingleStep(0.05)
        self.wm_opacity.setValue(0.30)
        self.wm_angle = QSpinBox(); self.wm_angle.setRange(-90, 90); self.wm_angle.setValue(45)
        self.wm_color = QColor(180, 0, 0)
        self.wm_btn = QPushButton("Выбрать цвет")
        self.wm_btn.clicked.connect(self.pick_wm_color)
        self._paint_wm_btn()
        f.addRow("Текст:", self.wm_text)
        f.addRow("Кегль:", self.wm_size)
        f.addRow("Прозрачность:", self.wm_opacity)
        f.addRow("Угол, °:", self.wm_angle)
        f.addRow("Цвет:", self.wm_btn)
        return w

    def _page_crop(self):
        w = QWidget()
        f = QFormLayout(w)
        self.c_top = QDoubleSpinBox()
        self.c_right = QDoubleSpinBox()
        self.c_bottom = QDoubleSpinBox()
        self.c_left = QDoubleSpinBox()
        for s in (self.c_top, self.c_right, self.c_bottom, self.c_left):
            s.setRange(0, 100); s.setSingleStep(1); s.setSuffix(" мм")
        f.addRow("Сверху:", self.c_top)
        f.addRow("Справа:", self.c_right)
        f.addRow("Снизу:", self.c_bottom)
        f.addRow("Слева:", self.c_left)
        return w

    def _page_encrypt(self):
        w = QWidget()
        f = QFormLayout(w)
        self.unlock = QCheckBox("Снять пароль с копии PDF")
        f.addRow(self.unlock)
        self.e_pw = QLineEdit()
        self.e_pw.setEchoMode(QLineEdit.Password)
        self.e_pw2 = QLineEdit()
        self.e_pw2.setEchoMode(QLineEdit.Password)
        f.addRow("Пароль:", self.e_pw)
        f.addRow("Повторите:", self.e_pw2)
        self.unlock.toggled.connect(lambda on: f.setRowVisible(self.e_pw2, not on))
        f.addRow(QLabel("Для снятия защиты введите действующий пароль. Копия сохраняется отдельно."))
        return w

    def _page_compress(self):
        w = QWidget()
        f = QFormLayout(w)
        self.k_subset = QCheckBox("Вырезать неиспользуемые шрифты (медленнее, меньше файл)")
        self.k_subset.setChecked(True)
        f.addRow(self.k_subset)
        f.addRow(QLabel("Удаляет мусор, сжимает потоки и изображения."))
        return w

    def _page_export_image(self):
        w = QWidget()
        f = QFormLayout(w)
        self.ex_fmt = QComboBox()
        self.ex_fmt.addItems(["PNG (без потерь, больше файл)", "JPG (с потерями, меньше файл)"])
        self.ex_dpi = QSpinBox()
        self.ex_dpi.setRange(72, 600); self.ex_dpi.setValue(150); self.ex_dpi.setSuffix(" DPI")
        self.ex_quality = QSpinBox()
        self.ex_quality.setRange(30, 100); self.ex_quality.setValue(90)
        self.ex_quality.setPrefix("JPG quality: ")
        f.addRow("Формат:", self.ex_fmt)
        f.addRow("Разрешение:", self.ex_dpi)
        f.addRow("", self.ex_quality)
        f.addRow(QLabel("Имя: <исходное>_p001.png, _p002.png, …"))
        return w

    def _page_extract_text(self):
        w = QWidget()
        f = QFormLayout(w)
        self.txt_join = QComboBox()
        self.txt_join.addItems(["Один TXT на каждый PDF", "Один общий TXT для всех"])
        self.txt_common_name = QLineEdit("all_text.txt")
        f.addRow("Режим:", self.txt_join)
        f.addRow("Имя общего файла:", self.txt_common_name)
        return w

    def _page_metadata(self):
        w = QWidget()
        f = QFormLayout(w)
        self.meta_title = QLineEdit("")
        self.meta_author = QLineEdit("")
        self.meta_subject = QLineEdit("")
        self.meta_keywords = QLineEdit("")
        f.addRow("Title:", self.meta_title)
        f.addRow("Author:", self.meta_author)
        f.addRow("Subject:", self.meta_subject)
        f.addRow("Keywords:", self.meta_keywords)
        f.addRow(QLabel("Пустое поле = не менять существующее значение."))
        return w

    def pick_wm_color(self):
        c = QColorDialog.getColor(self.wm_color, self)
        if c.isValid():
            self.wm_color = c
            self._paint_wm_btn()

    def _paint_wm_btn(self):
        color_swatch(self.wm_btn, self.wm_color)

    def add_files(self):
        fs, _ = QFileDialog.getOpenFileNames(self, "PDF-файлы", last_dir("open"), "PDF (*.pdf)")
        if fs:
            remember_dir("open", fs[0])
            self.add_paths([Path(f) for f in fs])

    def add_folder(self):
        d = QFileDialog.getExistingDirectory(self, "Папка с PDF", last_dir("open"))
        if d:
            remember_dir("open", d)
            self.add_paths(iter_files(Path(d), PDF_EXT))

    def add_paths(self, paths):
        pdfs = {p for p in paths if p.suffix.lower() == ".pdf"}
        if pdfs:
            self.files = sorted(set(self.files) | pdfs)
            self.reload()

    def reload(self):
        self.list.clear()
        for p in self.files:
            try:
                sz = fmt_size(p.stat().st_size)
            except OSError:
                sz = "—"
            self.list.addItem(f"{p}   ({sz})")
        self._apply_filter(self.filter_edit.text())

    def clear(self):
        self.files = []
        self.list.clear()

    def export_list(self):
        if not self.files:
            return
        f, _ = QFileDialog.getSaveFileName(
            self, "Экспорт списка", last_dir("save") or "", "Текст (*.txt)")
        if not f:
            return
        remember_dir("save", f)
        Path(f).write_text("\n".join(str(p) for p in self.files), encoding="utf-8")
        QMessageBox.information(self, "Экспорт", f"Сохранено: {f}")

    def pick_out(self):
        d = QFileDialog.getExistingDirectory(self, "Куда сохранить", last_dir("out"))
        if d:
            remember_dir("out", d)
            self.out_edit.setText(d)

    def _update_progress(self, i: int, n: int):
        if self.pb.maximum() != n:
            self.pb.setMaximum(n)
        self.pb.setValue(i)
        if self._start_time is not None and i > 0:
            elapsed = time.time() - self._start_time
            per = elapsed / i
            rem = per * (n - i)
            m, s = divmod(int(rem), 60)
            self.eta_label.setText(f"Осталось: {m:02d}:{s:02d}")

    def start(self):
        if self.worker and self.worker.isRunning():
            return
        if not self.files:
            return QMessageBox.information(self, "Пусто", "Добавь PDF-файлы.")
        op = self.mode.currentIndex()
        out = output_dir(self, self.out_edit)
        if out is None:
            return
        files = list(self.files)
        txt_join = self.txt_join.currentIndex() == 1
        txt_common = self.txt_common_name.text().strip() or "all_text.txt"
        if not txt_common.lower().endswith(".txt"):
            txt_common += ".txt"
        if op == 8 and txt_join:
            if ILLEGAL.search(txt_common):
                return QMessageBox.warning(self, "Имя файла", "Введи имя TXT без пути.")
            if (out / txt_common).exists() and QMessageBox.question(
                    self, "Перезапись", f"Заменить {txt_common}?") != QMessageBox.Yes:
                return
        if op == 0:
            name = self.m_name.text().strip() or "merged.pdf"
            if ILLEGAL.search(name):
                return QMessageBox.warning(self, "Имя файла", "Введи имя PDF без пути.")
            if not name.lower().endswith(".pdf"):
                name += ".pdf"
            if (out / name).exists() and QMessageBox.question(
                    self, "Перезапись",
                    f"«{name}» уже существует. Перезаписать?") != QMessageBox.Yes:
                return
        if op == 5:
            if not self.e_pw.text():
                return QMessageBox.warning(self, "Пароль", "Введи пароль.")
            if not self.unlock.isChecked() and self.e_pw.text() != self.e_pw2.text():
                return QMessageBox.warning(self, "Пароль", "Пароли не совпадают.")
        # Коллизии имён результата: одинаковые stem из разных папок затрут друг друга
        if op == 7 or (op == 8 and not txt_join):
            by_stem: dict[str, list[Path]] = {}
            for f in files:
                by_stem.setdefault(sanitize(f.stem).lower(), []).append(f)
            dups = {k: v for k, v in by_stem.items() if len(v) > 1}
            if dups:
                ex_hint = "png/jpg" if op == 7 else "txt"
                msg = (f"Одинаковые имена результата ({ex_hint}) — файлы затрут друг друга:\n"
                       + "\n".join(f"  {k}: " + ", ".join(str(p.parent) for p in v)
                                   for k, v in list(dups.items())[:8]))
                return QMessageBox.warning(self, "Конфликт имён", msg)
        if op not in (0, 7, 8) and len({f.name.casefold() for f in files}) < len(files):
            return QMessageBox.warning(self, "Конфликт имён",
                "PDF с одинаковыми именами затрут друг друга. Переименуй их перед запуском.")
        font = find_font()
        if op == 1 and font is None and has_non_ascii(self.b_prefix.text()):
            return QMessageBox.warning(
                self, "Шрифт",
                "В префиксе есть не-ASCII символы, но TTF-шрифт с кириллицей не найден.\n"
                "Установи Arial / DejaVuSans / LiberationSans (или убери кириллицу).")
        if op == 2 and font is None and has_non_ascii(self.wm_text.text()):
            return QMessageBox.warning(
                self, "Шрифт",
                "В тексте водяного знака есть не-ASCII символы, но TTF-шрифт не найден.\n"
                "Установи Arial / DejaVuSans / LiberationSans (или убери кириллицу).")
        overwriting = [f for f in files if (out / f.name).exists()
                       and (out / f.name).resolve() == f.resolve()]
        mask_plan = {}
        scope = self.mask_scope.currentIndex()
        ranges = self.mask_ranges.text().strip()
        if op == 10:
            if scope == 3 and not ranges:
                return QMessageBox.warning(self, "Замазка", "Укажите номера страниц.")
            dlg = WhiteoutDialog(self, files, scope, ranges)
            accepted = dlg.exec()
            dlg.deleteLater()
            if not accepted:
                return
            mask_plan = {path: tuple(dlg.custom.get(i, dlg.common)) for i, path in enumerate(files)}
        if op == 10 or (op == 5 and self.unlock.isChecked()):
            overwriting = []
        if op != 0 and op not in (7, 8) and overwriting and QMessageBox.question(
                self, "Перезапись",
                f"Будет перезаписано в исходной папке: {len(overwriting)} файл(ов).\n"
                f"Продолжить?") != QMessageBox.Yes:
            return
        self.log.clear()
        self.pb.setMaximum(len(files))
        self.pb.setValue(0)
        self._start_time = time.time()
        self.eta_label.setText("Осталось: --:--")
        self.run.setEnabled(False)
        self.stop_btn.setEnabled(True)
        if op == 0:
            def job(w: Worker):
                dst = fitz.open()
                ok = 0
                for i, p in enumerate(files, 1):
                    if w.isInterruptionRequested():
                        w.log.emit("Прервано пользователем")
                        dst.close()
                        return
                    w.log.emit(f"[{i}/{len(files)}] {p.name}")
                    try:
                        src = fitz.open(str(p))
                        try:
                            if src.needs_pass:
                                raise RuntimeError("защищён паролем")
                            dst.insert_pdf(src)
                            ok += 1
                        finally:
                            src.close()
                    except Exception as e:
                        LOG.warning("Operation failed", exc_info=True)
                        w.log.emit(f"   ОШИБКА: {conversion_error(e)}")
                    w.report_progress(i, len(files))
                total = len(dst)
                if w.isInterruptionRequested():
                    dst.close()
                    return
                if ok == len(files):
                    _save_as(dst, out / name, garbage=3, deflate=True)
                    w.log.emit(f"Готово: {out / name} (файлов: {ok}, страниц: {total})")
                else:
                    dst.close()
                    raise RuntimeError(f"Ошибок: {len(files) - ok}, файл не сохранён")
            self._launch(job)
            return
        pos_i = self.b_pos.currentIndex() if op == 1 else 0
        wm = (self.wm_text.text().strip() or "DRAFT", self.wm_size.value(),
              self.wm_opacity.value(), self.wm_angle.value(),
              (self.wm_color.redF(), self.wm_color.greenF(), self.wm_color.blueF()))
        crop = (self.c_top.value(), self.c_right.value(),
                self.c_bottom.value(), self.c_left.value())
        pw_text = self.e_pw.text()
        removing = op == 5 and self.unlock.isChecked()
        do_subset = self.k_subset.isChecked()
        ex_fmt = "jpg" if self.ex_fmt.currentIndex() == 1 else "png"
        ex_dpi = self.ex_dpi.value()
        ex_quality = self.ex_quality.value()
        b_start = self.b_start.value()
        prefix = self.b_prefix.text()
        digits = self.b_digits.value()
        bsize = self.b_size.value()
        meta = {
            "title": self.meta_title.text().strip(),
            "author": self.meta_author.text().strip(),
            "subject": self.meta_subject.text().strip(),
            "keywords": self.meta_keywords.text().strip(),
        }

        def job(w: Worker):
            ok = bad = 0
            n = len(files)
            counter = {'num': b_start}
            common_txt_buffer: list[str] = []
            for i, p in enumerate(files, 1):
                if w.isInterruptionRequested():
                    w.log.emit("Прервано пользователем")
                    break
                w.log.emit(f"[{i}/{n}] {p.name}")
                first_number = counter['num']
                try:
                    doc = fitz.open(str(p))
                    try:
                        if removing:
                            target = out / (p.stem + "_без_пароля.pdf")
                            if target.exists():
                                raise FileExistsError(f"Файл уже существует: {target}")
                            unlock_copy(doc, pw_text, target)
                            ok += 1
                            w.log.emit(f"Сохранено: {target}")
                        elif doc.needs_pass:
                            raise RuntimeError("защищён паролем")
                        elif op == 10:
                            target = out / (p.stem + "_замазка.pdf")
                            if target.exists():
                                raise FileExistsError(f"Файл уже существует: {target}")
                            if not whiteout_copy(doc, target, mask_plan[p], scope, ranges, w.isInterruptionRequested):
                                w.log.emit("Прервано пользователем")
                                break
                            ok += 1
                            w.log.emit(f"Сохранено: {target}")
                        elif op == 1:
                            for pi, page in enumerate(doc, 1):
                                label = f"{prefix}{counter['num']:0{digits}d}"
                                counter['num'] += 1
                                pr = page.rect
                                lw = text_width(label, bsize, font)
                                if pos_i == 0:
                                    pt = fitz.Point((pr.width - lw) / 2, pr.height - 18)
                                elif pos_i == 1:
                                    pt = fitz.Point((pr.width - lw) / 2, 24)
                                elif pos_i == 2:
                                    pt = fitz.Point(pr.width - lw - 18, pr.height - 18)
                                else:
                                    pt = fitz.Point(pr.width - lw - 18, 24)
                                if page.rotation:
                                    pt *= page.derotation_matrix
                                if not insert_text_best(page, pt, label, bsize,
                                                        (0, 0, 0), font):
                                    raise RuntimeError(f"стр. {pi}: номер не вставлен (нужен TTF)")
                            _save_as(doc, out / p.name, garbage=3, deflate=True)
                            ok += 1
                        elif op == 2:
                            for page in doc:
                                draw_watermark(page, wm[0], wm[1], wm[2],
                                               wm[3], wm[4], font)
                            _save_as(doc, out / p.name, garbage=3, deflate=True)
                            ok += 1
                        elif op == 4:
                            for pi in range(len(doc)):
                                page = doc[pi]
                                r = page.rect
                                nr = fitz.Rect(r.x0 + crop[3] * MM, r.y0 + crop[0] * MM,
                                               r.x1 - crop[1] * MM, r.y1 - crop[2] * MM)
                                if nr.width < 24 or nr.height < 24:
                                    raise RuntimeError(
                                        f"стр. {pi + 1}: поля слишком большие, "
                                        f"остаток {nr.width:.0f}×{nr.height:.0f} pt")
                                nr *= page.derotation_matrix
                                offset = page.cropbox.tl
                                page.set_cropbox(nr + (offset.x, offset.y, offset.x, offset.y))
                            _save_as(doc, out / p.name, garbage=3, deflate=True)
                            ok += 1
                        elif op == 5:
                            _save_as(doc, out / p.name,
                                     encryption=fitz.PDF_ENCRYPT_AES_256,
                                     user_pw=pw_text, owner_pw=pw_text,
                                     permissions=fitz.PDF_PERM_PRINT | fitz.PDF_PERM_COPY,
                                     garbage=3, deflate=True)
                            ok += 1
                        elif op == 6:
                            if do_subset:
                                try:
                                    doc.subset_fonts()
                                except Exception as e:
                                    LOG.warning("Operation failed", exc_info=True)
                                    w.log.emit(f"   шрифты: {e}")
                            _save_as(doc, out / p.name, garbage=4,
                                     deflate=True, clean=True)
                            ok += 1
                        elif op == 7:
                            stem = sanitize(p.stem)
                            for pi, page in enumerate(doc, 1):
                                pix = page.get_pixmap(dpi=ex_dpi, alpha=False)
                                fname = f"{stem}_p{pi:03d}.{ex_fmt}"
                                if ex_fmt == "jpg":
                                    data = pix.tobytes("jpeg", jpg_quality=ex_quality)
                                else:
                                    data = pix.tobytes("png")
                                with output_file(out / fname) as tmp:
                                    tmp.write_bytes(data)
                            ok += 1
                        elif op == 8:
                            full = "\n".join(page.get_text() for page in doc)
                            if txt_join:
                                common_txt_buffer.append(
                                    f"===== {p.name} =====\n{full}\n")
                            else:
                                with output_file(out / (sanitize(p.stem) + ".txt")) as tmp:
                                    tmp.write_text(full, encoding="utf-8")
                            ok += 1
                        elif op == 9:
                            cur_meta = dict(doc.metadata or {})
                            for k, v in meta.items():
                                if v:
                                    cur_meta[k] = v
                            doc.set_metadata(cur_meta)
                            _save_as(doc, out / p.name, garbage=3, deflate=True)
                            ok += 1
                    finally:
                        try:
                            if not doc.is_closed:
                                doc.close()
                        except Exception:
                            LOG.warning("Failed to close PDF after batch processing", exc_info=True)
                except Exception as e:
                    LOG.warning("Operation failed", exc_info=True)
                    counter['num'] = first_number
                    bad += 1
                    w.log.emit(f"   ОШИБКА: {conversion_error(e)}")
                w.report_progress(i, n)
            if op == 8 and txt_join and common_txt_buffer and not bad and not w.isInterruptionRequested():
                with output_file(out / txt_common) as tmp:
                    tmp.write_text("\n".join(common_txt_buffer), encoding="utf-8")
                w.log.emit(f"Общий TXT: {out / txt_common}")
            w.log.emit(f"\nИтого: обработано {ok} из {n}" +
                       (f", ошибок: {bad}" if bad else ""))
            if bad and not w.isInterruptionRequested():
                raise RuntimeError(f"Ошибок: {bad} из {n}. Подробности в журнале.")

        self._launch(job)

    def _launch(self, job):
        self.worker = Worker(job)
        self.worker.log.connect(self.log.append)
        self.worker.progress.connect(self._update_progress)
        self.worker.finished_ok.connect(self._done)
        win = self.window()
        if isinstance(win, Main):
            win.prepare_job(self)
        self.worker.start()

    def _done(self, ok, msg):
        self.run.setEnabled(True)
        self.stop_btn.setEnabled(False)
        self.log.append(msg)
        self.eta_label.setText(msg if ok else "Ошибка")
        if ok and isinstance(self.window(), Main):
            self.window().statusBar().showMessage("Пакетная операция: " + msg, 15000)


class WorkspaceTabs(QTabWidget):
    def paintEvent(self, event):
        super().paintEvent(event)
        painter = QPainter(self)
        painter.fillRect(0,0,self.width(),self.tabBar().height(),QColor("#142137"))
        painter.end()


class Main(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("MiniAcro")
        available = self.screen().availableGeometry().size()
        self.resize(QSize(1300, 860).boundedTo(available - QSize(24, 60)))
        self.setAcceptDrops(True)
        self.editor = EditorTab()
        self.rename = RenameTab()
        self.convert = ConvertTab()
        self.stamp = StampTab()
        self.batch = BatchTab()
        tabs = WorkspaceTabs()
        tabs.setObjectName("workspace")
        tabs.tabBar().setObjectName("sections")
        brand = QLabel("MiniAcro")
        brand.setObjectName("brand")
        tabs.setCornerWidget(brand, Qt.TopLeftCorner)
        brand.setFixedHeight(43)
        brand.setAlignment(Qt.AlignCenter)

        tabs.addTab(self.editor, "Редактор PDF")
        self.tools = QWidget()
        layout = QVBoxLayout(self.tools)
        self.operation = self.batch.mode
        self.operation.setObjectName("operation")
        self.operation.setMaxVisibleItems(8)
        from PySide6.QtWidgets import QListView
        self.operation.setView(QListView(self.operation))
        header = QHBoxLayout()
        header.addWidget(QLabel("Операция"))
        header.addWidget(self.operation)
        header.addStretch()
        self.queue_size = QLabel()
        header.addWidget(self.queue_size)
        layout.addLayout(header)
        self.operation.setItemText(3, "Вставить картинку / водяной знак")
        self.operation.addItem("Переименовать файлы")
        self.panels = QStackedWidget()
        for panel in (self.batch, self.stamp, self.rename):
            self.panels.addWidget(panel)
        layout.addWidget(self.panels)
        self.operation.currentIndexChanged.connect(self.change_operation)
        for listing in (self.batch.list, self.stamp.file_list, self.rename.table):
            model = listing.model()
            for signal in (model.rowsInserted, model.rowsRemoved, model.modelReset):
                signal.connect(self.update_count)
        self.update_count()
        tabs.addTab(self.tools, "Пакетные операции")
        tabs.addTab(self.convert, "PDF ⇄ Word")
        self.setCentralWidget(tabs)
        self.tabs = tabs
        self.last_tab = 0
        tabs.currentChanged.connect(self.switch_tab)
        tips = {
            "⟲": "Повернуть выбранные страницы на 90° влево",
            "⟳": "Повернуть выбранные страницы на 90° вправо",
            "−": "Уменьшить масштаб PDF • Ctrl + колесо мыши",
            "+": "Увеличить масштаб PDF • Ctrl + колесо мыши",
            "Весь лист": "Показать страницу целиком. Ctrl + колесо мыши меняет масштаб",
            "←": "Предыдущая страница для просмотра",
            "→": "Следующая страница для просмотра",
            "🗑": "Удалить выбранный набор настроек",
            "⟲ −90°": "Повернуть страницу влево только для выбранного файла",
            "⟳ +90°": "Повернуть страницу вправо только для выбранного файла",
            "↺ Сброс": "Отменить повороты страниц выбранного файла",
            "Вставить картинку": "Выберите файл, перетащите картинку на лист и настройте размер и угол",
            "Применить": "Применить изменения. Щёлкните по объекту, чтобы снова его изменить",
            "Удалить объект": "Удалить выделенную надпись или картинку • Delete",
            "Выбрать картинку": "Выбрать одно изображение для всех PDF из списка",
            "Вставить во все PDF": "Записать PDF с картинкой в выбранную папку результата",
            "Сохранить шаблон": "Сохранить настройки расположения картинки под новым именем",
            "💾 Сохранить": "Сохранить изменения PDF • Ctrl+S",
            "Сохранить как": "Сохранить PDF под другим именем или в другой папке",
            "📂 Открыть": "Выбрать PDF для редактирования • Ctrl+O",
            "↶ Отменить": "Отменить последнее действие • Ctrl+Z",
            "↷ Повторить": "Вернуть отменённое действие • Ctrl+Y",
            "➕ Объединить": "Добавить страницы других PDF в конец документа",
            "✂ Разрезать": "Разделить PDF на файлы по диапазонам страниц",
            "Извлечь страницы": "Сохранить выбранные страницы в отдельный PDF",

            "🅰 Текст (клик по странице)": "Нажмите кнопку, затем выберите место надписи на странице",
            "Добавить файлы": "Добавить один или несколько файлов в список",
            "Добавить папку": "Добавить подходящие файлы из папки и её подпапок",
            "Очистить": "Очистить список. Файлы на диске останутся",
            "Обзор": "Выбрать папку для результата",
            "Запустить": "Запустить выбранную операцию для всего списка • F5",
            "Остановить": "Остановить обработку после текущего файла или группы",
        }
        for button in self.findChildren(QPushButton):
            button.setToolTip(tips.get(button.text(), button.toolTip() or button.text().strip("…")))
            if button.text() in ("Переименовать","Запустить","Вставить во все PDF"):
                button.setObjectName("primary")
        for spin, hint in zip((self.stamp.sx, self.stamp.sy, self.stamp.sw, self.stamp.sh),
                              ("Центр по горизонтали", "Центр по вертикали", "Ширина", "Высота")):
            spin.setToolTip(hint + " в долях листа. Например, 0,50 означает половину.")
        self.stamp.stretch_cb.setToolTip("Задавать высоту независимо от ширины")
        self.dark_cb = QCheckBox("🌙 Тёмная тема")
        self.dark_cb.setChecked(SETTINGS.value("ui/dark", False, type=bool))
        self.dark_cb.toggled.connect(self.toggle_theme)
        self.statusBar().addPermanentWidget(self.dark_cb)
        help_button = QPushButton("Справка")
        help_button.clicked.connect(self.show_help)
        self.statusBar().addPermanentWidget(help_button)
        QShortcut(QKeySequence.HelpContents, self, self.show_help)
        self.statusBar().showMessage(
            "Ctrl+O   Открыть     •     Ctrl+S   Сохранить     •     Ctrl+колесо   Масштаб     •     F5   Запустить")
        QShortcut(QKeySequence("F5"), self, self._run_current)
        QShortcut(QKeySequence("Delete"), self, self._delete_selected)
        QShortcut(QKeySequence("Ctrl+Shift+O"), self, self._add_files_current)
        app = QApplication.instance()
        if app:
            apply_theme(app,self.dark_cb.isChecked())

    def show_help(self):
        dlg = QDialog(self)
        dlg.setWindowTitle("MiniAcro — руководство")
        layout = QVBoxLayout(dlg)
        content = QTextEdit()
        content.setReadOnly(True)
        content.setPlainText(
            "Редактор PDF\nОткройте PDF или перетащите файл. Колесо мыши листает страницы "
            "при достижении края. Ctrl+колесо, кнопки и поле процентов меняют масштаб.\n\n"
            "Страницы → Повышенная чёткость: после прокрутки уточняется видимая часть листа. Для сканов качество зависит от оригинала.\n\n"
            "Нажмите на слово или число один раз. Вверху введите замену и нажмите Enter либо выберите «Дублировать». "
            "Для скана сначала нажмите OCR и выберите подчёркнутое слово.\n\n"
            "Для надписи нажмите «Текст», введите её сверху, задайте шрифт и цвет, щёлкните на листе. "
            "После выделения доступны размеры, поворот и свойства. Перетащите фигуру за контур, а для изменения размера потяните за маркер. Цвет, толщину и непрозрачность можно изменить на верхней панели.\nДважды нажмите на текст, чтобы изменить абзац. Проверьте результат и нажмите Ctrl+Enter. В меню «Страницы» можно включить непрерывную прокрутку.\n\n"
            "Инструменты: поиск текста, замена фрагмента строки, OCR всего PDF или выбранных страниц, сравнение "
            "документов, направляющие и восстановление копии. Перенос слов работает в однородных горизонтальных абзацах. "
            "В сборку входят русский и английский языки OCR.\n\n"
            "Страницы: извлечение сохраняет один файл, разделение — несколько файлов. "
            "Ctrl+S — сохранить, Ctrl+Z — отменить, Ctrl+F — найти, Esc — отменить инструмент.\n\n"
            "Замазка: в меню «Инструменты» выберите замазку и протяните мышью по листу. "
            "Для нескольких PDF укажите страницы в пакетных операциях и нажмите «Запустить». "
            "Выделите области на образце. Для исключений включите «Отдельно для файла». "
            "Переключатель «Показать результат» показывает белую заливку.\n\n"
            "Пакетные операции: добавьте файлы, выберите операцию и папку результата. "
            "Для сравнения и конвертации оригиналы не изменяются.")
        layout.addWidget(content)
        buttons = QDialogButtonBox(QDialogButtonBox.Close)
        buttons.button(QDialogButtonBox.Close).setText("Закрыть")
        buttons.rejected.connect(dlg.reject)
        layout.addWidget(buttons)
        dlg.resize(620, 480)
        dlg.exec()
        dlg.deleteLater()

    def update_count(self, *_):
        panel = self.panels.currentWidget()
        count = len(panel.files)
        if getattr(self, "_last_count", None) != count:
            self.queue_size.setText(f"Файлов в очереди: {count}   •   PDF общие для всех операций")
            self._last_count = count

    def change_operation(self, index):
        previous = self.panels.currentWidget()
        panel = {3:self.stamp, 11:self.rename}.get(index,self.batch)
        if previous is panel:
            return
        pdfs = [f for f in previous.files if f.suffix.lower() in PDF_EXT]
        if previous is self.stamp and previous.doc:
            previous.doc.close()
            previous.doc = previous.cur_path = None
            previous.scene.clear()
        if panel is self.rename:
            others = [f for f in panel.files if f.suffix.lower() not in PDF_EXT]
            panel.files = pdfs + others
            panel.preview()
        else:
            panel.files = pdfs
            if panel is self.stamp:
                panel._reload_list()
            else:
                panel.reload()
        self.panels.setCurrentWidget(panel)
        self.update_count()

    def action_index(self):
        if self.tabs.currentWidget() is self.tools:
            return {self.rename:1, self.stamp:3, self.batch:4}[self.panels.currentWidget()]
        return self.tabs.currentIndex()

    def switch_tab(self, index):
        if self.last_tab == 0 and index:
            editor = self.editor
            if not editor.confirm_close():
                self.tabs.setCurrentIndex(0)
                return
            if editor.doc and (editor.pending() or editor._saved is not editor._revision):
                # Explicit discard. If reopening fails keep the edits and stay here.
                old = editor.doc
                editor.open_pdf(editor.path, confirmed=True)
                if old is editor.doc:
                    self.tabs.setCurrentIndex(0)
                    return
        self.last_tab = index

    def prepare_job(self, active):
        self.operation.setEnabled(False)
        # MuPDF не поддерживает параллельную обработку из разных потоков.
        self.setAcceptDrops(False)
        for i in range(self.tabs.count()):
            self.tabs.setTabEnabled(i, self.tabs.widget(i) is active or (i == 1 and active is self.panels.currentWidget()))
        self.editor._thumb_timer.stop()
        self.editor.detail.timer.stop()
        self.rename._preview_timer.stop()
        active.worker.finished.connect(self._job_finished)

    def _job_finished(self):
        if getattr(self, "_closing", False):
            return
        self.setAcceptDrops(True)
        self.operation.setEnabled(True)
        for i in range(self.tabs.count()):
            self.tabs.setTabEnabled(i, True)
        self.editor._schedule_thumbs()
        self.editor.detail.schedule()
        if self.rename.files:
            self.rename._schedule_preview()

    def toggle_theme(self, dark: bool):
        app = QApplication.instance()
        if app:
            apply_theme(app, dark)
        SETTINGS.setValue("ui/dark", dark)

    def _run_current(self):
        i = self.action_index()
        if i == 1:
            self.rename.apply()
        elif i == 2:
            self.convert.start()
        elif i == 3:
            self.stamp.apply_all()
        elif i == 4:
            self.batch.start()

    def _add_files_current(self):
        if self.action_index() == 3 and not self.stamp.file_list.isEnabled():
            return
        i = self.action_index()
        if i == 0:
            self.editor.open_pdf()
        elif i == 1:
            self.rename.add_files()
        elif i == 2:
            self.convert.add_files()
        elif i == 3:
            self.stamp.add_files()
        elif i == 4:
            self.batch.add_files()

    def _delete_selected(self):
        fw = QApplication.focusWidget()
        if isinstance(fw, (QLineEdit, QTextEdit)):
            return
        i = self.action_index()
        if i == 0:
            self.editor.delete_object()
        elif i == 1:
            self.rename.remove_sel()
        elif i == 2:
            self._remove_from_convert_list()
        elif i == 3:
            self._remove_from_stamp_list()
        elif i == 4:
            self._remove_from_batch_list()

    def _remove_from_convert_list(self):
        exts = self.convert.exts()
        visible = [p for p in self.convert.files if p.suffix.lower() in exts]
        rows = sorted({i.row() for i in self.convert.list.selectedIndexes()
                       if not self.convert.list.item(i.row()).isHidden()}, reverse=True)
        to_remove = set()
        for r in rows:
            if 0 <= r < len(visible):
                to_remove.add(visible[r])
        if to_remove:
            self.convert.files = [p for p in self.convert.files if p not in to_remove]
        self.convert.reload()

    def _remove_from_stamp_list(self):
        if not self.stamp.file_list.isEnabled():
            return
        rows = sorted({i.row() for i in self.stamp.file_list.selectedIndexes()
                       if not self.stamp.file_list.item(i.row()).isHidden()}, reverse=True)
        for r in rows:
            if 0 <= r < len(self.stamp.files):
                self.stamp.files.pop(r)
        self.stamp._reload_list()

    def _remove_from_batch_list(self):
        rows = sorted({i.row() for i in self.batch.list.selectedIndexes()
                       if not self.batch.list.item(i.row()).isHidden()}, reverse=True)
        for r in rows:
            if 0 <= r < len(self.batch.files):
                self.batch.files.pop(r)
        self.batch.reload()

    def closeEvent(self, e):
        workers = [self.convert.worker, self.stamp.worker, self.batch.worker]
        running = [w for w in workers if w and w.isRunning()]
        if running:
            e.ignore()
            if not getattr(self, "_closing", False):
                self._closing = True
                self.centralWidget().setEnabled(False)
                self.statusBar().showMessage("Останавливаю задачи, подожди…")
                for worker in running:
                    worker.requestInterruption()
                self._wait_for_workers()
            return
        if getattr(self, "_closing", False):
            self._closing = False
            self.centralWidget().setEnabled(True)
            self._job_finished()
        if not self.editor.confirm_close():
            e.ignore()
            return
        self.editor.stop_ocr(None)
        self.editor.clear_recovery()
        super().closeEvent(e)

    def _wait_for_workers(self):
        if any(tab.worker and tab.worker.isRunning()
               for tab in (self.convert, self.stamp, self.batch)):
            QTimer.singleShot(100, self._wait_for_workers)
        else:
            self.close()

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        paths = [Path(u.toLocalFile()) for u in e.mimeData().urls()
                 if u.isLocalFile() and u.toLocalFile()]
        files = []
        i = self.action_index()
        if i == 2:
            self.convert.add_paths(paths)
            return
        for p in paths:
            files.extend(iter_files(p, PDF_EXT | DOC_EXT | IMG_EXT) if p.is_dir() else [p])
        if i == 0:
            pdfs = [p for p in files if p.suffix.lower() == ".pdf"]
            if pdfs:
                self.editor.open_pdf(str(pdfs[0]))
                if self.editor.path == pdfs[0]:
                    for path in pdfs[1:]:
                        self.editor.track_document(path,False)
        elif i == 1:
            self.rename.add_paths(files)
        elif i == 3:
            self.stamp.add_paths(files)
        elif i == 4:
            self.batch.add_paths(files)


# ============================================================
#  САМОТЕСТ: python Miniacro.py --selftest
# ============================================================
def selftest() -> int:
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    passed = failed = 0
    app = QApplication.instance() or QApplication([])

    def check(name, fn):
        nonlocal passed, failed
        try:
            fn()
            print(f"  OK    {name}")
            passed += 1
        except Exception as e:
            LOG.warning("Operation failed", exc_info=True)
            print(f"  FAIL  {name}  ->  {type(e).__name__}: {e}")
            failed += 1

    class _MsgStub:
        """Подменяет глобальный QMessageBox на время теста (без модальных окон)."""
        Yes = 1
        No = 0

        def __init__(self):
            self.warned: list[str] = []

        def warning(self, parent, title, text, *a, **k):
            self.warned.append(str(text))
            return 0

        def critical(self, parent, title, text, *a, **k):
            self.warned.append(str(text))
            return 0

        def information(self, parent, title, text, *a, **k):
            self.warned.append(str(text))
            return 0

        def question(self, *a, **k):
            return self.Yes

    print("=== MiniAcro selftest ===")

    def t_sanitize():
        if not (sanitize('a:b*c?d"e<f>g|h') == 'a_b_c_d_e_f_g_h'):
            raise AssertionError('sanitize(\'a:b*c?d"e<f>g|h\') == \'a_b_c_d_e_f_g_h\'')
        if not (sanitize('CON') == '_CON'):
            raise AssertionError("sanitize('CON') == '_CON'")
        if not (sanitize('   ') == 'unnamed'):
            raise AssertionError("sanitize('   ') == 'unnamed'")
        if not (len(sanitize('x' * 500)) == 120):
            raise AssertionError("len(sanitize('x' * 500)) == 120")

    def t_translit():
        if not (translit('Привет') == 'Privet'):
            raise AssertionError("translit('Привет') == 'Privet'")
        if not (translit('Щука') == 'Shchuka'):
            raise AssertionError("translit('Щука') == 'Shchuka'")

    def t_fmt_size():
        if not (fmt_size(512) == '512 B'):
            raise AssertionError("fmt_size(512) == '512 B'")
        if not (fmt_size(1024) == '1.0 KB'):
            raise AssertionError("fmt_size(1024) == '1.0 KB'")

    def t_ranges_ok():
        if not (parse_ranges('1-3,4', 10) == [[0, 1, 2], [3]]):
            raise AssertionError("parse_ranges('1-3,4', 10) == [[0, 1, 2], [3]]")
        if not (parse_ranges('3-1', 10) == [[0, 1, 2]]):
            raise AssertionError("parse_ranges('3-1', 10) == [[0, 1, 2]]")

    def t_ranges_bad():
        for bad in ("abc", "0", "1-99", ""):
            try:
                parse_ranges(bad, 10)
            except ValueError:
                continue
            raise AssertionError(f"ожидалась ошибка для {bad!r}")

    def t_insert_no_font_cyr():
        d = fitz.open()
        pg = d.new_page()
        r = insert_text_best(pg, fitz.Point(50, 50), "Привет", 12, (0, 0, 0), None)
        if not (r is False):
            raise AssertionError('должно вернуть False')
        if not ('Привет' not in pg.get_text()):
            raise AssertionError('текст не должен попасть в PDF')
        d.close()

    def t_insert_ascii():
        d = fitz.open()
        pg = d.new_page()
        r = insert_text_best(pg, fitz.Point(50, 50), "Hello", 12, (0, 0, 0), None)
        if not (r is True):
            raise AssertionError('r is True')
        if not ('Hello' in pg.get_text()):
            raise AssertionError("'Hello' in pg.get_text()")
        d.close()

    def t_plan_collisions():
        with tempfile.TemporaryDirectory() as td:
            a = Path(td) / "a.pdf"; a.write_bytes(b"%PDF-1.4\n")
            b = Path(td) / "b.pdf"; b.write_bytes(b"%PDF-1.4\n")
            plan = build_plan([a, b], "same", "", "", "", "", "как есть", False, 1)
            dsts = [d for _, d in plan]
            if not (len(dsts) == 2 and len(set(dsts)) == 2):
                raise AssertionError('коллизии не разведены')

    def t_plan_missing():
        with tempfile.TemporaryDirectory() as td:
            ghost = Path(td) / "ghost.pdf"
            try:
                build_plan([ghost], "{name}", "", "", "", "", "как есть", False, 1)
            except ValueError as e:
                if not ('недоступен' in str(e)):
                    raise AssertionError("'недоступен' in str(e)")
                return
            raise AssertionError("ожидалась ошибка о недоступном файле")

    def t_rename_roundtrip():
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "old.pdf"; src.write_bytes(b"%PDF-1.4\n")
            dst = Path(td) / "new.pdf"
            log = Path(td) / "log.csv"
            apply_plan([(src, dst)], log)
            if not (dst.exists() and (not src.exists())):
                raise AssertionError('dst.exists() and (not src.exists())')
            n, skip = undo_log(log)
            if not ((n, skip) == (1, 0)):
                raise AssertionError(f'откат вернул {(n, skip)}')
            if not (src.exists() and (not dst.exists())):
                raise AssertionError('src.exists() and (not dst.exists())')

    def t_iter_files():
        with tempfile.TemporaryDirectory() as td:
            (Path(td) / "x.pdf").write_bytes(b"x")
            (Path(td) / "~$tmp.pdf").write_bytes(b"x")
            (Path(td) / "y.txt").write_bytes(b"x")
            got = iter_files(Path(td), PDF_EXT)
            if not ([p.name for p in got] == ['x.pdf']):
                raise AssertionError("[p.name for p in got] == ['x.pdf']")

    def t_worker_signals():
        for sig in ("progress", "log", "finished_ok", "result_count"):
            if not (hasattr(Worker, sig)):
                raise AssertionError(f'нет сигнала {sig}')

    def t_text_width():
        w = text_width("Hello", 12, None)
        if not (w > 0):
            raise AssertionError('w > 0')

    def t_del_page_last():
        global QMessageBox
        tab = EditorTab()
        d = fitz.open()
        d.new_page()
        tab.doc = d
        tab.refresh()
        stub = _MsgStub()
        real = QMessageBox
        QMessageBox = stub
        try:
            tab.del_page()
        finally:
            QMessageBox = real
        if not (len(tab.doc) == 1):
            raise AssertionError('последняя страница не должна удаляться')
        if not (any('Нельзя удалить все' in m for m in stub.warned)):
            raise AssertionError(f'нет нужного предупреждения: {stub.warned}')
        tab.doc.close()
        tab.doc = None
        tab.close()

    def t_conversion_folder():
        from unittest.mock import patch
        tab = ConvertTab()
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            (root / "Вложенная").mkdir()
            for name in ("А.PDF", "Вложенная/Б.DoCx", "В.doc", "~$В.doc", "Г.odt", "Д.png"):
                (root / name).touch()
            with patch.object(QFileDialog, "getExistingDirectory", return_value=td), patch.dict(globals(), remember_dir=lambda *_: None):
                for index, count in enumerate((1, 2, 1)):
                    tab.mode.setCurrentIndex(index)
                    tab.filter_edit.setText("нет совпадений")
                    tab.add_folder()
                    tab.add_folder()
                    if not (tab.list.count() == count and (not tab.list.item(0).isHidden())):
                        raise AssertionError('tab.list.count() == count and (not tab.list.item(0).isHidden())')
                tab.clear()
                if not ({p.name for p in tab.files} == {'А.PDF', 'Б.DoCx', 'В.doc'}):
                    raise AssertionError("{p.name for p in tab.files} == {'А.PDF', 'Б.DoCx', 'В.doc'}")
        tab.close()

    def t_batch_collisions():
        global QMessageBox
        tab = ConvertTab()
        with tempfile.TemporaryDirectory() as td:
            a = Path(td) / "A"; a.mkdir()
            b = Path(td) / "B"; b.mkdir()
            f1 = a / "doc.pdf"; f1.write_bytes(b"%PDF-1.4\n")
            f2 = b / "doc.pdf"; f2.write_bytes(b"%PDF-1.4\n")
            tab.mode.setCurrentIndex(0)
            tab.files = [f1, f2]
            tab.out.setText(str(Path(td) / "out"))
            stub = _MsgStub()
            real = QMessageBox
            QMessageBox = stub
            try:
                tab.start()
            finally:
                QMessageBox = real
            if not (any('затрут' in m for m in stub.warned)):
                raise AssertionError(f'нет предупреждения о коллизии: {stub.warned}')
            if not (tab.worker is None):
                raise AssertionError('задача не должна стартовать при коллизии')
        tab.close()

    def t_worker_interrupt():
        got = []

        def job(w):
            w.requestInterruption()

        w = Worker(job)
        w.finished_ok.connect(lambda ok, msg: got.append((ok, msg)))
        w.start()
        if not (w.wait(5000)):
            raise AssertionError('воркер не завершился')
        for _ in range(50):
            app.processEvents()
            if got:
                break
            time.sleep(0.01)
        if not (got):
            raise AssertionError('finished_ok не пришёл')
        ok, msg = got[0]
        if not (ok is True and msg == 'Прервано'):
            raise AssertionError(f"ожидалось (True, 'Прервано'), got {(ok, msg)}")

    def t_rename_swap():
        with tempfile.TemporaryDirectory() as td:
            a, b, log = [Path(td) / name for name in ("a.pdf", "b.pdf", "log.csv")]
            a.write_bytes(b"A")
            b.write_bytes(b"B")
            apply_plan([(a, b), (b, a)], log)
            if not ((a.read_bytes(), b.read_bytes()) == (b'B', b'A')):
                raise AssertionError("(a.read_bytes(), b.read_bytes()) == (b'B', b'A')")
            if not (undo_log(log) == (2, 0)):
                raise AssertionError('undo_log(log) == (2, 0)')
            if not ((a.read_bytes(), b.read_bytes()) == (b'A', b'B')):
                raise AssertionError("(a.read_bytes(), b.read_bytes()) == (b'A', b'B')")

    def t_rename_failure():
        from unittest.mock import patch
        with tempfile.TemporaryDirectory() as td:
            a, b, log = [Path(td) / name for name in ("a.pdf", "b.pdf", "log.csv")]
            a.write_bytes(b"A")
            b.write_bytes(b"B")
            move = _move_new
            calls = 0

            def fail_once(src, dst):
                nonlocal calls
                calls += 1
                if calls == 4:
                    raise OSError("Имитируем сбой второй фазы")
                move(src, dst)

            with patch.dict(globals(), {"_move_new": fail_once}):
                try:
                    apply_plan([(a, b), (b, a)], log)
                except OSError:
                    pass
                else:
                    raise AssertionError("Ожидался сбой переименования")
            if not ((a.read_bytes(), b.read_bytes()) == (b'A', b'B')):
                raise AssertionError("(a.read_bytes(), b.read_bytes()) == (b'A', b'B')")
            if not (set(Path(td).iterdir()) == {a, b}):
                raise AssertionError('set(Path(td).iterdir()) == {a, b}')

    def t_layers():
        from unittest.mock import patch
        with tempfile.TemporaryDirectory() as td, patch.dict(globals(), {"QMessageBox": _MsgStub()}):
            path = Path(td) / "test.pdf"
            with fitz.open() as pdf:
                page = pdf.new_page()
                page.insert_text((60, 60), "REMOVE")
                page.insert_text((60, 150), "KEEP")
                pdf.save(str(path))
            tab = EditorTab()
            tab.path = path
            tab.doc = fitz.open(str(path))
            try:
                tab.refresh()
                style = ["Привет", QFont().family(), 16, "#000000"]
                data, pm = tab.text_preview(style)
                tab.begin_object(data, pm, style)
                tab.staged.setPos(QPointF(200,200))
                if not (tab.commit_image()):
                    raise AssertionError('Вставка')
                tab.do_undo()
                if list(object_records(tab.doc[0])):
                    raise AssertionError('not list(object_records(tab.doc[0]))')
                tab.do_redo()
                tab.save()
                tab.open_pdf(str(path))
                tab.select_object(QPointF(200,200))
                if not (tab.style == style and (not tab.pending())):
                    raise AssertionError('tab.style == style and (not tab.pending())')
                tab.angle.setValue(25)
                if not (tab.pending() and tab.commit_image()):
                    raise AssertionError('tab.pending() and tab.commit_image()')
                tab.save()
                with fitz.open(str(path)) as saved:
                    if not (len(list(object_records(saved[0]))) == 1):
                        raise AssertionError('len(list(object_records(saved[0]))) == 1')
                    if not ('KEEP' in saved[0].get_text()):
                        raise AssertionError("'KEEP' in saved[0].get_text()")
            finally:
                if tab.doc is not None:
                    tab.doc.close()
                tab.close()

    def t_reopen():
        from unittest.mock import patch

        from PySide6.QtTest import QTest
        with tempfile.TemporaryDirectory() as td, patch.object(QMessageBox, "information"):
            folder = Path(td)
            paths = [folder / name for name in ("А.pdf", "Б.pdf")]
            with fitz.open() as pdf:
                pdf.new_page(width=320, height=400)
                for path in paths:
                    pdf.save(str(path))
            logo = folder / "image.png"
            pm = QPixmap(100,50)
            pm.fill(QColor("red"))
            if not (pm.save(str(logo))):
                raise AssertionError('pm.save(str(logo))')
            tab = EditorTab()
            tab.resize(1100,800)
            tab.show()
            answers = []
            def answer(box):
                answers.append(box.text())
                next(b for b in box.buttons() if b.text()=="Сохранить").click()
                return 0
            try:
                tab.open_pdf(paths[0])
                tab.stage_image(logo)
                tab.staged.setPos(210,210)
                app.processEvents()
                view = tab.view
                def drag(start, end):
                    QTest.mousePress(view.viewport(), Qt.LeftButton, pos=view.mapFromScene(start))
                    QTest.mouseMove(view.viewport(), view.mapFromScene(end))
                    QTest.mouseRelease(view.viewport(), Qt.LeftButton, pos=view.mapFromScene(end))
                corners = view.handles()
                drag(corners[2], corners[2]+QPointF(40,20))
                if not ((view.handles()[0] - corners[0]).manhattanLength() < 0.2):
                    raise AssertionError('(view.handles()[0] - corners[0]).manhattanLength() < 0.2')
                if not (tab.iw.value() > 60):
                    raise AssertionError('tab.iw.value() > 60')
                center = tab.staged.pos()
                drag(view.handles()[4],center+QPointF(90,0))
                if not (abs(tab.angle.value() - 90) < 1):
                    raise AssertionError('abs(tab.angle.value() - 90) < 1')
                with patch.object(QMessageBox, "exec", answer):
                    tab.open_pdf(paths[1])
                    tab.rotate(90)
                    tab.open_pdf(paths[0])
                    tab.select_object(center)
                    if not (tab.staged and (not tab.pending())):
                        raise AssertionError('tab.staged and (not tab.pending())')
                    tab.angle.setValue(30)
                    tab.open_pdf(paths[1])
                    tab.open_pdf(paths[0])
                if not (len(answers) == 3 and tab.path == paths[0]):
                    raise AssertionError('len(answers) == 3 and tab.path == paths[0]')
                if not (len(list(object_records(tab.doc[0]))) == 1):
                    raise AssertionError('len(list(object_records(tab.doc[0]))) == 1')
                tab.select_object(center)
                if not (tab.angle.value() == 30):
                    raise AssertionError('tab.angle.value() == 30')
            finally:
                if tab.doc is not None:
                    tab.doc.close()
                tab.close()

    def t_workspace():
        from unittest.mock import patch
        with tempfile.TemporaryDirectory() as td:
            paths = [Path(td)/name for name in ("А.pdf","Б.pdf")]
            with fitz.open() as pdf:
                pdf.new_page()
                pdf.new_page()
                for path in paths:
                    pdf.save(str(path))
            win = Main()
            ed = win.editor
            try:
                ed.open_pdf(paths[0])
                ed.step_page(1)
                ed.open_pdf(paths[1])
                ed.rotate(90)
                with patch.object(ed, "confirm_close", return_value=False):
                    ed.documents.setCurrentRow(0)
                if not (ed.path == paths[1] and ed.documents.currentRow() == 1):
                    raise AssertionError('ed.path == paths[1] and ed.documents.currentRow() == 1')
                with patch.object(QMessageBox,"information"):
                    ed.save()
                ed.documents.setCurrentRow(0)
                if not (ed.thumbs.currentRow() == 1 and ed.path == paths[0]):
                    raise AssertionError('ed.thumbs.currentRow() == 1 and ed.path == paths[0]')
                ed.close_document(0)
                if not (ed.path == paths[1] and ed.doc[0].rotation == 90):
                    raise AssertionError('ed.path == paths[1] and ed.doc[0].rotation == 90')
                ed.close_document(0)
                if not (ed.doc is None and (not ed.documents.count())):
                    raise AssertionError('ed.doc is None and (not ed.documents.count())')
                win.batch.add_paths(paths)
                win.operation.setCurrentIndex(11)
                if not (win.rename.files == paths):
                    raise AssertionError('win.rename.files == paths')
                win.operation.setCurrentIndex(3)
                if not (win.stamp.files == paths):
                    raise AssertionError('win.stamp.files == paths')
                win.stamp.clear()
                win.operation.setCurrentIndex(6)
                if win.batch.files:
                    raise AssertionError('not win.batch.files')
            finally:
                for panel in (ed,win.stamp):
                    if panel.doc:
                        panel.doc.close()
                        panel.doc=None
                win.close()

    def t_failed_save():
        with tempfile.TemporaryDirectory() as td:
            target = Path(td) / "report.pdf"
            target.write_bytes(b"old")
            try:
                with output_file(target) as tmp:
                    tmp.write_bytes(b"partial")
                    raise OSError("Сбой записи")
            except OSError:
                pass
            if not (target.read_bytes() == b'old'):
                raise AssertionError("target.read_bytes() == b'old'")
            if not (list(Path(td).iterdir()) == [target]):
                raise AssertionError('list(Path(td).iterdir()) == [target]')

    def t_batch_pdf_names():
        from unittest.mock import patch
        with tempfile.TemporaryDirectory() as td:
            tab = BatchTab()
            tab.mode.setCurrentIndex(6)
            tab.files = [Path(td) / subdir / "same.pdf" for subdir in ("A", "B")]
            tab.out_edit.setText(td)
            stub = _MsgStub()
            with patch.dict(globals(), {"QMessageBox": stub, "remember_dir": lambda *_: None}):
                tab.start()
            if not (tab.worker is None and any('затрут' in msg for msg in stub.warned)):
                raise AssertionError("tab.worker is None and any(('затрут' in msg for msg in stub.warned))")
            tab.close()

    check("Обмен имён и откат", t_rename_swap)
    check("Сбой в середине переименования", t_rename_failure)
    check("Вкладки документов и общая очередь PDF", t_workspace)
    check("Мышь и повторное сохранение двух PDF", t_reopen)
    check("Редактирование надписи после сохранения", t_layers)
    check("Сохранение исходного файла при сбое", t_failed_save)
    check("Пакетная обработка: совпадение имён PDF", t_batch_pdf_names)
    check("sanitize", t_sanitize)
    check("translit", t_translit)
    check("fmt_size", t_fmt_size)
    check("parse_ranges: корректные", t_ranges_ok)
    check("parse_ranges: мусор отвергается", t_ranges_bad)
    check("insert_text_best: кириллица без TTF не вставляется", t_insert_no_font_cyr)
    check("insert_text_best: ASCII вставляется", t_insert_ascii)
    check("build_plan: коллизии разведены", t_plan_collisions)
    check("build_plan: удалённый файл -> понятная ошибка", t_plan_missing)
    check("apply_plan + undo_log: полный круг", t_rename_roundtrip)
    check("iter_files: фильтры и ~$", t_iter_files)
    check("Worker: все сигналы на месте", t_worker_signals)
    check("text_width", t_text_width)
    check("del_page: последнюю страницу удалить нельзя", t_del_page_last)
    check("Convert: смешанная папка и фильтрация", t_conversion_folder)
    check("Convert: коллизии имён результата", t_batch_collisions)
    check("Worker: прерывание -> «Прервано»", t_worker_interrupt)

    def t_gui():
        win = Main()
        if not (win.batch.mode.count() == win.batch.opts.count() + 1):
            raise AssertionError('число операций != число страниц настроек')
        if not (win.batch.mode.count() == 12 and win.tabs.count() == 3):
            raise AssertionError('win.batch.mode.count() == 12 and win.tabs.count() == 3')
        if not ('картинк' in win.batch.mode.itemText(3)):
            raise AssertionError("'картинк' in win.batch.mode.itemText(3)")
        for tab in (win.convert, win.stamp, win.batch):
            if not (hasattr(tab, 'eta_label')):
                raise AssertionError('нет ETA')
            if not (hasattr(tab, '_update_progress')):
                raise AssertionError('нет _update_progress')
        for tab in (win.rename, win.convert, win.stamp, win.batch):
            if not (hasattr(tab, 'filter_edit')):
                raise AssertionError('нет фильтра')
            if not (hasattr(tab, 'export_list')):
                raise AssertionError('нет экспорта')
        for m in ("_run_current", "_delete_selected", "_add_files_current",
                  "_remove_from_convert_list", "_remove_from_stamp_list",
                  "_remove_from_batch_list"):
            if not (hasattr(win, m)):
                raise AssertionError(f'нет метода {m}')
        if not (hasattr(win.rename, '_preview_timer')):
            raise AssertionError('нет live-превью')
        win.close()

    check("GUI: структура вкладок, ETA, фильтры, шорткаты", t_gui)

    print(f"=== Итого: OK={passed}  FAIL={failed} ===")
    if failed:
        print("ЕСТЬ ПРОБЛЕМЫ — пришли этот вывод целиком.")
    else:
        print("Всё чисто. Запускай: python Miniacro.py")
    return 1 if failed else 0


def desktop_check(app, win):
    if getattr(sys, "frozen", False):
        with fitz.open() as sample:
            page = sample.new_page(width=340, height=100)
            writer = fitz.TextWriter(page.rect)
            writer.append((20, 60), "ПРОТОКОЛ 12345", font=fitz.Font("cjk"), fontsize=24)
            writer.write_text(page)
            russian = page.get_pixmap(dpi=240).tobytes()
            sample.delete_page(0)
            page = sample.new_page(width=340, height=100)
            page.insert_image(page.rect, stream=russian)
            numbers = sample.new_page(width=340, height=100)
            numbers.insert_text((30, 60), "123 123 123", fontsize=30)
            bitmap = numbers.get_pixmap(matrix=fitz.Matrix(3, 3)).tobytes()
            scan = sample.new_page(width=340, height=100)
            scan.insert_image(scan.rect, stream=bitmap)
            probe = EditorTab()
            probe.doc = sample
            for row, expected in ((0, ["ПРОТОКОЛ", "12345"]), (2, ["123"]*3)):
                probe.refresh(row)
                probe.ocr_page()
                deadline = time.monotonic()+40
                while probe.ocr_task and time.monotonic() < deadline:
                    app.processEvents()
                    time.sleep(.02)
                probe.stop_ocr(None)
                words = probe.ocr_words
                if [w[1] for w in words] != expected:
                    raise RuntimeError(f"Bundled OCR failed on scan {row}")
            probe.doc = None
            probe.deleteLater()
            change_word(scan, words[1], "555", words)
            if "555" not in scan.get_text():
                raise RuntimeError("Cannot replace recognized number")
    """Проверка собранной программы с настоящим окном и временным документом."""
    from docx import Document
    from PIL import Image

    app.processEvents()
    print("Qt:", app.platformName(), "OS:", platform.platform())
    if not (win.isVisible() and win.tabs.count() == 3 and (not win.grab().isNull())):
        raise AssertionError('win.isVisible() and win.tabs.count() == 3 and (not win.grab().isNull())')
    with tempfile.TemporaryDirectory() as td:
        folder = Path(td)
        path = folder / "Тест запуска.pdf"
        with fitz.open() as pdf:
            page = pdf.new_page()
            page.insert_text((60, 75), "MiniAcro desktop")
            pdf.save(str(path))
        try:
            win.editor.open_pdf(str(path))
            if not (win.editor.doc is not None and win.editor.thumbs.count() == 1):
                raise AssertionError('win.editor.doc is not None and win.editor.thumbs.count() == 1')
            win.editor.rotate(90)
            if not (win.editor.doc[0].rotation == 90):
                raise AssertionError('win.editor.doc[0].rotation == 90')
            win.editor.do_undo()
            if not (win.editor.doc[0].rotation == 0):
                raise AssertionError('win.editor.doc[0].rotation == 0')
            win.editor.do_redo()
            if not (win.editor.doc[0].rotation == 90):
                raise AssertionError('win.editor.doc[0].rotation == 90')
        finally:
            if win.editor.doc is not None:
                win.editor.doc.close()
                win.editor.doc = None
        image = folder / "image.png"
        Image.new("RGB", (40, 20), "red").save(image)
        if not (image_ratio(str(image)) == 0.5):
            raise AssertionError('image_ratio(str(image)) == 0.5')
        target = folder / "Тест.docx"
        editable_docx(path, target)
        if not ('MiniAcro' in Document(target)._element.xml):
            raise AssertionError("'MiniAcro' in Document(target)._element.xml")
        facsimile_docx(path, target)
        if not (len(Document(target)._element.xpath('//wp:anchor')) == 1):
            raise AssertionError("len(Document(target)._element.xpath('//wp:anchor')) == 1")
    win.close()
    print("PASS: native window, PDF, rotation, undo/redo, image and DOCX")
    return 0


if __name__ == "__main__":
    import multiprocessing
    multiprocessing.freeze_support()
    if "--selftest" in sys.argv:
        sys.exit(selftest())
    app = QApplication(sys.argv)
    win = Main()
    win.show()
    if "--desktop-check" in sys.argv:
        sys.exit(desktop_check(app, win))
    if len(sys.argv) > 1:
        document = Path(sys.argv[1])
        if document.suffix.lower() == ".pdf" and document.is_file():
            win.editor.open_pdf(str(document))
    sys.exit(app.exec())
