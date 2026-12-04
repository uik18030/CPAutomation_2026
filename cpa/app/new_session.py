"""New session page (docs/App_Design.md section 5): session name, old / latest file boxes,
Swap, mode, more options, Start comparison (runs in the background).

Quick start from the main page: set_files([one or two paths]) - two files are put in order by
guess_order() (version numbers -> words old/new -> modified date); nothing starts until Start.

Signals:  back()   session_ready(session folder)  - main.py opens the Review page.
"""

from __future__ import annotations

import re
import shutil
import time 
import zipfile
from pathlib import Path

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtWidgets import (QFileDialog, QFrame, QGridLayout, QHBoxLayout, QInputDialog, QLabel,
                               QLineEdit, QMessageBox, QProgressBar, QScrollArea,
                               QSizePolicy, QVBoxLayout, QWidget)

from cpa import convert
from cpa.app import theme, worker
from cpa.app.home import (BASE_SIZE, OUTPUT, TEMPLATE, ZOOM_STEP, _button, _card, _label, _scale_css,
                          _short, check_drop, check_template, office_app, zoom_widgets)
from cpa.app.session import Session, engine_block
from cpa.app.stats import Stats

CARD_WIDTH = 760
# "Ver5.0", "ver 6", "v3", "Rev.2", "R1.2" (not inside a word)
VERSION_RE = re.compile(r"(?i)(?<![a-z])(ver\.?|rev\.?|v|r)\s*(\d+(?:[._]\d+)*)(?![\d])")
OLD_RE = re.compile(r"(?i)(?<![a-z])old(?![a-z])|旧")
NEW_RE = re.compile(r"(?i)(?<![a-z])(new|latest)(?![a-z])|新")
STEPS = ("Reading the old", "Reading the new", "Comparing", "Making screenshots")

# ------------------------------------------------------------------ file helpers (no Qt)
def version(path):
    """(text, numbers) of the last version mark in the file name, e.g. ("Ver5.0", (5, 0)), or None."""
    found = list(VERSION_RE.finditer(Path(path).stem))
    if not found:
        return None
    m = found[-1]
    return m.group(0), tuple(int(x) for x in re.split(r"[._]", m.group(2)))

def _padded(nums: tuple) -> tuple:
    return nums + (0,) * (6 - len(nums))

def guess_order(a, b) -> tuple[str, str, str]:
    """(old, latest, how it was decided). The order the files were dropped in is not used."""
    a, b = str(a), str(b)
    va, vb = version(a), version(b)
    if va and vb and _padded(va[1]) != _padded(vb[1]):
        return (a, b, "version_numbers") if _padded(va[1]) < _padded(vb[1]) else (b, a, "version numbers")
    na , nb = Path(a).stem, Path(b).stem
    a_old, b_old = bool(OLD_RE.search(na)), bool(OLD_RE.search(nb))
    a_new, b_new = bool(NEW_RE.search(na)), bool(NEW_RE.search(nb))
    if (a_old or b_new) and not (b_old or a_new):
        return a, b, "the words old / new"
    if (b_old or a_new) and not (a_old or b_new):
        return b, a, "the words old / new"
    if Path(a).stat().st_mtime <= Path(b).stat().st_mtime:
        return a, b, "modified dates"
    return b, a, "modified dates"

def session_name(old, new) -> str:
    """e.g. "PM-1 Ver5.0 → Ver6.0" from PM-1_Ver5.0.pdf and PM-1_Ver6.0.docx."""
    vo, vn = version(old), version(new)
    if vo and vn:
        stem = Path(old).stem
        m = list(VERSION_RE.finditer(stem))[-1]
        base = re.sub(r"[_\s]+", " ", stem[:m.start()] + stem[m.end():]).strip(" -_.")
        return f"{base} {vo[0]} → {vn[0]}".strip()
    return f"{Path(old).stem} → {Path(new).stem}"

def file_meta(path) -> dict:
    """Name, type, pages (None = unknown), folder and password state for a file box."""
    p = Path(path)
    meta = {"name": p.name, "folder": str(p.parent), "pages": None, "locked": False, "broken": False}
    suffix = p.suffix.lower()
    if suffix == ".pdf":
        meta["kind"] = "PDF"
        import pypdfium2 as pdfium
        try:
            pdf = pdfium.PdfDocument(str(p), password=convert.get_password(p))
            meta["pages"] = len(pdf)
            pdf.close()
        except pdfium.PdfiumError as e:          # code 4 = needs a password, others = damaged file
            meta["locked" if getattr(e, "err_code", None) == 4 else "broken"] = True
    elif suffix == ".docx":
        meta["kind"] = "Word"
        try:
            with zipfile.ZipFile(p) as z:
                found = re.search(rb"<Pages>(\d+)</Pages>", z.read("docProps/app.xml"))
                meta["pages"] = int(found.group(1)) if found else None
        except KeyError:
            pass
        except zipfile.BadZipFile:            # a password-protected .docx is not a zip file
            meta["locked"] = True
    else:
        meta["kind"] = "Word 97-2003"
    return meta

def meta_text(meta: dict) -> str:
    parts = [f"{meta['pages']} pages"] if meta["pages"] else []
    parts.append(meta["kind"])
    if meta["broken"]:
        parts.append("cannot be opened (damaged or not a real PDF)")
    else:
        parts.append("password protected 🔒" if meta["locked"] else _short(meta["folder"], 44))
    return "  ·  ".join(parts)

# ------------------------------------------------------------------ widgets
class FileBox(QFrame):
    """One spec file: shows name, pages, type, folder; drop a file on it or press Change…."""
    dropped = Signal(str)
    choose = Signal()

    def __init__(self, title: str, path: str | None, message: str = ""):
        super().__init__()
        self.setObjectName("drop")
        self.setAcceptDrops(True)
        t = theme.colors()
        h = QHBoxLayout(self)
        h.setContentsMargins(16, 14, 16, 14)
        icon = QLabel("▤")
        icon.setStyleSheet(f"font-size:26px; color:{t['accent']};")
        h.addWidget(icon)
        col = QVBoxLayout()
        col.setSpacing(2)
        col.addWidget(_label(title, "eyebrow"))
        if path:
            try:
                meta = file_meta(path)
                col.addWidget(_label(meta["name"], "h2"))
                col.addWidget(_label(meta_text(meta), "muted"))
            except OSError:
                col.addWidget(_label(Path(path).name, "h2"))
                message = message or "This file was moved or deleted - choose it again."
        else:
            col.addWidget(_label("No file chosen", "h2"))
            col.addWidget(_label("Drop a PDF or Word file here, or press Choose…", "muted"))
        self.message = _label(message, wrap=True)
        self.message.setStyleSheet(f"color:{t['warn']}; font-weight:600;")
        self.message.setVisible(bool(message))
        col.addWidget(self.message)
        h.addLayout(col, 1)
        change = _button("Change…" if path else "Choose…")
        change.clicked.connect(self.choose)
        h.addWidget(change)

    def _hover(self, on:bool) -> None:    
        self.setProperty("hover", "true" if on else "false")
        self.style().unpolish(self)
        self.style().polish(self)

    def dragEnterEvent(self, event) -> None:
        if event.mimeData().hasUrls() and all(u.isLocalFile() for u in event.mimeData().urls()):
            event.acceptProposedAction()
            self._hover(True)

    def drafLeaveEvent(self, event) -> None:
        self._hover(False)

    def dropEvent(self, event) -> None:
        self._hover(False)
        paths = [u.toLocalFile() for u in event.mimeData().urls()]
        event.acceptProposedAction()
        self.dropped.emit(paths[0] if len(paths) == 1 else "")     # "" = more than one file

# ------------------------------------------------------------------ page
class NewSessionPage(QWidget):
    back = Signal()
    session_ready = Signal(object)  # session folder (Path)

    def __init__(self, sessions_root=None, stats_path=None, template=None):
        super().__init__()
        self.setObjectName("page")
        self.sessions_root = Path(sessions_root or OUTPUT / "sessions")
        self.stats_path = stats_path
        self.template = Path(template or TEMPLATE)
        self.zoom = 1.0
        self.zoom_timer = QTimer(self, singleShot=True, interval=150)
        self.zoom_timer.timeout.connect(self.rezoom)
        self.scroll=QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(self.scroll)
        self.reset()

    def reset(self) -> None:
        """Empty form (also after a session was started)."""
        self.files = {"old": None, "new": None}
        self.messages = {"old":"", "new":""}
        self.name = ""
        self.auto_name = ""
        self.note = ""          # how old / latest were guessed
        self.more = False
        self.running = False
        self.step, self.progress_text = 0, ""
        self.session = None
        self.refresh()

    def set_files(self, paths: list[str]) -> None:
        """Quick start: 1 file -> old spec; 2 files -> old / latest guessed. Nothing starts yet."""
        self.reset()
        paths = [str(p) for p in paths][:2]
        if len(paths) == 2:
            old, new, how = guess_order(*paths)
            self.files = {"old": old, "new": new}
            self.note = f"Old and latest were recognised from the {how}. Check them - Swap if they are the wrong way round."
        elif paths:
            self.files["old"] = paths[0]
        self._update_name()
        self.refresh()

    def _update_name(self) -> None:
        """Fill the name from the files, unless the user typed their own."""
        if self.files["old"] and self.files["new"] and self.name in ("", self.auto_name):
            self.auto_name = self.name = session_name(self.files["old"], self.files["new"])

    def _set_file(self, side: str , path: str) -> None:
        if not path:
            self.messages[side] =  "Drop one file here (two files can be dropped on the main page)."
        elif problem := check_drop([path]):
            self.messages[side] = problem
        else:
            self.files[side], self.messages[side] = path, ""
            self.note = ""
            self._update_name()
        self.refresh()

    def _choose(self, side: str) -> None:
        start = self.files[side] or self.files["old"] or self.files["new"] or ""
        path, _ = QFileDialog.getOpenFileName(self, "Choose the old spec" if side == "old" else "Choose the latest spec",
                                              str(Path(start).parent) if start else "", "Specs (*.pdf *.docx *.doc)")
        if path:
            self._set_file(side, path)

    def swap(self) -> None:
        self.files ={"old": self.files["new"], "new": self.files["old"]}
        self.messages = {"old": self.messages["new"], "new": self.messages["old"]}
        self.note = ""
        self._update_name()
        self.refresh()

    def _name_edited(self, text: str) -> None:
        self.name = text

    def _toggle_more(self) -> None:
        self.more = not self.more
        self.refresh()
        if self.more:        # may not fit 1366 x 768: scroll down so the options and Start show
            bar = self.scroll.verticalScrollBar()
            QTimer.singleShot(0, lambda: bar.setValue(bar.maximum()))

    def _choose_folder(self) -> None:
        folder = QFileDialog.getExistingDirectory(self, "Output folder for sessions", str(self.sessions_root))
        if folder:
            self.sessions_root = Path(folder)
            self.refresh()

    def _choose_template(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Excel template", str(self.template.parent), "Excel (*.xlsx *.xlsm)")
        if path:
            self.template = Path(path)
            self.refresh()

    # ---------------------------------------------------------------- dialogs (replaced in tests)
    def ask_password(self, name: str, wrong: bool) -> str | None:
        text = ("Wrong password, try again.\n\n" if wrong else "") + f"{name} is password protected.\nPassword:"
        pw, ok = QInputDialog.getText(self, "Password", text, QLineEdit.EchoMode.Password)
        return pw if ok else None

    def show_error(self, title: str, text: str) -> None:
        QMessageBox.warning(self, title, text)

    # ---------------------------------------------------------------- start
    def problems(self) -> str | None:
        """Why Start cannot run yet (None = OK)."""
        old, new = self.files["old"], self.files["new"]
        if not old or not new:
            return "Choose both the old and the latest spec."
        for side, label in (("old", "old"), ("new", "latest")):
            if not Path(self.files[side]).exists():
                return  f"The {label} spec was moved or deleted: {Path(self.files[side]).name}"
        if Path(old).resolve() == Path(new).resolve():
            return "The old and the latest spec are the same file."
        for p in (old, new):
            if file_meta(p)["broken"]:
                return f"{Path(p).name} cannot be opened. It may be damaged or not a real PDF."
            if Path(p).suffix.lower() == ".docx" and file_meta(p)["locked"]:
                return f"{Path(p).name} is a password-protected Word file. Save a copy without a password and use that."
        if any(Path(p).suffix.lower() in (".docx", ".doc") for p in (old, new)) and office_app("Word.Application") is False:
            return "Microsoft Word is needed to read .docx / .doc files, but it was not found."
        return None  

