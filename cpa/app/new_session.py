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
        return (a, b, "version numbers") if _padded(va[1]) < _padded(vb[1]) else (b, a, "version numbers")
    na, nb = Path(a).stem, Path(b).stem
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

OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"           # old Office container (.doc, locked .docx)
ENCRYPTED_DOCX = "EncryptedPackage".encode("utf-16-le")       # stream name inside a locked .docx

def doc_encrypted(path) -> bool | None:
    """True/False = .doc file is / is not password protected; None = cannot tell (e.g. RTF saved as .doc).
    Reads the Word header (FIB) of the "WordDocument" stream inside the Office container."""
    data = Path(path).read_bytes()
    if data[:8] != OLE_MAGIC:
        return None
    u32 = lambda b, i: int.from_bytes(b[i:i + 4], "little")
    size = 1 << int.from_bytes(data[0x1E:0x20], "little")
    sector = lambda n: data[(n + 1) * size:(n + 2) * size]
    difat = [u32(data, 0x4C + 4 * i) for i in range(109)]
    nxt, guard = u32(data, 0x44), 0
    while nxt < 0xFFFFFFFA and guard < 10000:                     # more FAT sectors (big files)
        s = sector(nxt)
        difat += [u32(s, 4 * i) for i in range(size // 4 - 1)]
        nxt, guard = u32(s, size - 4), guard + 1
    fat = [u32(sector(f), 4 * i) for f in difat if f < 0xFFFFFFFA for i in range(size // 4)]
    d, entries, guard = u32(data, 0x30), b"", 0
    while d < 0xFFFFFFFA and d < len(fat) and guard < 10000:      # directory sectors
        entries, d, guard = entries + sector(d), fat[d], guard + 1
    for i in range(0, len(entries), 128):
        e = entries[i:i + 128]
        name = e[:max(int.from_bytes(e[64:66], "little") - 2, 0)].decode("utf-16-le", "ignore")
        if name == "WordDocument":
            start = u32(e, 116)
            if u32(e, 120) >= u32(data, 0x38):                     # normal stream
                fib = sector(start)
            else:                                                  # small: inside the root's mini stream
                offset = start * (1 << int.from_bytes(data[0x20:0x22], "little"))
                n = u32(entries, 116)                              # entry 0 = root
                for _ in range(offset // size):
                    n = fat[n]
                fib = sector(n)[offset % size:]
            if fib[:2] != b"\xec\xa5":                            # Word header mark
                return None
            return bool(int.from_bytes(fib[0x0A:0x0C], "little") & 0x0100)   # fEncrypted
    return None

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
        except zipfile.BadZipFile:            # a locked .docx is an encrypted package, not a zip file
            data = p.read_bytes()
            meta["locked" if data[:8] == OLE_MAGIC and ENCRYPTED_DOCX in data else "broken"] = True
    else:
        meta["kind"] = "Word 97-2003"
        try:
            meta["locked"] = bool(doc_encrypted(p))
        except (IndexError, ValueError):      # unusual layout: Word will say if it needs a password
            pass
    if meta["locked"] and convert.get_password(p) and suffix != ".pdf":
        meta["password_given"] = True         # Word files: checked only when Word opens them
    return meta

def meta_text(meta: dict) -> str:
    parts = [f"{meta['pages']} page{'s' if meta['pages'] != 1 else ''}"] if meta["pages"] else []
    parts.append(meta["kind"])
    if meta["broken"]:
        parts.append(f"cannot be opened (damaged or not a real {meta['kind'].split()[0]} file)")
    else:
        parts.append(("password given 🔒" if meta.get("password_given") else "password protected 🔒")
                     if meta["locked"] else _short(meta["folder"], 44))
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
                message = message or "This file was moved or deleted – choose it again."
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

    def _hover(self, on: bool) -> None:
        self.setProperty("hover", "true" if on else "false")
        self.style().unpolish(self)
        self.style().polish(self)

    def dragEnterEvent(self, event) -> None:
        if event.mimeData().hasUrls() and all(u.isLocalFile() for u in event.mimeData().urls()):
            event.acceptProposedAction()
            self._hover(True)

    def dragLeaveEvent(self, event) -> None:
        self._hover(False)

    def dropEvent(self, event) -> None:
        self._hover(False)
        paths = [u.toLocalFile() for u in event.mimeData().urls()]
        event.acceptProposedAction()
        self.dropped.emit(paths[0] if len(paths) == 1 else "")     # "" = more than one file

# ------------------------------------------------------------------ page
class NewSessionPage(QWidget):
    back = Signal()
    session_ready = Signal(object)    # session folder (Path)

    def __init__(self, sessions_root=None, stats_path=None, template=None):
        super().__init__()
        self.setObjectName("page")
        self.sessions_root = Path(sessions_root or OUTPUT / "sessions")
        self.stats_path = stats_path
        self.template = Path(template or TEMPLATE)
        self.zoom = 1.0
        self.zoom_timer = QTimer(self, singleShot=True, interval=150)
        self.zoom_timer.timeout.connect(self.rezoom)
        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(self.scroll)
        self.reset()

    # ---------------------------------------------------------------- state
    def reset(self) -> None:
        """Empty form (also after a session was started)."""
        self.files = {"old": None, "new": None}
        self.messages = {"old": "", "new": ""}
        self.name = ""
        self.auto_name = ""
        self.note = ""                  # how old / latest were guessed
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
            self.note = f"Old and latest were recognised from the {how}. Check them – Swap if they are the wrong way round."
        elif paths:
            self.files["old"] = paths[0]
        self._update_name()
        self.refresh()

    def _update_name(self) -> None:
        """Fill the name from the files, unless the user typed their own."""
        if self.files["old"] and self.files["new"] and self.name in ("", self.auto_name):
            self.auto_name = self.name = session_name(self.files["old"], self.files["new"])

    def _set_file(self, side: str, path: str) -> None:
        if not path:
            self.messages[side] = "Drop one file here (two files can be dropped on the main page)."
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
        self.files = {"old": self.files["new"], "new": self.files["old"]}
        self.messages = {"old": self.messages["new"], "new": self.messages["old"]}
        self.note = ""
        self._update_name()
        self.refresh()

    def _name_edited(self, text: str) -> None:
        self.name = text

    def _toggle_more(self) -> None:
        self.more = not self.more
        self.refresh()
        if self.more:            # may not fit 1366 x 768: scroll down so the options and Start show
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
                return f"The {label} spec was moved or deleted: {Path(self.files[side]).name}"
        if Path(old).resolve() == Path(new).resolve():
            return "The old and the latest spec are the same file."
        for p in (old, new):
            if file_meta(p)["broken"]:
                return f"{Path(p).name} cannot be opened. It may be damaged or not a real {file_meta(p)['kind']} file."
        if any(Path(p).suffix.lower() in (".docx", ".doc") for p in (old, new)) and office_app("Word.Application") is False:
            return "Microsoft Word is needed to read .docx / .doc files, but it was not found."
        return None

    def _passwords(self) -> bool:
        """Ask for each locked file (wrong PDF password asks again; never saved). False = cancelled.
        Word passwords can only be checked by Word: a wrong one comes back through _failed()."""
        for p in (self.files["old"], self.files["new"]):
            meta = file_meta(p)
            if not meta["locked"] or meta.get("password_given"):
                continue
            if meta["kind"] != "PDF":
                pw = self.ask_password(Path(p).name, False)
                if pw is None:
                    return False
                convert.set_password(p, pw)
                continue
            wrong = False
            while True:
                pw = self.ask_password(Path(p).name, wrong)
                if pw is None:
                    return False
                if convert.try_password(p, pw):
                    break
                wrong = True
        return True

    def start(self) -> None:
        if self.running:
            return
        problem = self.problems()
        if problem:
            self.show_error("Cannot start", problem)
            return
        if not self._passwords():
            return
        name = self.name.strip() or session_name(self.files["old"], self.files["new"])
        self.session = Session.create(name, "Auto", self.files["old"], self.files["new"], self.sessions_root)
        self.session.data["template"] = str(self.template)
        self.session.save()
        self.running, self.step, self.progress_text = True, 0, "Starting…"
        self.started = time.time()
        self.refresh()
        worker.start(self, worker.run_compare, self.files["old"], self.files["new"], str(self.session.folder),
                     on_done=self._done, on_failed=self._failed, on_progress=self._progress)

    def _progress(self, text: str) -> None:
        self.progress_text = text
        self.step = next((i + 1 for i, s in enumerate(STEPS) if text.startswith(s)), self.step)
        if self.running:
            self.progress_label.setText(text)
            self.progress_bar.setValue(self.step)

    def _done(self, result) -> None:
        session = self.session
        session.set_result(result, engine_block())
        try:                                         # statistics must never block the work
            db = Stats(self.stats_path)
            db.record_run(session, time.time() - self.started, len(result.old.pages), len(result.new.pages))
            db.sync_session(session)
            db.close()
        except Exception:
            pass
        self.reset()
        self.session_ready.emit(session.folder)

    def _failed(self, error: str) -> None:
        shutil.rmtree(self.session.folder, ignore_errors=True)    # nothing to resume
        self.session, self.running = None, False
        self.refresh()
        if error.startswith("WordPasswordError:") and "Word file: " in error:
            path = error.split("Word file: ", 1)[1].strip()
            pw = self.ask_password(Path(path).name, convert.get_password(path) is not None)
            if pw is not None:                      # try again with the new password
                convert.set_password(path, pw)
                self.start()
            return
        self.show_error("Comparison failed", error)

    # ---------------------------------------------------------------- build
    def refresh(self) -> None:
        """Rebuild the page from the current state (also after a theme change or a new zoom)."""
        self.zoom = self.fit_zoom()
        self.setStyleSheet("" if self.zoom == 1 else _scale_css(theme.stylesheet(theme.colors()), self.zoom))
        old = self.scroll.takeWidget()
        if old:
            old.deleteLater()
        body = QWidget()
        body.setObjectName("page")
        outer = QVBoxLayout(body)
        outer.setContentsMargins(0, 30, 0, 30)
        row = QHBoxLayout()
        row.addStretch(1)
        row.addWidget(self._card())
        row.addStretch(1)
        outer.addLayout(row)
        outer.addStretch(1)
        if self.zoom != 1:
            zoom_widgets(body, self.zoom)
        self.scroll.setWidget(body)

    retheme = refresh

    def _card(self) -> QFrame:
        card = _card()
        card.setFixedWidth(CARD_WIDTH)
        f = QVBoxLayout(card)
        f.setContentsMargins(30, 26, 30, 26)
        f.setSpacing(14)
        idle = not self.running
        back = _button("←  Back", "ghost")
        back.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)
        back.clicked.connect(self.back)
        back.setEnabled(idle)
        f.addWidget(back)
        f.addWidget(_label("New session", "h1"))
        f.addWidget(_label("Session name", "eyebrow"))
        name = QLineEdit(self.name)
        name.setPlaceholderText("Filled in from the file names")
        name.textEdited.connect(self._name_edited)
        name.setEnabled(idle)
        f.addWidget(name)
        for side, title in (("old", "OLD SPEC"), ("new", "LATEST SPEC")):
            box = FileBox(title, self.files[side], self.messages[side])
            box.dropped.connect(lambda p, s=side: self._set_file(s, p))
            box.choose.connect(lambda s=side: self._choose(s))
            box.setEnabled(idle)
            f.addWidget(box)
            if side == "old":
                sw = QHBoxLayout()
                sw.addStretch(1)
                swap = _button("⇅  Swap old / latest")
                swap.clicked.connect(self.swap)
                swap.setEnabled(idle and any(self.files.values()))
                sw.addWidget(swap)
                sw.addStretch(1)
                f.addLayout(sw)
        if self.note:
            note = _label(self.note, wrap=True)
            note.setStyleSheet(f"color:{theme.colors()['accent']}; font-weight:600;")
            f.addWidget(note)
        else:
            f.addWidget(_label("Tip: drag files from Explorer onto the boxes. Word files are converted with "
                               "Microsoft Word.", "muted", wrap=True))
        f.addWidget(_label("MODE", "eyebrow"))
        seg = QHBoxLayout()
        seg.setSpacing(0)
        auto = _button("Auto  ·  the tool finds changes", "segment")
        auto.setCheckable(True)
        auto.setChecked(True)
        auto.setStyleSheet("font-weight:600; border-top-left-radius:7px; border-bottom-left-radius:7px;")  # sized for bold text
        adv = _button("Advanced  ·  you mark changes   (V1.2)", "segment")
        adv.setEnabled(False)
        adv.setToolTip("Advanced mode comes in V1.2")
        adv.setStyleSheet("border-top-right-radius:7px; border-bottom-right-radius:7px;")
        seg.addWidget(auto)
        seg.addWidget(adv)
        seg.addStretch(1)
        f.addLayout(seg)
        more = _button(("▾" if self.more else "▸") + "  More options (output folder, template)", "ghost")
        more.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)
        more.setStyleSheet("padding-left:0px;")
        more.clicked.connect(self._toggle_more)
        f.addWidget(more)
        if self.more:
            f.addLayout(self._options(idle))
        f.addSpacing(6)
        f.addLayout(self._start_row())
        return card

    def _options(self, idle: bool) -> QGridLayout:
        g = QGridLayout()
        g.setHorizontalSpacing(12)
        g.setVerticalSpacing(8)
        problem = check_template(self.template)
        rows = (("Output folder", _short(str(self.sessions_root), 52), self._choose_folder),
                ("Excel template", f"{_short(self.template.name, 40)} · {problem or 'valid'}", self._choose_template))
        for i, (title, value, fn) in enumerate(rows):
            g.addWidget(_label(title, "muted"), i, 0)
            g.addWidget(_label(value), i, 1)
            b = _button("Change…")
            b.clicked.connect(fn)
            b.setEnabled(idle)
            g.addWidget(b, i, 2)
        g.setColumnStretch(1, 1)
        return g

    def _start_row(self) -> QHBoxLayout:
        row = QHBoxLayout()
        row.setSpacing(14)
        if self.running:
            col = QVBoxLayout()
            col.setSpacing(6)
            self.progress_label = _label(self.progress_text, "muted")
            col.addWidget(self.progress_label)
            self.progress_bar = QProgressBar()
            self.progress_bar.setTextVisible(False)
            self.progress_bar.setFixedHeight(6)
            self.progress_bar.setRange(0, len(STEPS))
            self.progress_bar.setValue(self.step)
            col.addWidget(self.progress_bar)
            row.addLayout(col, 1)
        else:
            row.addStretch(1)
        go = _button("Comparing…" if self.running else "Start comparison  →", "primary", 42)
        go.setEnabled(not self.running and bool(self.files["old"] and self.files["new"]))
        go.clicked.connect(self.start)
        row.addWidget(go)
        return row

    # ---------------------------------------------------------------- zoom (same as the main page)
    def fit_zoom(self) -> float:
        z = min(self.width() / BASE_SIZE[0], self.height() / BASE_SIZE[1])
        return max(1.0, int(z / ZOOM_STEP) * ZOOM_STEP)

    def rezoom(self) -> None:
        if self.fit_zoom() != self.zoom:
            self.refresh()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self.zoom_timer.start()
