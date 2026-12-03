"""Main page (docs/App_Design.md section 4): hero, A quick start, B continue, recent sessions,
C system check, D this month. The top bar belongs to main.py.

The page only sends signals; main.py decides what happens:
    new_session(list of 1-2 file paths)   open_session(session folder)   view_all()
"""
from __future__ import annotations

import datetime as dt
import math
import os
import re
import sys
import tempfile
from pathlib import Path

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QColor, QPainter, QPen
from PySide6.QtWidgets import (QFileDialog, QFrame, QHBoxLayout, QLabel, QMessageBox, QProgressBar,
                               QPushButton, QScrollArea, QSizePolicy, QVBoxLayout, QWidget)

from cpa.app import theme
from cpa.app.session import ENGINE_VERSION, ROOT, list_sessions
from cpa.app.stats import Stats

TEMPLATE = ROOT / "templates" / "CPA_Template_noAutoCount.xlsx"
OUTPUT = ROOT / "output"
SPEC_TYPES = (".pdf", ".docx", ".doc")
RECENT = 4
BASE_SIZE = (1366, 720)   # page size the layout is made for (1366 x 768 screen minus the top bar)
ZOOM_STEP = 0.05          # bigger windows: everything is scaled up in steps of 5 %
# template header row 1: (shown name, text the cell must contain, lower case)
HEADERS = (("No.", "no."), ("Sheet/Header", "sheet/header"), ("Changes Description", "changes description"),
           ("DOORS ID", "doors id"), ("ID changes", "id changes"), ("Old Spec", "old spec"),
           ("Latest Spec", "latest spec"))

# ------------------------------------------------------------------ checks (no Qt)
def check_template(path) -> str | None:
    """None if the template is usable, else what is wrong."""
    p = Path(path)
    if not p.exists():
        return "not found"
    try:
        import openpyxl
        wb = openpyxl.load_workbook(p, read_only=True)
        try:
            if "CPA_JPN" not in wb.sheetnames:
                return "sheet CPA_JPN missing"
            row = next(wb["CPA_JPN"].iter_rows(max_row=1, values_only=True), ())
        finally:
            wb.close()
    except Exception:
        return "cannot be opened"
    cells = [str(c).lower() for c in row if c is not None]
    missing = [name for name, key in HEADERS if not any(key in c for c in cells)]
    return "missing " + ", ".join(missing) if missing else None

def office_app(prog_id: str) -> bool | None:
    """True/False = Word/Excel installed (registry only, nothing is started); None = not Windows."""
    if sys.platform != "win32":
        return None
    import winreg
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog_id + r"\CLSID"))
        return True
    except OSError:
        return False

def folder_writable(folder) -> bool:
    try:
        Path(folder).mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryFile(dir=folder):
            pass
        return True
    except OSError:
        return False

def _short(text: str, n: int = 36) -> str:
    return text if len(text) <= n else "…" + text[-(n - 1):]

def system_checks(template, output_dir) -> list[tuple[str, str, str]]:
    """(state ok/warn/off, name, detail) for card C."""
    out = []
    problem = check_template(template)
    out.append(("warn" if problem else "ok", "Excel template",
                f"{_short(Path(template).name, 30)} · {problem or 'valid'}"))
    for name, prog, use in (("Microsoft Word", "Word.Application", "for .docx / .doc"),
                            ("Microsoft Excel", "Excel.Application", "for export")):
        found = office_app(prog)
        if found is None:
            out.append(("off", name, "not checked · Windows only"))
        else:
            out.append(("ok" if found else "warn", name, f"{'available' if found else 'not found'} · {use}"))
    ok = folder_writable(output_dir)
    out.append(("ok" if ok else "warn", "Output folder", f"{_short(str(output_dir))} · {'writable' if ok else 'not writable'}"))
    token = "token set · " if "VIO_API_TOKEN" in os.environ else ""      # never read the value
    out.append(("off", "VIO (AI)", f"off · {token}company network only"))
    return out

def check_drop(paths: list[str]) -> str | None:
    """Quick start rules (section 5.1). None = OK, else the message to show."""
    if not paths:
        return None
    if len(paths) > 2:
        return "Drop at most 2 files: the old and the latest spec."
    if any(Path(p).suffix.lower() not in SPEC_TYPES for p in paths):
        return "Only PDF or Word files can be compared."
    if len(paths) == 2 and Path(paths[0]).resolve() == Path(paths[1]).resolve():
        return "The same file was dropped twice."
    return None

def when(ts: float, with_time: bool = False) -> str:
    d = dt.datetime.fromtimestamp(ts)
    days = (dt.date.today() - d.date()).days
    clock = d.strftime(" %H:%M") if with_time else ""
    if days == 0:
        return ("today" if with_time else "Today") + clock
    if days == 1:
        return ("yesterday" if with_time else "Yesterday") + clock
    return d.strftime("%b %d").replace(" 0", " ")

def _num(value, suffix: str = "", digits: int = 1) -> str:
    if value is None:
        return "–"
    return f"{round(value, digits):g}{suffix}"

# ------------------------------------------------------------------ small widgets
def _label(text: str, name: str | None = None, wrap: bool = False) -> QLabel:
    label = QLabel(text)
    if name:
        label.setObjectName(name)
    label.setWordWrap(wrap)
    return label

def _button(text: str, name: str | None = None, height: int = 0) -> QPushButton:
    b = QPushButton(text)
    if name:
        b.setObjectName(name)
    if height:
        b.setMinimumHeight(height)
    b.setCursor(Qt.CursorShape.PointingHandCursor)
    return b

def _card(name: str = "card") -> QFrame:
    f = QFrame()
    f.setObjectName(name)
    return f

def _line() -> QFrame:
    f = QFrame()
    f.setObjectName("line")
    return f

class Spark(QWidget):
    """Small trend line (oldest .. this month); missing months are skipped."""

    def __init__(self, values):
        super().__init__()
        self.values = [v for v in values if v is not None]
        self.setFixedSize(96, 30)

    def paintEvent(self, event) -> None:
        t = theme.colors()
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.scale(self.width() / 96, self.height() / 30)          # drawn at 96 x 30, zoomed with the page
        if len(self.values) < 2:
            p.setPen(QPen(QColor(t["border"]), 2))
            p.drawLine(2, 15, 93, 15)
            return
        hi, lo = max(self.values), min(self.values)
        step = 90 / (len(self.values) - 1)
        pts = [(3 + i * step, 26 - (v - lo) / max(hi - lo, 1e-9) * 22) for i, v in enumerate(self.values)]
        p.setPen(QPen(QColor(t["accent"]), 2))
        for a, b in zip(pts, pts[1:]):
            p.drawLine(int(a[0]), int(a[1]), int(b[0]), int(b[1]))
        p.setBrush(QColor(t["accent"]))
        p.drawEllipse(int(pts[-1][0]) - 3, int(pts[-1][1]) - 3, 6, 6)

class Clickable(QFrame):
    """A recent-session line: click opens the session."""
    clicked = Signal()

    def __init__(self):
        super().__init__()
        self.setCursor(Qt.CursorShape.PointingHandCursor)

    def mouseReleaseEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self.clicked.emit()

class DropZone(QFrame):
    """A. Quick start: drop 1-2 spec files, or click to pick them."""
    files = Signal(list)

    def __init__(self):
        super().__init__()
        self.setObjectName("drop")
        self.setAcceptDrops(True)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setMinimumHeight(150)
        h = QHBoxLayout(self)
        h.setContentsMargins(22, 20, 22, 20)
        h.setSpacing(16)
        self.icon = QLabel("⇣")
        h.addWidget(self.icon)
        col = QVBoxLayout()
        col.setSpacing(2)
        col.addStretch(1)
        col.addWidget(_label("Quick start: drop the old and new spec here", "h2"))
        col.addWidget(_label("PDF or Word · old and latest are recognised from the names or dates "
                             "· opens a new session filled in", "muted", wrap=True))
        self.message = _label("")
        self.message.hide()
        col.addWidget(self.message)
        col.addStretch(1)
        h.addLayout(col, 1)
        self.restyle()

    def restyle(self) -> None:
        t = theme.colors()
        self.icon.setStyleSheet(f"font-size:30px; color:{t['accent']}; font-weight:700;")
        self.message.setStyleSheet(f"color:{t['warn']}; font-weight:600;")

    def _hover(self, on: bool) -> None:
        self.setProperty("hover", "true" if on else "false")
        self.style().unpolish(self)
        self.style().polish(self)

    def show_message(self, text: str | None) -> None:
        self.message.setText(text or "")
        self.message.setVisible(bool(text))

    def take(self, paths: list[str]) -> None:
        problem = check_drop(paths)
        self.show_message(problem)
        if paths and not problem:
            self.files.emit(paths)

    def dragEnterEvent(self, event) -> None:
        if event.mimeData().hasUrls() and all(u.isLocalFile() for u in event.mimeData().urls()):
            event.acceptProposedAction()
            self._hover(True)

    def dragLeaveEvent(self, event) -> None:
        self._hover(False)

    def dropEvent(self, event) -> None:
        self._hover(False)
        self.take([u.toLocalFile() for u in event.mimeData().urls()])
        event.acceptProposedAction()

    def mouseReleaseEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            paths, _ = QFileDialog.getOpenFileNames(self, "Choose the old and latest spec", "",
                                                    "Specs (*.pdf *.docx *.doc)")
            self.take(paths)

# ------------------------------------------------------------------ zoom (big screens)
def _scale_css(css: str, z: float) -> str:
    """Multiply every "<number>px" in a style sheet by z (rounded down, so chips stay round)."""
    return re.sub(r"(\d+(?:\.\d+)?)px", lambda m: f"{max(1, int(float(m[1]) * z))}px", css)

def _zoom_layout(lay, z: float) -> None:
    m = lay.contentsMargins()
    lay.setContentsMargins(*(round(x * z) for x in (m.left(), m.top(), m.right(), m.bottom())))
    if lay.spacing() > 0:
        lay.setSpacing(round(lay.spacing() * z))
    for i in range(lay.count()):
        item = lay.itemAt(i)
        if item.layout():
            _zoom_layout(item.layout(), z)
        elif item.spacerItem():                              # addSpacing / addStretch
            sp = item.spacerItem()
            hint = sp.sizeHint()
            sp.changeSize(round(hint.width() * z), round(hint.height() * z),
                          sp.sizePolicy().horizontalPolicy(), sp.sizePolicy().verticalPolicy())

def zoom_widgets(root: QWidget, z: float) -> None:
    """Scale a freshly built widget tree by z: own style sheets, fixed sizes, margins, spacing."""
    big = 16777215                                           # Qt's "no maximum"
    for w in [root] + root.findChildren(QWidget):
        if w.styleSheet():
            w.setStyleSheet(_scale_css(w.styleSheet(), z))
            if isinstance(w, QLabel) and "border-radius" in w.styleSheet():    # chips: keep them round
                w.ensurePolished()
                half = w.sizeHint().height() // 2
                w.setStyleSheet(re.sub(r"border-radius:\s*(\d+)px",
                                       lambda m: f"border-radius:{min(int(m[1]), half)}px", w.styleSheet()))
        mn, mx = w.minimumSize(), w.maximumSize()
        if mn.width() or mn.height():
            w.setMinimumSize(round(mn.width() * z), round(mn.height() * z))
        if mx.width() < big or mx.height() < big:
            w.setMaximumSize(min(big, round(mx.width() * z)), min(big, round(mx.height() * z)))
        if w.layout():
            _zoom_layout(w.layout(), z)

# ------------------------------------------------------------------ page
class HomePage(QWidget):
    new_session = Signal(list)       # 1-2 spec paths
    open_session = Signal(object)    # session folder (Path)
    view_all = Signal()

    def __init__(self, sessions_root=None, stats_path=None, template=None, output_dir=None):
        super().__init__()
        self.setObjectName("page")
        self.sessions_root = Path(sessions_root or OUTPUT / "sessions")
        self.stats_path = stats_path
        self.template = Path(template or TEMPLATE)
        self.output_dir = Path(output_dir or OUTPUT)
        self.zoom = 1.0
        self.zoom_timer = QTimer(self, singleShot=True, interval=150)   # wait until resizing stops
        self.zoom_timer.timeout.connect(self.rezoom)
        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(self.scroll)
        self.refresh()

    def refresh(self) -> None:
        """Reload sessions, checks and numbers (also after a theme change or a new zoom)."""
        self.zoom = self.fit_zoom()
        self.setStyleSheet("" if self.zoom == 1 else _scale_css(theme.stylesheet(theme.colors()), self.zoom))
        old = self.scroll.takeWidget()
        if old:
            old.deleteLater()
        self.drop = DropZone()
        self.drop.files.connect(self.new_session)
        body = QWidget()
        body.setObjectName("page")
        v = QVBoxLayout(body)
        v.setContentsMargins(40, 26, 40, 24)
        v.setSpacing(18)
        sessions = list_sessions(self.sessions_root)
        top = QHBoxLayout()
        top.setSpacing(22)
        top.addLayout(self._left(sessions), 3)
        right = QVBoxLayout()
        right.setSpacing(14)
        right.addWidget(self._recent(sessions))
        right.addWidget(self._system())
        right.addStretch(1)
        top.addLayout(right, 2)
        v.addLayout(top, 0 if self.zoom == 1 else 1)        # zoomed: spare height goes to the drop zone
        v.addSpacing(6)
        v.addLayout(self._month())
        if self.zoom == 1:
            v.addStretch(1)
        if self.zoom != 1:
            zoom_widgets(body, self.zoom)
        self.scroll.setWidget(body)

    def fit_zoom(self) -> float:
        """1.0 up to the base size; bigger windows zoom so the page looks the same, only larger."""
        z = min(self.width() / BASE_SIZE[0], self.height() / BASE_SIZE[1])
        return max(1.0, math.floor(z / ZOOM_STEP) * ZOOM_STEP)

    def rezoom(self) -> None:
        if self.fit_zoom() != self.zoom:
            self.refresh()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self.zoom_timer.start()

    retheme = refresh

    # ---------------------------------------------------------------- hero, A, B
    def _left(self, sessions) -> QVBoxLayout:
        left = QVBoxLayout()
        left.setSpacing(14)
        left.addWidget(_label("CPA (Change point analysis) Automation Tool", "eyebrow"))
        left.addWidget(_label("Compare spec revisions and build the CPA sheet automatically", "h1"))
        left.addWidget(_label("Detect changes between an old and a new spec, review every change, then export "
                              "to the company CPA Excel template with screenshots.", "muted", wrap=True))
        row = QHBoxLayout()
        new = _button("＋  New session", "primary", 40)
        new.clicked.connect(lambda: self.new_session.emit([]))
        row.addWidget(new)
        opn = _button("Open session…", None, 40)
        opn.clicked.connect(self._pick_session)
        row.addWidget(opn)
        row.addStretch(1)
        left.addLayout(row)
        left.addWidget(self.drop, 1)
        left.addWidget(self._continue(sessions))
        return left

    def _continue(self, sessions) -> QFrame:
        card = _card()
        h = QHBoxLayout(card)
        h.setContentsMargins(20, 16, 20, 16)
        h.setSpacing(16)
        col = QVBoxLayout()
        col.setSpacing(4)
        col.addWidget(_label("CONTINUE WHERE YOU LEFT OFF", "eyebrow"))
        s = next((s for s in sessions if s["pending"] or s["followup"]), None)
        if s is None:
            col.addWidget(_label("Nothing to continue", "h2"))
            col.addWidget(_label("Unfinished sessions appear here. Start with a new session or drop two specs above.",
                                 "muted", wrap=True))
            h.addLayout(col, 1)
            return card
        title = QHBoxLayout()
        title.addWidget(_label(s["name"] or "Untitled session", "h2"))
        if s["pending"]:
            title.addWidget(theme.chip(f"{s['pending']} pending", "warn", "warn_soft"))
        if s["followup"]:
            title.addWidget(theme.chip(f"{s['followup']} follow-up", "warn", "warn_soft"))
        title.addStretch(1)
        col.addLayout(title)
        parts = [f"{s['old_name']} → {s['new_name']}", f"{s['mode'] or 'Auto'} mode",
                 f"last edited {when(s['updated'], with_time=True)}"]
        if s["current"] is not None:
            parts.append(f"at change #{s['current']}")
        col.addWidget(_label("  ·  ".join(parts), "muted"))
        bar = QProgressBar()
        bar.setTextVisible(False)
        bar.setFixedHeight(6)
        bar.setRange(0, max(s["total"], 1))
        bar.setValue(s["reviewed"])
        col.addWidget(bar)
        h.addLayout(col, 1)
        resume = _button("Resume  →", "primary", 40)
        resume.clicked.connect(lambda: self.open_session.emit(s["folder"]))
        h.addWidget(resume)
        return card

    def _pick_session(self) -> None:
        folder = QFileDialog.getExistingDirectory(self, "Open session", str(self.sessions_root))
        if not folder:
            return
        if not (Path(folder) / "session.json").exists():
            QMessageBox.warning(self, "Open session", "This folder is not a CPA session (no session.json).")
            return
        self.open_session.emit(Path(folder))

    # ---------------------------------------------------------------- recent sessions, C
    def _recent(self, sessions) -> QFrame:
        card = _card()
        v = QVBoxLayout(card)
        v.setContentsMargins(18, 14, 18, 14)
        v.setSpacing(8)
        hdr = QHBoxLayout()
        hdr.addWidget(_label("Recent sessions", "h2"))
        hdr.addStretch(1)
        all_btn = _button("View all", "ghost")
        all_btn.clicked.connect(self.view_all)
        all_btn.setEnabled(bool(sessions))
        hdr.addWidget(all_btn)
        v.addLayout(hdr)
        if not sessions:
            v.addWidget(_label("No sessions yet.", "muted"))
        for s in sessions[:RECENT]:
            item = Clickable()
            h = QHBoxLayout(item)
            h.setContentsMargins(0, 0, 0, 0)
            col = QVBoxLayout()
            col.setSpacing(1)
            col.addWidget(_label(s["name"] or "Untitled session"))
            col.addWidget(_label(f"{s['old_name']} · {s['new_name']} · {when(s['updated'])}", "muted"))
            h.addLayout(col, 1)
            if not s["total"]:
                h.addWidget(theme.chip("Not compared", "pend", "pend_soft"))
            elif not (s["pending"] or s["followup"]):
                h.addWidget(theme.chip("Done", "ok", "ok_soft"))
            else:
                h.addWidget(theme.chip(f"{s['reviewed']}/{s['total']}", "warn", "warn_soft"))
            item.clicked.connect(lambda f=s["folder"]: self.open_session.emit(f))
            v.addWidget(item)
            v.addWidget(_line())
        return card

    def _system(self) -> QFrame:
        t = theme.colors()
        card = _card()
        v = QVBoxLayout(card)
        v.setContentsMargins(18, 14, 18, 14)
        v.setSpacing(9)
        hdr = QHBoxLayout()
        hdr.addWidget(_label("System check", "h2"))
        hdr.addStretch(1)
        again = _button("Re-check", "ghost")
        again.clicked.connect(self.refresh)
        hdr.addWidget(again)
        v.addLayout(hdr)
        colors = {"ok": t["ok"], "warn": t["warn"], "off": t["muted"]}
        for state, name, detail in system_checks(self.template, self.output_dir):
            row = QHBoxLayout()
            row.setSpacing(10)
            dot = QLabel("○" if state == "off" else "●")
            dot.setStyleSheet(f"color:{colors[state]}; font-size:13px;")
            row.addWidget(dot)
            row.addWidget(_label(name))
            row.addStretch(1)
            row.addWidget(_label(detail, "muted"))
            v.addLayout(row)
        return card

    # ---------------------------------------------------------------- D
    def _month(self) -> QVBoxLayout:
        try:
            db = Stats(self.stats_path)
            m = db.month_summary()
            db.close()
        except Exception:
            m = None
        v = QVBoxLayout()
        v.setSpacing(10)
        hdr = QHBoxLayout()
        hdr.addWidget(_label("THIS MONTH", "eyebrow"))
        hdr.addStretch(1)
        hdr.addWidget(_label(f"engine v{ENGINE_VERSION} · review-based · recorded locally, no document text", "muted"))
        v.addLayout(hdr)
        row = QHBoxLayout()
        row.setSpacing(14)
        if m is None:
            m = dict(sessions=None, sessions_done=None, changes_reviewed=None, approval_rate=None,
                     avg_review_minutes=None, trend={})
        trend = m.get("trend", {})
        n, done = m["sessions"], m["sessions_done"]
        per = round(m["changes_reviewed"] / n) if n and m["changes_reviewed"] is not None else None
        row.addWidget(self._kpi("Sessions", _num(n), f"{done} done · {n - done} in progress" if n else "none yet",
                                trend.get("sessions", [])))
        row.addWidget(self._kpi("Changes reviewed", _num(m["changes_reviewed"]),
                                f"≈ {per} per session" if per is not None else "approved + rejected",
                                trend.get("changes_reviewed", [])))
        row.addWidget(self._kpi("Approval rate", _num(m["approval_rate"], "%", 0), "approved ÷ reviewed auto rows",
                                trend.get("approval_rate", [])))
        row.addWidget(self._kpi("Avg review time", _num(m["avg_review_minutes"], " min"), "per session",
                                trend.get("avg_review_minutes", [])))
        v.addLayout(row)
        return v

    def _kpi(self, title: str, value: str, sub: str, spark) -> QFrame:
        card = _card()
        card.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        v = QVBoxLayout(card)
        v.setContentsMargins(16, 12, 16, 12)
        v.setSpacing(2)
        v.addWidget(_label(title, "eyebrow"))
        row = QHBoxLayout()
        big = _label(value)
        big.setStyleSheet("font-size:24px; font-weight:700;")
        row.addWidget(big)
        row.addStretch(1)
        row.addWidget(Spark(spark))
        v.addLayout(row)
        v.addWidget(_label(sub, "muted"))
        return card
