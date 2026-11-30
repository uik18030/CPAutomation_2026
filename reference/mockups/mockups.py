"""Static mockups of the V1.0 screens (Main, New session, Review), light and dark.

LAYOUT REFERENCE for building the real pages (cpa/app/home.py, new_session.py, review.py):
the approved pictures in docs/mockups/ were drawn by this script (1366 x 768).
Sample data only. Run (needs a compared spec in <scratch>/spec/xl/changes.txt + shots/):
    python reference/mockups/mockups.py <scratch folder>
"""
import os, re, sys
os.environ["QT_QPA_PLATFORM"] = "offscreen"
from pathlib import Path
from PySide6.QtCore import Qt, QSize
from PySide6.QtGui import QPixmap, QFont, QPainter, QColor
from PySide6.QtWidgets import (QApplication, QWidget, QLabel, QPushButton, QHBoxLayout, QVBoxLayout,
    QFrame, QLineEdit, QComboBox, QListWidget, QListWidgetItem, QPlainTextEdit, QScrollArea, QGridLayout,
    QButtonGroup, QSizePolicy, QAbstractItemView, QToolButton)

S = Path(sys.argv[1]); CH = S / "spec/xl/changes.txt"; SHOTS = S / "spec/xl/shots"; OUT = S / "mock"

THEMES = {
 "light": dict(bg="#F4F6F9", surface="#FFFFFF", raised="#F9FAFC", border="#E2E7EE", text="#1A2230", muted="#5E6A7A",
               accent="#1F4E8C", accent2="#2B62AD", accentSoft="#E6EEF9", sel="#DCE7F7",
               ok="#1E8A57", okSoft="#E3F4EB", bad="#C2362B", badSoft="#FBE7E5", warn="#B7791F", warnSoft="#FBF1DE",
               pend="#6B7686", pendSoft="#ECEFF3", shadow="#DDE3EA"),
 "dark":  dict(bg="#11151B", surface="#1A2028", raised="#202733", border="#2C3542", text="#E7EBF1", muted="#9AA6B6",
               accent="#6C9CF0", accent2="#86AEF4", accentSoft="#1E2D46", sel="#26385A",
               ok="#4CC38A", okSoft="#173527", bad="#F0766B", badSoft="#3D1E1C", warn="#E3AE52", warnSoft="#3A2E17",
               pend="#9AA6B6", pendSoft="#262E3A", shadow="#0B0E12"),
}

def qss(t):
    return f"""
* {{ font-family: "Inter", "IPAGothic"; font-size: 13px; color: {t['text']}; }}
QWidget#root {{ background: {t['bg']}; }}
QFrame#topbar {{ background: {t['surface']}; border-bottom: 1px solid {t['border']}; }}
QFrame#card {{ background: {t['surface']}; border: 1px solid {t['border']}; border-radius: 10px; }}
QFrame#soft {{ background: {t['raised']}; border: 1px solid {t['border']}; border-radius: 10px; }}
QLabel#h1 {{ font-size: 26px; font-weight: 700; }}
QLabel#h2 {{ font-size: 16px; font-weight: 650; }}
QLabel#muted {{ color: {t['muted']}; }}
QLabel#eyebrow {{ color: {t['muted']}; font-size: 11px; font-weight: 600; letter-spacing: 1px; }}
QLabel#brand {{ font-size: 15px; font-weight: 700; color: {t['accent']}; }}
QPushButton {{ background: {t['surface']}; border: 1px solid {t['border']}; border-radius: 7px; padding: 7px 14px; }}
QPushButton:hover {{ border-color: {t['accent']}; }}
QPushButton#primary {{ background: {t['accent']}; color: white; border: none; font-weight: 600; padding: 9px 18px; }}
QPushButton#ghost {{ background: transparent; border: none; color: {t['muted']}; padding: 6px 10px; }}
QPushButton#approve {{ background: {t['ok']}; color: white; border: none; font-weight: 600; padding: 9px 20px; }}
QPushButton#reject {{ background: {t['surface']}; color: {t['bad']}; border: 1px solid {t['bad']}; font-weight: 600; padding: 8px 16px; }}
QPushButton#follow {{ background: {t['surface']}; color: {t['warn']}; border: 1px solid {t['warn']}; font-weight: 600; padding: 8px 16px; }}
QPushButton#seg {{ border-radius: 0; padding: 9px 18px; }}
QPushButton#segOn {{ border-radius: 0; padding: 9px 18px; background: {t['accentSoft']}; border: 1px solid {t['accent']}; color: {t['accent']}; font-weight: 600; }}
QComboBox {{ padding-right: 22px; }}
QComboBox::drop-down {{ border: none; width: 20px; }}
QLineEdit, QComboBox, QPlainTextEdit {{ background: {t['surface']}; border: 1px solid {t['border']}; border-radius: 7px; padding: 6px 9px; }}
QListWidget {{ background: {t['surface']}; border: 1px solid {t['border']}; border-radius: 10px; outline: none; }}
QListWidget::item {{ border-bottom: 1px solid {t['border']}; }}
QListWidget::item:selected {{ background: {t['sel']}; }}
QFrame#drop {{ background: {t['raised']}; border: 1.5px dashed {t['border']}; border-radius: 10px; }}
QFrame#batch {{ background: {t['accent']}; border-radius: 10px; }}
QFrame#batch QLabel, QFrame#batch QPushButton {{ color: white; }}
QFrame#batch QPushButton {{ background: transparent; border: 1px solid rgba(255,255,255,0.45); padding: 4px 7px; font-size: 12px; }}
QFrame#pic {{ background: {t['surface']}; border: 1px solid {t['border']}; border-radius: 10px; }}
QScrollArea {{ border: none; background: transparent; }}
"""

def chip(text, fg, bg):
    l = QLabel(text); l.setStyleSheet(f"color:{fg}; background:{bg}; border-radius:9px; padding:2px 9px; font-size:11px; font-weight:600;")
    l.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed); return l

def card(name="card"):
    f = QFrame(); f.setObjectName(name); return f

def lbl(text, name=None, wrap=False):
    l = QLabel(text)
    if name: l.setObjectName(name)
    l.setWordWrap(wrap); return l

def btn(text, name=None):
    b = QPushButton(text)
    if name: b.setObjectName(name)
    return b

def topbar(t, right_widgets, left_text="CPA Tool"):
    bar = card("topbar"); h = QHBoxLayout(bar); h.setContentsMargins(20, 10, 20, 10)
    logo = QLabel("◧"); logo.setStyleSheet(f"color:{t['accent']}; font-size:20px;")
    h.addWidget(logo); h.addWidget(lbl(left_text, "brand")); h.addStretch(1)
    for w in right_widgets: h.addWidget(w)
    return bar

def theme_btn(name): return btn("☾  Dark" if name == "light" else "☀  Light", "ghost")

# ---------------------------------------------------------------- data from the dummy spec run
def changes():
    out = []
    for e in re.split(r"\n(?=\[\d+\] )", CH.read_text(encoding="utf-8"))[1:]:
        m = re.match(r"\[(\d+)\] (\w+) \| ([^|]+?) \| old p([\d,]+) → new p([\d,]+)", e)
        det = [l.strip()[2:] for l in e.splitlines() if l.strip().startswith("- ")]
        out.append(dict(no=int(m[1]), kind=m[2], head=m[3].strip(), op=m[4], np=m[5], det=det))
    return out
STATUS = {1: "Approved", 2: "Approved", 3: "Approved", 4: "Approved", 5: "Approved", 6: "Approved", 7: "Approved",
          8: "Approved", 9: "Follow-up", 10: "Approved", 11: "Rejected"}

def status_chip(t, s):
    m = {"Approved": ("ok", "okSoft"), "Rejected": ("bad", "badSoft"), "Follow-up": ("warn", "warnSoft"), "Pending": ("pend", "pendSoft")}[s]
    return chip(s, t[m[0]], t[m[1]])

def kind_chip(t, k):
    return chip(k, t["accent"], t["accentSoft"])

# ---------------------------------------------------------------- screens
def kpi(t, value, label, sub=None, spark=None):
    f = card(); v = QVBoxLayout(f); v.setContentsMargins(16, 12, 16, 12); v.setSpacing(2)
    v.addWidget(lbl(label, "eyebrow"))
    row = QHBoxLayout(); x = lbl(value); x.setStyleSheet("font-size:24px; font-weight:700;"); row.addWidget(x); row.addStretch(1)
    if spark:
        sp = QLabel(); pm = QPixmap(96, 30); pm.fill(Qt.GlobalColor.transparent); p = QPainter(pm)
        p.setRenderHint(QPainter.RenderHint.Antialiasing); pen = p.pen(); pen.setColor(QColor(t["accent"])); pen.setWidth(2); p.setPen(pen)
        mx, mn = max(spark), min(spark); pts = [(int(i * 95 / (len(spark) - 1)), int(26 - (val - mn) / max(mx - mn, 1e-9) * 22)) for i, val in enumerate(spark)]
        for a, b in zip(pts, pts[1:]): p.drawLine(a[0], a[1], b[0], b[1])
        p.setBrush(QColor(t["accent"])); p.drawEllipse(pts[-1][0] - 3, pts[-1][1] - 3, 6, 6); p.end(); sp.setPixmap(pm); row.addWidget(sp)
    v.addLayout(row)
    if sub: v.addWidget(lbl(sub, "muted"))
    return f

def check_row(t, state, text, detail):
    r = QHBoxLayout(); r.setSpacing(10)
    col = {"ok": t["ok"], "warn": t["warn"], "off": t["muted"]}[state]
    dot = QLabel("●" if state != "off" else "○"); dot.setStyleSheet(f"color:{col}; font-size:13px;"); r.addWidget(dot)
    r.addWidget(lbl(text)); r.addStretch(1); d = lbl(detail, "muted"); r.addWidget(d)
    return r

def main_page(t, name):
    root = QWidget(); root.setObjectName("root"); v = QVBoxLayout(root); v.setContentsMargins(0, 0, 0, 0); v.setSpacing(0)
    v.addWidget(topbar(t, [theme_btn(name), btn("⚙  Settings", "ghost"), btn("?  Help", "ghost")]))
    body = QWidget(); outer = QVBoxLayout(body); outer.setContentsMargins(40, 26, 40, 24); outer.setSpacing(18)
    top = QHBoxLayout(); top.setSpacing(22)
    # ---- left column: hero + A drop zone + B continue
    left = QVBoxLayout(); left.setSpacing(14)
    left.addWidget(lbl("DOCUMENT COMPARISON", "eyebrow"))
    left.addWidget(lbl("Compare spec revisions and build the CPA sheet", "h1"))
    left.addWidget(lbl("Detect changes between an old and a new spec, review every change, then export to the company CPA Excel template with screenshots.", "muted", wrap=True))
    row = QHBoxLayout(); nb = btn("＋  New session", "primary"); nb.setMinimumHeight(40); row.addWidget(nb)
    ob = btn("Open session…"); ob.setMinimumHeight(40); row.addWidget(ob); row.addStretch(1); left.addLayout(row)
    # A. quick start drop zone
    dz = card("drop"); dzl = QHBoxLayout(dz); dzl.setContentsMargins(22, 20, 22, 20); dzl.setSpacing(16)
    ic = QLabel("⇣"); ic.setStyleSheet(f"font-size:30px; color:{t['accent']}; font-weight:700;"); dzl.addWidget(ic)
    dc = QVBoxLayout(); dc.setSpacing(2); dc.addStretch(1); dc.addWidget(lbl("Quick start: drop the old and new spec here", "h2"))
    dc.addWidget(lbl("PDF or Word · the first file is the old spec, the second the latest · opens a new session filled in", "muted")); dc.addStretch(1)
    dzl.addLayout(dc, 1); dz.setMinimumHeight(170); left.addWidget(dz)
    # B. continue where you left off
    cont = card(); cl = QHBoxLayout(cont); cl.setContentsMargins(20, 16, 20, 16); cl.setSpacing(16)
    cv = QVBoxLayout(); cv.setSpacing(4); cv.addWidget(lbl("CONTINUE WHERE YOU LEFT OFF", "eyebrow"))
    t1 = QHBoxLayout(); t1.addWidget(lbl("PM-1 Ver5.0 → Ver6.0", "h2")); t1.addWidget(chip("16 pending", t["warn"], t["warnSoft"]))
    t1.addWidget(chip("1 follow-up", t["warn"], t["warnSoft"])); t1.addStretch(1); cv.addLayout(t1)
    cv.addWidget(lbl("spec_old.pdf → spec_new.pdf  ·  Auto mode  ·  last edited today 10:42  ·  at change #13", "muted"))
    bar = QFrame(); bar.setFixedHeight(6); pct = 11 / 27
    bar.setStyleSheet(f"background: qlineargradient(x1:0,y1:0,x2:1,y2:0, stop:0 {t['accent']}, stop:{pct:.3f} {t['accent']}, stop:{pct+0.001:.3f} {t['border']}, stop:1 {t['border']}); border-radius:3px;")
    cv.addWidget(bar); cl.addLayout(cv, 1)
    rb = btn("Resume  →", "primary"); rb.setMinimumHeight(40); cl.addWidget(rb); left.addWidget(cont)
    left.addStretch(1)
    top.addLayout(left, 3)
    # ---- right column: recent sessions + C system check
    right = QVBoxLayout(); right.setSpacing(14)
    rec = card(); r = QVBoxLayout(rec); r.setContentsMargins(18, 14, 18, 14); r.setSpacing(8)
    hdr = QHBoxLayout(); hdr.addWidget(lbl("Recent sessions", "h2")); hdr.addStretch(1); hdr.addWidget(btn("View all", "ghost")); r.addLayout(hdr)
    for title, files, when, done, total in (("Rear seat reminder update", "RSR_v3.docx · RSR_v4.pdf", "Yesterday", 58, 58),
                                           ("YGC CS 適用書", "YGC_old.docx · YGC_new.pdf", "Nov 21", 4, 4),
                                           ("Door warning spec", "door_old.pdf · door_new.pdf", "Nov 19", 12, 40),
                                           ("Fuel gauge display", "fuel_v2.pdf · fuel_v3.pdf", "Nov 14", 33, 33)):
        it = QHBoxLayout(); c1 = QVBoxLayout(); c1.setSpacing(1)
        c1.addWidget(lbl(title)); c1.addWidget(lbl(f"{files} · {when}", "muted")); it.addLayout(c1, 1)
        it.addWidget(chip("Done" if done == total else f"{done}/{total}", t["ok"] if done == total else t["warn"],
                          t["okSoft"] if done == total else t["warnSoft"]))
        r.addLayout(it)
        sep = QFrame(); sep.setFixedHeight(1); sep.setStyleSheet(f"background:{t['border']};"); r.addWidget(sep)
    right.addWidget(rec)
    sysc = card(); sc = QVBoxLayout(sysc); sc.setContentsMargins(18, 14, 18, 14); sc.setSpacing(9)
    sh = QHBoxLayout(); sh.addWidget(lbl("System check", "h2")); sh.addStretch(1); sh.addWidget(btn("Re-check", "ghost")); sc.addLayout(sh)
    sc.addLayout(check_row(t, "ok", "Excel template", "CPA_Template_noAutoCount.xlsx · valid"))
    sc.addLayout(check_row(t, "ok", "Microsoft Word", "available · for .docx / .doc"))
    sc.addLayout(check_row(t, "ok", "Microsoft Excel", "available · for export"))
    sc.addLayout(check_row(t, "ok", "Output folder", "C:\\CPA\\output · writable"))
    sc.addLayout(check_row(t, "off", "VIO (AI)", "off · company network only"))
    right.addWidget(sysc)
    top.addLayout(right, 2)
    outer.addLayout(top)
    outer.addSpacing(6)
    # ---- D. stats strip
    sh2 = QHBoxLayout(); sh2.addWidget(lbl("THIS MONTH", "eyebrow")); sh2.addStretch(1)
    sh2.addWidget(lbl("engine v0.9 · recorded locally, no document text", "muted")); outer.addLayout(sh2)
    stats = QHBoxLayout(); stats.setSpacing(14)
    stats.addWidget(kpi(t, "6", "Sessions", "3 done · 3 in progress", [1, 2, 2, 3, 4, 6]))
    stats.addWidget(kpi(t, "214", "Changes reviewed", "≈ 36 per session", [20, 55, 80, 120, 170, 214]))
    stats.addWidget(kpi(t, "91%", "Approved (tool precision)", "rejected = false alarms", [78, 82, 85, 88, 90, 91]))
    stats.addWidget(kpi(t, "18 min", "Avg review time", "per session", [35, 30, 26, 22, 20, 18]))
    outer.addLayout(stats)
    outer.addStretch(1)
    v.addWidget(body, 1)
    return root

def drop_zone(t, title, file, meta):
    f = card("drop"); h = QHBoxLayout(f); h.setContentsMargins(16, 14, 16, 14)
    icon = QLabel("▤"); icon.setStyleSheet(f"font-size:26px; color:{t['accent']};"); h.addWidget(icon)
    c = QVBoxLayout(); c.addWidget(lbl(title, "eyebrow")); c.addWidget(lbl(file, "h2")); c.addWidget(lbl(meta, "muted")); h.addLayout(c, 1)
    h.addWidget(btn("Change…")); return f

def new_session(t, name):
    root = QWidget(); root.setObjectName("root"); v = QVBoxLayout(root); v.setContentsMargins(0, 0, 0, 0); v.setSpacing(0)
    v.addWidget(topbar(t, [theme_btn(name), btn("⚙  Settings", "ghost"), btn("?  Help", "ghost")]))
    outer = QHBoxLayout(); outer.setContentsMargins(0, 30, 0, 30); outer.addStretch(1)
    c = card(); c.setFixedWidth(760); f = QVBoxLayout(c); f.setContentsMargins(30, 26, 30, 26); f.setSpacing(14)
    back = btn("←  Back", "ghost"); back.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed); f.addWidget(back)
    f.addWidget(lbl("New session", "h1"))
    f.addWidget(lbl("Session name", "eyebrow")); e = QLineEdit("PM-1 Ver5.0 → Ver6.0"); f.addWidget(e)
    f.addWidget(drop_zone(t, "OLD SPEC", "spec_old.pdf", "9 pages  ·  PDF  ·  C:\\work\\PM-1\\Ver5.0"))
    sw = QHBoxLayout(); sw.addStretch(1); sb = btn("⇅  Swap old / latest"); sw.addWidget(sb); sw.addStretch(1); f.addLayout(sw)
    f.addWidget(drop_zone(t, "LATEST SPEC", "spec_new.pdf", "9 pages  ·  PDF  ·  password protected 🔒"))
    hint = lbl("Tip: drag files from Explorer onto the boxes. Word files are converted with Microsoft Word.", "muted"); f.addWidget(hint)
    f.addWidget(lbl("MODE", "eyebrow"))
    seg = QHBoxLayout(); seg.setSpacing(0)
    a = btn("Auto  ·  the tool finds changes", "segOn"); a.setStyleSheet(a.styleSheet() + "border-top-left-radius:7px; border-bottom-left-radius:7px;")
    m = btn("Advanced  ·  you mark changes   (V1.2)", "seg"); m.setEnabled(False)
    m.setStyleSheet("border-top-right-radius:7px; border-bottom-right-radius:7px;")
    seg.addWidget(a); seg.addWidget(m); seg.addStretch(1); f.addLayout(seg)
    more = lbl("▸  More options (output folder, template)", "muted"); f.addWidget(more)
    f.addSpacing(6)
    row = QHBoxLayout(); row.addStretch(1); go = btn("Start comparison  →", "primary"); go.setMinimumHeight(42); row.addWidget(go); f.addLayout(row)
    outer.addWidget(c); outer.addStretch(1); v.addLayout(outer, 1)
    return root

from PIL import Image as PImage, ImageChops
def trimmed(path, focus_red=False, pad=24):
    """Preview only: cut white margins; for thumbnails, centre on the red boxes."""
    im = PImage.open(path).convert("RGB")
    box = None
    if focus_red:
        r, g, b = im.split()
        red = ImageChops.subtract(r, ImageChops.lighter(g, b)).point(lambda v: 255 if v > 120 else 0)
        box = red.getbbox()
        if box:
            cx, cy = (box[0] + box[2]) // 2, (box[1] + box[3]) // 2
            w = max(box[2] - box[0] + 2 * pad, 260); h = int(w * 0.6)
            box = (cx - w // 2, cy - h // 2, cx + w // 2, cy + h // 2)
    if box is None:
        bg = PImage.new("RGB", im.size, (255, 255, 255))
        nb = ImageChops.difference(im, bg).convert("L").point(lambda v: 255 if v > 30 else 0).getbbox()
        if nb:
            box = (nb[0] - pad, nb[1] - pad, nb[2] + pad, nb[3] + pad)
    if box:
        box = (max(0, box[0]), max(0, box[1]), min(im.width, box[2]), min(im.height, box[3]))
        im = im.crop(box)
    out = Path(str(path).replace(".png", "_t.png" if focus_red else "_p.png")).parent / ("_mock_" + Path(path).stem + ("_t.png" if focus_red else "_p.png"))
    im.save(out); return out

def thumb(path, w=78, h=46):
    l = QLabel(); l.setFixedSize(w, h); l.setAlignment(Qt.AlignmentFlag.AlignCenter)
    if path and Path(path).exists():
        p = QPixmap(str(trimmed(path, focus_red=True)))
        l.setPixmap(p.scaled(w - 2, h - 2, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
    l.setStyleSheet("border:1px solid rgba(128,128,128,0.35); border-radius:4px; background:white;")
    return l

def list_item(t, c, status):
    w = QWidget(); h = QHBoxLayout(w); h.setContentsMargins(10, 8, 10, 8); h.setSpacing(10)
    h.addWidget(thumb(SHOTS / f"{c['no']:02d}_new.png"))
    col = QVBoxLayout(); col.setSpacing(3)
    r1 = QHBoxLayout(); r1.setSpacing(6)
    n = lbl(f"#{c['no']}"); n.setStyleSheet(f"color:{t['muted']}; font-weight:600;"); r1.addWidget(n)
    hd = lbl(c["head"]); hd.setStyleSheet("font-weight:600;"); r1.addWidget(hd); r1.addStretch(1)
    r1.addWidget(kind_chip(t, c["kind"])); r1.addWidget(status_chip(t, status)); col.addLayout(r1)
    d = c["det"][0] if c["det"] else ""
    d = d if len(d) <= 36 else d[:35] + "…"
    dl = lbl(d); dl.setStyleSheet(f"color:{t['muted']}; font-size:12px;"); col.addWidget(dl)
    h.addLayout(col, 1)
    return w

def picture(t, title, path, empty="N/A"):
    f = card("pic"); v = QVBoxLayout(f); v.setContentsMargins(12, 10, 12, 12); v.setSpacing(8)
    v.addWidget(lbl(title, "eyebrow"))
    l = QLabel(alignment=Qt.AlignmentFlag.AlignCenter)
    p = QPixmap(str(path)) if path and Path(path).exists() else QPixmap()
    if p.isNull():
        l.setText(empty); l.setStyleSheet(f"color:{t['muted']}; font-size:20px; font-weight:600;"); l.setMinimumHeight(220)
    else:
        p = QPixmap(str(trimmed(path)))
        p = p.scaled(400, 360, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
        l.setPixmap(p)
        l.setStyleSheet("background:white; border-radius:6px;")
    v.addWidget(l, 1); return f

def review(t, name, selected_rows):
    data = changes()
    root = QWidget(); root.setObjectName("root"); v = QVBoxLayout(root); v.setContentsMargins(0, 0, 0, 0); v.setSpacing(0)
    stats = QHBoxLayout(); stats.setSpacing(6)
    counts = {"Approved": 0, "Rejected": 0, "Follow-up": 0, "Pending": 0}
    for c in data: counts[STATUS.get(c["no"], "Pending")] += 1
    exp = btn("Export to Excel  ⤓", "primary")
    v.addWidget(topbar(t, [theme_btn(name), btn("⚙", "ghost"), exp], "CPA Tool  /  PM-1 Ver5.0 → Ver6.0"))
    # stats + filters
    fbar = QWidget(); fb = QHBoxLayout(fbar); fb.setContentsMargins(20, 12, 20, 6); fb.setSpacing(8)
    tot = lbl(f"{len(data)} changes"); tot.setStyleSheet("font-weight:700; font-size:14px;"); fb.addWidget(tot)
    for s in ("Approved", "Pending", "Follow-up", "Rejected"):
        x = status_chip(t, s); x.setText(f"{s}  {counts[s]}"); fb.addWidget(x)
    prog = QFrame(); prog.setFixedSize(110, 6); pct = (counts["Approved"] + counts["Rejected"]) / len(data)
    prog.setStyleSheet(f"background: qlineargradient(x1:0,y1:0,x2:1,y2:0, stop:0 {t['accent']}, stop:{pct:.3f} {t['accent']}, stop:{pct+0.001:.3f} {t['border']}, stop:1 {t['border']}); border-radius:3px;")
    fb.addSpacing(6); fb.addWidget(prog); fb.addWidget(lbl(f"{int(pct*100)}% reviewed", "muted")); fb.addStretch(1)
    s = QLineEdit(); s.setPlaceholderText("Search text, heading, #no…"); s.setFixedWidth(190); fb.addWidget(s)
    for opts in (["All statuses"], ["All types"], ["All headings"]):
        cb = QComboBox(); cb.addItems(opts); cb.setFixedWidth(112); fb.addWidget(cb)
    v.addWidget(fbar)
    body = QWidget(); bl = QHBoxLayout(body); bl.setContentsMargins(20, 6, 20, 16); bl.setSpacing(14)
    # left list
    left = QVBoxLayout(); left.setSpacing(8)
    lw = QListWidget(); lw.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
    lw.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
    for c in data[4:14]:
        it = QListWidgetItem(); it.setSizeHint(QSize(360, 66)); lw.addItem(it)
        lw.setItemWidget(it, list_item(t, c, STATUS.get(c["no"], "Pending")))
        if c["no"] in selected_rows: it.setSelected(True)
    lw.setFixedWidth(380); left.addWidget(lw, 1)
    if len(selected_rows) > 1:
        batch = card("batch"); bh = QHBoxLayout(batch); bh.setContentsMargins(10, 8, 10, 8); bh.setSpacing(4)
        sl = lbl(f"{len(selected_rows)} selected"); sl.setStyleSheet("font-weight:600;"); bh.addWidget(sl); bh.addStretch(1)
        for x in ("✓ Approve", "✕ Reject", "⚑ Follow-up", "⋯"):
            bh.addWidget(btn(x))
        batch.setFixedWidth(380); left.addWidget(batch)
    bl.addLayout(left)
    # right detail
    cur = next(c for c in data if c["no"] == max(selected_rows))
    right = QVBoxLayout(); right.setSpacing(10)
    hd = QHBoxLayout()
    hd.addWidget(lbl(f"Change #{cur['no']}", "h2")); hd.addWidget(kind_chip(t, cur["kind"])); hd.addWidget(status_chip(t, STATUS.get(cur["no"], "Pending")))
    hd.addSpacing(8); hd.addWidget(lbl(f"old p.{cur['op']}  →  new p.{cur['np']}", "muted")); hd.addStretch(1)
    hd.addWidget(lbl("Sheet/Header", "muted")); h = QComboBox(); h.addItem(cur["head"]); h.setEditable(True); h.setFixedWidth(140); hd.addWidget(h)
    ty = QComboBox(); ty.addItems([cur["kind"]]); ty.setFixedWidth(92); hd.addWidget(ty)
    right.addLayout(hd)
    pics = QHBoxLayout(); pics.setSpacing(12)
    pics.addWidget(picture(t, "OLD SPEC", None if cur["kind"] == "New" else SHOTS / f"{cur['no']:02d}_old.png"))
    pics.addWidget(picture(t, "LATEST SPEC", SHOTS / f"{cur['no']:02d}_new.png"))
    right.addLayout(pics, 1)
    low = QHBoxLayout(); low.setSpacing(12)
    det = card(); dv = QVBoxLayout(det); dv.setContentsMargins(12, 10, 12, 10); dv.addWidget(lbl("WHAT CHANGED", "eyebrow"))
    dt = QPlainTextEdit("\n".join(cur["det"])); dt.setFixedHeight(70); dv.addWidget(dt); low.addWidget(det, 3)
    com = card(); cv = QVBoxLayout(com); cv.setContentsMargins(12, 10, 12, 10); cv.addWidget(lbl("COMMENT  (app only)", "eyebrow"))
    ct = QPlainTextEdit(); ct.setPlaceholderText("Add a note for this change…"); ct.setFixedHeight(70); cv.addWidget(ct); low.addWidget(com, 2)
    right.addLayout(low)
    act = QHBoxLayout(); act.setSpacing(8)
    act.addWidget(btn("↑  Previous  (P)")); act.addWidget(btn("Next  (N)  ↓")); act.addStretch(1)
    act.addWidget(btn("✕  Reject  (R)", "reject")); act.addWidget(btn("⚑  Follow-up  (F)", "follow")); act.addWidget(btn("✓  Approve  (A)", "approve"))
    right.addLayout(act)
    bl.addLayout(right, 1)
    v.addWidget(body, 1)
    return root

app = QApplication([])
for name, t in THEMES.items():
    app.setStyleSheet(qss(t))
    for scr, fn in (("1_main", lambda: main_page(t, name)), ("2_new_session", lambda: new_session(t, name)),
                    ("3_review_batch", lambda: review(t, name, {6, 7, 8})), ("4_review_single", lambda: review(t, name, {13}))):
        w = fn(); w.resize(1366, 768); w.show(); app.processEvents()
        w.grab().save(str(OUT / f"{scr}_{name}.png")); w.close()
print("done")
