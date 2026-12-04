"""Try the Main + New session pages before main.py exists:  python tools/preview_pages.py [dark]"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1])) # repo root, so "cpa" is found

from PySide6.QtWidgets import QApplication, QMainWindow, QStackedWidget
from cpa.app import theme
from cpa.app.home import HomePage
from cpa.app.new_session import NewSessionPage

app = QApplication(sys.argv)
theme.apply("dark" if "dark" in sys.argv else "light")
home, new = HomePage(), NewSessionPage()
pages = QStackedWidget()
pages.addWidget(home)
pages.addWidget(new)

def open_new(paths):
    new.set_files(paths)
    pages.setCurrentWidget(new)

def go_home():
    home.refresh()
    pages.setCurrentWidget(home)

def ready(folder):
    print("session ready (Review page comes in step 7):", folder)
    go_home()

home.new_session.connect(open_new)
home.open_session.connect(lambda folder: print("open_session:", folder))
new.back.connect(go_home)
new.session_ready.connect(ready)
win = QMainWindow()
win.setWindowTitle("CPA Tool - page preview")
win.setCentralWidget(pages)
win.resize(1366, 768)
win.show()
sys.exit(app.exec())
