"""Preview the Main page before main.py exists:  python tools/preview_home.py [dark]"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1])) 

from PySide6.QtWidgets import QApplication, QMainWindow
from cpa.app import theme
from cpa.app.home import HomePage

app = QApplication(sys.argv)
theme.apply("dark" if "dark" in sys.argv else "light")
page = HomePage()
page.new_session.connect(lambda paths: print("new_session:", paths))
page.open_session.connect(lambda folder: print("open_session:", folder))
page.view_all.connect(lambda: print("view_all"))
win = QMainWindow()
win.setWindowTitle("CPA Tool - Main page preview")
win.setCentralWidget(page)
win.resize(1366, 768)
win.show()
sys.exit(app.exec())