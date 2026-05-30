#!/usr/bin/env python3
"""Simple Zhuyin input method test app."""

import os
import sys
import subprocess
import time

# Must be done before QApplication
os.environ.pop("WAYLAND_DISPLAY", None)
os.environ["QT_QPA_PLATFORM"] = "xcb"
os.environ["QT_IM_MODULE"] = "fcitx"
os.environ["XMODIFIERS"] = "@im=fcitx"

# Start fcitx5 if not running
proc = subprocess.run(["pgrep", "-x", "fcitx5"], capture_output=True)
if proc.returncode != 0:
    env = {k: v for k, v in os.environ.items() if k != "WAYLAND_DISPLAY"}
    subprocess.Popen(["fcitx5", "-d"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, env=env)
    time.sleep(1.2)

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QLabel,
    QTextEdit, QLineEdit, QPushButton,
)
from PySide6.QtGui import QFont, QFontDatabase

app = QApplication(sys.argv)

# Load CJK font from Windows
for fname, family in [("msjh.ttc", "Microsoft JhengHei"), ("NotoSansTC-VF.ttf", "Noto Sans TC")]:
    path = f"/mnt/c/Windows/Fonts/{fname}"
    if os.path.exists(path) and QFontDatabase.addApplicationFont(path) >= 0:
        app.setFont(QFont(family, 13))
        break

win = QWidget()
win.setWindowTitle("注音輸入測試")
win.setMinimumWidth(420)

layout = QVBoxLayout(win)
layout.setSpacing(10)
layout.setContentsMargins(16, 16, 16, 16)

layout.addWidget(QLabel("單行輸入:"))
line = QLineEdit()
line.setPlaceholderText("在此輸入中文（注音）...")
line.setMinimumHeight(36)
layout.addWidget(line)

layout.addWidget(QLabel("多行輸入:"))
text = QTextEdit()
text.setPlaceholderText("在此輸入多行中文...")
text.setMinimumHeight(160)
layout.addWidget(text)

clear_btn = QPushButton("清除")
clear_btn.clicked.connect(lambda: (line.clear(), text.clear()))
layout.addWidget(clear_btn, alignment=Qt.AlignRight)

win.show()
win.raise_()
line.setFocus()
sys.exit(app.exec())
