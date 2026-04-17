from __future__ import annotations

import sys

from PySide6.QtWidgets import QApplication

from thesis_formatter.config import APP_DISPLAY_NAME, ensure_app_dirs
from thesis_formatter.ui.main_window import MainWindow


APP_STYLESHEET = """
QMainWindow, QWidget {
  background: #efe8dc;
  color: #1f2937;
  font-family: "Microsoft YaHei UI", "Segoe UI";
  font-size: 13px;
}
QListWidget {
  background: #fdf9f3;
  border: 1px solid #d6c7b7;
  border-radius: 16px;
  padding: 8px;
}
QListWidget::item {
  padding: 12px;
  margin: 4px 0;
  border-radius: 12px;
}
QListWidget::item:selected {
  background: #c08457;
  color: white;
}
QPushButton {
  background: #1d4d4f;
  color: white;
  border: none;
  border-radius: 12px;
  padding: 10px 16px;
}
QPushButton:hover {
  background: #266266;
}
QLineEdit, QPlainTextEdit, QTextBrowser, QComboBox, QTableWidget, QSpinBox, QDoubleSpinBox {
  background: #fffdfa;
  border: 1px solid #d6c7b7;
  border-radius: 12px;
  padding: 6px;
}
QGroupBox {
  border: 1px solid #ddcfbf;
  border-radius: 18px;
  margin-top: 12px;
  padding: 18px 12px 12px;
  background: #fbf7ef;
}
QGroupBox::title {
  subcontrol-origin: margin;
  left: 12px;
  padding: 0 6px;
}
QLabel#windowTitle, QLabel#pageTitle {
  font-size: 26px;
  font-weight: 700;
  color: #713f12;
}
"""


def main() -> int:
    ensure_app_dirs()
    app = QApplication(sys.argv)
    app.setApplicationName(APP_DISPLAY_NAME)
    app.setStyleSheet(APP_STYLESHEET)
    window = MainWindow()
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
