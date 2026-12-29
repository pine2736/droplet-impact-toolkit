"""Windows of the toolkit, and the look they share."""

SHEET = """
QGroupBox { border: 1px solid #dfe3e8; border-radius: 6px; margin-top: 20px; padding: 8px 6px 6px 6px; }
QGroupBox::title { subcontrol-origin: margin; left: 2px; top: 1px; color: #52606d; }
QPushButton { background: #ffffff; border: 1px solid #cbd2d9; border-radius: 5px; padding: 6px 10px; }
QPushButton:hover { border-color: #4c72b0; color: #4c72b0; }
QPushButton:checked { background: #e6ecf5; border-color: #4c72b0; color: #2f4f86; }
QPushButton[main="true"] { background: #4c72b0; border-color: #4c72b0; color: #ffffff; font-weight: 600; }
QPushButton[main="true"]:hover { background: #3d5f97; color: #ffffff; }
QHeaderView::section { background: #f5f7fa; border: none; border-bottom: 1px solid #dfe3e8; padding: 5px; }
"""


def style(app):
    from PySide6.QtGui import QColor, QPalette

    app.setStyle("Fusion")
    colours = QPalette()
    for role, c in ((QPalette.Window, "#ffffff"), (QPalette.Base, "#ffffff"), (QPalette.Button, "#f5f7fa"),
                    (QPalette.WindowText, "#1f2933"), (QPalette.Text, "#1f2933"), (QPalette.ButtonText, "#1f2933"),
                    (QPalette.Highlight, "#4c72b0"), (QPalette.HighlightedText, "#ffffff")):
        colours.setColor(role, QColor(c))
    app.setPalette(colours)
    app.setStyleSheet(SHEET)


def launch(window_class, folder=None):
    from PySide6.QtWidgets import QApplication

    app = QApplication.instance() or QApplication([])
    style(app)
    window = window_class()
    if folder:
        window.open(folder)
    window.show()
    app.exec()
