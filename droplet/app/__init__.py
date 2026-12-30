"""One window for the four steps."""


def launch(folder=None):
    from PySide6.QtWidgets import QApplication

    from .look import style
    from .window import Window

    app = QApplication.instance() or QApplication([])
    style(app)
    window = Window()
    window.show()
    if folder:
        window.open(folder)
    app.exec()
