"""The window: steps on the left, the page of the chosen step on the right."""

from PySide6.QtCore import QPointF, Qt
from PySide6.QtGui import QColor, QKeySequence, QLinearGradient, QPainter, QPainterPath, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QApplication, QButtonGroup, QFileDialog, QHBoxLayout, QLabel, QMainWindow, QMessageBox, QStackedWidget,
    QVBoxLayout, QWidget,
)

from ..project import Project
from .compare import ComparePage
from .cutouts import CutoutPage
from .force import ForcePage
from .look import FAINT, SKY, SOFT, Choice, button, label, row
from .size import SizePage


def logo(size=30) -> QPixmap:
    ratio = 3
    out = QPixmap(size * ratio, size * ratio)
    out.setDevicePixelRatio(ratio)
    out.fill(Qt.transparent)
    p = QPainter(out)
    p.setRenderHint(QPainter.Antialiasing)
    s = size / 30
    path = QPainterPath(QPointF(15 * s, 2 * s))
    path.cubicTo(QPointF(19 * s, 9 * s), QPointF(25 * s, 13 * s), QPointF(25 * s, 19 * s))
    path.cubicTo(QPointF(25 * s, 24.6 * s), QPointF(20.5 * s, 28 * s), QPointF(15 * s, 28 * s))
    path.cubicTo(QPointF(9.5 * s, 28 * s), QPointF(5 * s, 24.6 * s), QPointF(5 * s, 19 * s))
    path.cubicTo(QPointF(5 * s, 13 * s), QPointF(11 * s, 9 * s), QPointF(15 * s, 2 * s))
    shade = QLinearGradient(0, 0, size, size)
    shade.setColorAt(0, QColor("#a5dbff"))
    shade.setColorAt(1, QColor("#2b86d9"))
    p.fillPath(path, shade)
    p.end()
    return out


class Window(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Droplet Impact Toolkit")
        self.setWindowIcon(logo(64))
        self.resize(1280, 800)
        self.project: Project | None = None
        self.size_, self.cutouts, self.force, self.compare = SizePage(self), CutoutPage(self), ForcePage(self), ComparePage(self)
        self.stack = QStackedWidget()
        self.steps = QButtonGroup(self)
        side = QVBoxLayout()
        side.setContentsMargins(14, 20, 14, 16)
        side.setSpacing(4)
        mark = QLabel()
        mark.setPixmap(logo())
        side.addLayout(row(mark, label("Droplet", 18, bold=True), 1, gap=10))
        side.addSpacing(22)
        for k, page in enumerate((self.size_, self.cutouts, self.force, self.compare)):
            self.stack.addWidget(page)
            b = button(f"{k + 1}   {page.title}", lambda _=False, k=k: self.go(k), check=True)
            b.setProperty("nav", True)
            self.steps.addButton(b, k)
            side.addWidget(b)
        side.addStretch(1)
        self.about = label("No folder open", 12, FAINT)
        self.about.setWordWrap(True)
        side.addWidget(self.about)
        side.addSpacing(8)
        side.addWidget(button("Open folder…", self.browse))
        left = QWidget(objectName="side")
        left.setAttribute(Qt.WA_StyledBackground)
        left.setLayout(side)
        left.setFixedWidth(196)

        self.heading, self.note = label("", 21, bold=True), label("", 13, SOFT)
        self.films = Choice(170)
        self.films.currentIndexChanged.connect(self.show_film)
        text = QVBoxLayout()
        text.setSpacing(2)
        text.addWidget(self.heading)
        text.addWidget(self.note)
        main = QVBoxLayout()
        main.setContentsMargins(22, 16, 22, 18)
        main.setSpacing(14)
        main.addLayout(row(text, 1, self.films))
        main.addWidget(self.stack, 1)
        page = QWidget(objectName="page")
        page.setAttribute(Qt.WA_StyledBackground)
        page.setLayout(main)
        body = QWidget()
        both = QHBoxLayout(body)
        both.setContentsMargins(0, 0, 0, 0)
        both.setSpacing(0)
        both.addWidget(left)
        both.addWidget(page, 1)
        self.setCentralWidget(body)
        for key, action in (("Esc", self.size_.cancel), ("Space", self.toggle), ("Left", lambda: self.move_film(-1)), ("Right", lambda: self.move_film(1))):
            QShortcut(QKeySequence(key), self, action)
        self.go(0)

    def go(self, k):
        page = self.stack.widget(k)
        for p in (self.size_, self.force):
            p.strip.stop()
        self.stack.setCurrentIndex(k)
        self.steps.button(k).setChecked(True)
        self.heading.setText(page.title)
        self.say("")
        self.films.setVisible(k < 2)

    def say(self, text):
        """One line under the heading: a message, or what the page is for."""
        self.note.setText(text or self.stack.currentWidget().note)
        self.note.setStyleSheet(f"font-size: 13px; color: {SKY if text else SOFT}")

    def browse(self):
        folder = QFileDialog.getExistingDirectory(self, "Folder with films and force records")
        if folder:
            self.open(folder)

    def open(self, folder):
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            project = Project(folder)
        except (ValueError, OSError) as e:
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, "Droplet", str(e))
            return
        QApplication.restoreOverrideCursor()
        self.project = project
        self.about.setText(f"{project.folder.name}\n{len(project.films)} films, {len(project.runs)} force records")
        self.films.blockSignals(True)
        self.films.clear()
        self.films.addItems([f.name for f in project.films])
        self.films.blockSignals(False)
        for page in (self.size_, self.cutouts):
            page.setEnabled(bool(project.films))
        self.show_film()
        self.force.set_project(project)
        self.compare.set_project(project)
        self.go(self.stack.currentIndex() if project.films else 2)
        if project.errors:
            self.say(f"Skipped {len(project.errors)}: {project.errors[0]}")

    def show_film(self, *_):
        if self.project and self.project.films:
            film = self.project.films[max(self.films.currentIndex(), 0)]
            self.size_.set_film(film)
            self.cutouts.set_film(film)

    def _strip(self):
        return getattr(self.stack.currentWidget(), "strip", None)

    def toggle(self):
        if self._strip():
            self._strip().toggle()

    def move_film(self, step):
        if self._strip():
            self._strip().go(self._strip().i + step)
