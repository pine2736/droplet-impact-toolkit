"""The window: four steps in a bar at the top, the page of the chosen one below."""

from PySide6.QtCore import Qt
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication, QButtonGroup, QFileDialog, QMainWindow, QMessageBox, QStackedWidget, QVBoxLayout, QWidget,
)

from ..project import Project
from .compare import ComparePage
from .cutouts import CutoutPage
from .force import ForcePage
from .look import Choice, button, label, row
from .size import SizePage


class Window(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Droplet Impact Toolkit")
        self.resize(1180, 740)
        self.project: Project | None = None
        self.size_, self.cutouts, self.force, self.compare = pages = SizePage(self), CutoutPage(self), ForcePage(self), ComparePage(self)
        self.stack, self.steps = QStackedWidget(), QButtonGroup(self)
        tabs = []
        for k, page in enumerate(pages):
            self.stack.addWidget(page)
            tabs.append(button(page.title, lambda _=False, k=k: self.go(k), check=True, tab=True))
            self.steps.addButton(tabs[-1], k)
        self.films = Choice(150)
        self.films.currentIndexChanged.connect(self.show_film)
        bar = row(*tabs, 1, self.films, button("Open folder…", self.browse))
        self.note = label("Open a folder with films and force records.")
        body, box = QWidget(), QVBoxLayout()
        box.setContentsMargins(24, 12, 24, 10)
        box.setSpacing(10)
        box.addLayout(bar)
        box.addWidget(self.stack, 1)
        box.addWidget(self.note)
        body.setLayout(box)
        self.setCentralWidget(body)
        for key, action in (("Esc", self.size_.cancel), ("Space", self.toggle), ("Left", lambda: self.move_film(-1)), ("Right", lambda: self.move_film(1))):
            QShortcut(QKeySequence(key), self, action)
        self.go(0)

    def go(self, k):
        for p in (self.size_, self.force):
            p.strip.run(False)
        self.stack.setCurrentIndex(k)
        self.steps.button(k).setChecked(True)
        self.films.setVisible(k < 2)

    def say(self, text):
        self.note.setText(text)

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
        skipped = f" Skipped {len(project.errors)}: {project.errors[0]}" if project.errors else ""
        self.say(f"{project.folder}: {len(project.films)} films, {len(project.runs)} force records.{skipped}")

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
