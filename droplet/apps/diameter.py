"""Measure the drop on high-speed images: scale from the needle, then two clicks per axis."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

import pandas as pd
from PIL import Image
from PySide6.QtCore import QPointF, QRectF, Qt, Signal
from PySide6.QtGui import QColor, QKeySequence, QPainter, QPen, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView, QComboBox, QDoubleSpinBox, QFileDialog, QFormLayout, QGraphicsScene,
    QGraphicsView, QGroupBox, QHBoxLayout, QHeaderView, QLabel, QMainWindow, QMessageBox, QPushButton,
    QSlider, QSplitter, QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget,
)

from ..cutout import axes, needle
from ..physics import equivalent_diameter

IMAGES = {".png", ".bmp", ".jpg", ".jpeg"}
# line -> (button text, horizontal?, colour)
LINES = {
    "needle": ("1  Needle width", True, "#dd8452"),
    "dh": ("2  Horizontal axis Dh", True, "#4c72b0"),
    "dv": ("3  Vertical axis Dv", False, "#55a868"),
}
COLUMNS = ["condition", "image", "frame", "time (ms)", "Dh (mm)", "Dv (mm)", "D0 (mm)"]


@dataclass
class Condition:
    """One sub-folder: its images, and the scale and time zero that hold for all of them."""

    folder: Path
    images: list[Path]
    mm_per_px: float | None = None
    t0: int | None = None


class ImageView(QGraphicsView):
    """Ctrl+wheel zooms, Ctrl+drag pans, a plain click picks a point."""

    picked = Signal(QPointF)
    hovered = Signal(QPointF)

    def __init__(self):
        super().__init__()
        self.setScene(QGraphicsScene(self))
        self.setRenderHint(QPainter.Antialiasing)
        self.setTransformationAnchor(QGraphicsView.AnchorUnderMouse)
        self.setBackgroundBrush(QColor("#f5f7fa"))
        self.setMouseTracking(True)
        self.fitted = True

    def fit(self):
        self.fitted = True
        self.fitInView(self.sceneRect(), Qt.KeepAspectRatio)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if self.fitted:
            self.fit()

    def wheelEvent(self, event):
        if event.modifiers() & Qt.ControlModifier:
            self.fitted = False
            k = 1.2 if event.angleDelta().y() > 0 else 1 / 1.2
            self.scale(k, k)
        else:
            super().wheelEvent(event)

    def mousePressEvent(self, event):
        if event.modifiers() & Qt.ControlModifier:
            self.setDragMode(QGraphicsView.ScrollHandDrag)
        elif event.button() == Qt.LeftButton:
            self.picked.emit(self.mapToScene(event.position().toPoint()))
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        self.hovered.emit(self.mapToScene(event.position().toPoint()))
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        super().mouseReleaseEvent(event)
        self.setDragMode(QGraphicsView.NoDrag)


class DiameterWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Drop diameter")
        self.resize(1240, 760)
        self.conditions: list[Condition] = []
        self.lines: dict[Path, dict[str, tuple[QPointF, QPointF]]] = {}  # drawn lines of each image
        self.mode: str | None = None
        self.start: QPointF | None = None
        self.rubber = None

        self.view = ImageView()
        self.view.picked.connect(self.pick)
        self.view.hovered.connect(self.preview)
        split = QSplitter()
        split.addWidget(self.view)
        split.addWidget(self._panel())
        split.setSizes([700, 540])
        self.setCentralWidget(split)
        QShortcut(QKeySequence("Esc"), self, self.cancel)
        QShortcut(QKeySequence("Left"), self, lambda: self.slider.setValue(self.slider.value() - 1))
        QShortcut(QKeySequence("Right"), self, lambda: self.slider.setValue(self.slider.value() + 1))
        self.statusBar().showMessage("Open a folder with one sub-folder of images per condition.")

    # ---- layout

    def _panel(self):
        def button(text, slot, box):
            b = QPushButton(text)
            b.clicked.connect(slot)
            box.addWidget(b)
            return b

        panel = QWidget()
        box = QVBoxLayout(panel)
        button("Open folder…", self.browse, box)

        self.combo = QComboBox()
        self.combo.currentIndexChanged.connect(self.show_condition)
        self.slider = QSlider(Qt.Horizontal)
        self.slider.valueChanged.connect(self.show_image)
        self.frame = QLabel("–")
        form = QFormLayout()
        form.addRow("Condition", self.combo)
        form.addRow("Frame", self.slider)
        form.addRow("", self.frame)
        box.addLayout(form)

        group = QGroupBox("Scale and time")
        form = QFormLayout(group)
        self.needle_mm = QDoubleSpinBox(minimum=0.001, maximum=50, value=0.41, decimals=3, suffix=" mm")
        self.fps = QDoubleSpinBox(minimum=0.01, maximum=1e6, value=4000, decimals=1)
        self.fps.valueChanged.connect(self.refresh)
        form.addRow("Needle outer diameter", self.needle_mm)
        form.addRow("Frames per second", self.fps)
        zero = QPushButton("Set this frame as t = 0")
        zero.clicked.connect(self.set_zero)
        form.addRow(zero)
        box.addWidget(group)

        group = QGroupBox("Measure (two clicks each, or all at once)")
        row = QVBoxLayout(group)
        self.buttons = {k: button(text, lambda _=False, k=k: self.begin(k), row) for k, (text, *_) in LINES.items()}
        for b in self.buttons.values():
            b.setCheckable(True)
        auto = button("Measure this image automatically", self.find, row)
        auto.setProperty("main", True)
        self.result = QLabel("–")
        self.result.setStyleSheet("font-size: 13pt; font-weight: 600; padding: 4px 0")
        row.addWidget(self.result)
        box.addWidget(group)

        self.table = QTableWidget(0, len(COLUMNS))
        self.table.setHorizontalHeaderLabels(COLUMNS)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.verticalHeader().hide()
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        box.addWidget(self.table, 1)
        row = QHBoxLayout()
        button("Delete selected", self.delete_rows, row)
        button("Export to Excel…", self.export, row)
        box.addLayout(row)
        return panel

    # ---- navigation

    def browse(self):
        folder = QFileDialog.getExistingDirectory(self, "Image folder")
        if folder:
            self.open(folder)

    def open(self, folder):
        found = []
        for sub in sorted(p for p in Path(folder).iterdir() if p.is_dir()):
            images = sorted(p for p in sub.iterdir() if p.suffix.lower() in IMAGES)
            if images:
                found.append(Condition(sub, images))
        if not found:
            QMessageBox.warning(self, "Drop diameter", f"No sub-folder with images in\n{folder}")
            return
        self.lines.clear()
        self.combo.blockSignals(True)
        self.conditions = found
        self.combo.clear()
        self.combo.addItems([c.folder.name for c in found])
        self.combo.blockSignals(False)
        self.show_condition()
        self.statusBar().showMessage(f"{len(found)} conditions in {Path(folder).name}")

    @property
    def condition(self) -> Condition | None:
        return self.conditions[self.combo.currentIndex()] if self.conditions else None

    @property
    def image(self) -> Path | None:
        return self.condition.images[self.slider.value()] if self.condition else None

    def show_condition(self, *_):
        if self.condition:
            self.slider.blockSignals(True)
            self.slider.setRange(0, len(self.condition.images) - 1)
            self.slider.setValue(0)
            self.slider.blockSignals(False)
            self.show_image()

    def show_image(self, *_):
        if self.image is None:
            return
        self.cancel()
        scene = self.view.scene()
        scene.clear()
        pixmap = QPixmap(str(self.image))
        scene.addPixmap(pixmap)
        scene.setSceneRect(QRectF(pixmap.rect()))
        for name, (a, b) in self.lines.get(self.image, {}).items():
            self._draw(name, a, b)
        if self.view.fitted:
            self.view.fit()
        self.refresh()

    # ---- measuring

    def begin(self, name):
        self.cancel()
        if self.condition is None:
            return
        if name != "needle" and self.condition.mm_per_px is None:
            self.statusBar().showMessage("Measure the needle first: it sets the scale of this condition.")
            return
        self.mode = name
        self.buttons[name].setChecked(True)
        self.statusBar().showMessage(f"{LINES[name][0][3:]}: click both ends. Esc cancels.")

    def cancel(self):
        self.mode = self.start = None
        self._drop_rubber()
        for b in self.buttons.values():
            b.setChecked(False)

    def _drop_rubber(self):
        if self.rubber is not None:
            self.view.scene().removeItem(self.rubber)
            self.rubber = None

    def _locked(self, p):
        """The second point, held level with the first (or right below it)."""
        return QPointF(p.x(), self.start.y()) if LINES[self.mode][1] else QPointF(self.start.x(), p.y())

    def _draw(self, name, a, b):
        pen = QPen(QColor(LINES[name][2]), 2)
        pen.setCosmetic(True)
        return self.view.scene().addLine(a.x(), a.y(), b.x(), b.y(), pen)

    def preview(self, p):
        if self.start is not None:
            self._drop_rubber()
            self.rubber = self._draw(self.mode, self.start, self._locked(p))

    def pick(self, p):
        if self.mode is None:
            return
        if self.start is None:
            self.start = p
            return
        a, b = self.start, self._locked(p)
        px = abs(b.x() - a.x()) + abs(b.y() - a.y())
        if px < 1:
            return
        name = self.mode
        self.lines.setdefault(self.image, {})[name] = (a, b)
        self.statusBar().clearMessage()
        if name == "needle":
            self.condition.mm_per_px = self.needle_mm.value() / px
        self.show_image()

    def find(self):
        """Needle (if the scale is not set yet) and both axes from the silhouette; drawing a line replaces it."""
        if self.condition is None:
            return
        try:
            with Image.open(self.image) as im:
                found = dict(zip(("dh", "dv"), axes(im)))
                if self.condition.mm_per_px is None:
                    found["needle"] = needle(im)
        except ValueError as e:
            self.statusBar().showMessage(f"{self.image.name}: {e}, draw it by hand")
            return
        for name, line in found.items():
            self.lines.setdefault(self.image, {})[name] = tuple(QPointF(*p) for p in line)
        if "needle" in found:
            (a, _), (b, _) = found["needle"]
            self.condition.mm_per_px = self.needle_mm.value() / (b - a)
        self.statusBar().clearMessage()
        self.show_image()

    def set_zero(self):
        if self.condition:
            self.condition.t0 = self.slider.value()
            self.refresh()

    # ---- results

    def sizes(self, condition, image) -> tuple[float, float] | None:
        """Dh and Dv in mm, once both are measured."""
        lines, k = self.lines.get(image, {}), condition.mm_per_px
        if k is None or not {"dh", "dv"} <= set(lines):
            return None
        (a, b), (c, d) = lines["dh"], lines["dv"]
        return abs(b.x() - a.x()) * k, abs(d.y() - c.y()) * k

    def results(self) -> pd.DataFrame:
        rows = []
        for c in self.conditions:
            for i, image in enumerate(c.images):
                size = self.sizes(c, image)
                if size:
                    time = None if c.t0 is None else (i - c.t0) / self.fps.value() * 1000
                    rows.append([c.folder.name, image.name, i, time, *size, equivalent_diameter(*size)])
        return pd.DataFrame(rows, columns=COLUMNS)

    def refresh(self, *_):
        c = self.condition
        if c is None:
            return
        i = self.slider.value()
        time = "" if c.t0 is None else f"   t = {(i - c.t0) / self.fps.value() * 1000:+.2f} ms"
        self.frame.setText(f"{i + 1} / {len(c.images)}   {self.image.name}{time}")
        size = self.sizes(c, self.image)
        if size:
            self.result.setText(f"Dh {size[0]:.3f}   Dv {size[1]:.3f}   D0 {equivalent_diameter(*size):.3f} mm")
        else:
            self.result.setText("–" if c.mm_per_px is None else f"scale {c.mm_per_px * 1000:.2f} µm/px")
        table = self.results()
        self.table.setRowCount(len(table))
        for r, row in enumerate(table.itertuples(index=False)):
            for col, x in enumerate(row):
                text = "" if x is None or x != x else f"{x:.3f}" if isinstance(x, float) else str(x)
                self.table.setItem(r, col, QTableWidgetItem(text))

    def delete_rows(self):
        names = {(self.table.item(i.row(), 0).text(), self.table.item(i.row(), 1).text())
                 for i in self.table.selectedIndexes()}
        for path in [p for p in self.lines if (p.parent.name, p.name) in names]:
            for axis in ("dh", "dv"):
                self.lines[path].pop(axis, None)
        self.show_image()

    def export(self):
        table = self.results()
        if table.empty:
            self.statusBar().showMessage("Nothing to export yet.")
            return
        path, _ = QFileDialog.getSaveFileName(self, "Export", "diameter.xlsx", "Excel (*.xlsx)")
        if path:
            self.write(path, table)
            self.statusBar().showMessage(f"Saved {path}")

    @staticmethod
    def write(path, table):
        mean = table.groupby("condition")[["Dh (mm)", "Dv (mm)", "D0 (mm)"]].agg(["mean", "std", "count"])
        mean.columns = [f"{a} {b}" for a, b in mean.columns]
        with pd.ExcelWriter(path) as book:
            mean.reset_index().to_excel(book, sheet_name="summary", index=False)
            table.to_excel(book, sheet_name="images", index=False)
