"""Step 2: cut the drop out of its background and line the pieces up in time."""

from PIL import Image
from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QColor, QFont, QImage, QPainter, QPen, QPixmap
from PySide6.QtWidgets import QFileDialog, QSpinBox, QVBoxLayout, QWidget

from ..cutout import cut, cut_folder, strip
from .film import FilmStrip
from .look import CORAL, EDGE, SOFT, Card, button, label, row


def to_pixmap(image: Image.Image) -> QPixmap:
    data = image.convert("RGBA")
    return QPixmap.fromImage(QImage(data.tobytes(), data.width, data.height, data.width * 4, QImage.Format_RGBA8888).copy())


class Sheet(QWidget):
    """The cut-outs in rows, all at one scale and standing on the same line."""

    def __init__(self):
        super().__init__()
        self.pieces: list[tuple[QPixmap, float]] = []
        self.foot = 0

    def show_pieces(self, pieces, foot):
        self.pieces, self.foot = pieces, foot
        self.update()

    def paintEvent(self, event):
        if not self.pieces:
            return
        p = QPainter(self)
        p.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform)
        n = len(self.pieces)
        rows = 1 if n <= 5 else 2 if n <= 14 else 3
        columns = -(-n // rows)
        w, h = self.width() / columns, self.height() / rows
        boxes = [piece.rect() for piece, _ in self.pieces]
        k = min((w - 14) / max(b.width() for b in boxes), (h - 46) / self.foot)
        font = QFont(self.font())
        font.setPixelSize(12)
        p.setFont(font)
        for i, (piece, ms) in enumerate(self.pieces):
            x, floor = (i % columns + 0.5) * w, (i // columns + 1) * h - 32
            p.drawPixmap(QRectF(x - k * piece.width() / 2, floor - k * piece.height(), k * piece.width(), k * piece.height()),
                         piece, QRectF(piece.rect()))
            p.setPen(QColor(CORAL if abs(ms) < 1e-9 else "#51606e"))
            p.drawText(QRectF(x - w / 2, floor + 8, w, 18), Qt.AlignCenter, f"{ms:+.2f} ms" if ms else "contact")
        p.setPen(QPen(QColor("#9fb0be"), 1.2))
        for r in range(rows):
            y = (r + 1) * h - 32
            p.drawLine(8, int(y), self.width() - 8, int(y))


class CutoutPage(QWidget):
    title, note = "Cut it out", "Background and needle go, the bright window in the drop stays."

    def __init__(self, window):
        super().__init__(objectName="page")
        self.window_, self.film, self.cuts = window, None, {}
        self.sheet = Sheet()
        self.paper = Card(self.sheet, margins=(14, 14, 14, 8))
        self.paper.setStyleSheet(f"QFrame#card {{ background: #dfe8ef; border: 1px solid {EDGE}; border-radius: 12px; }}")
        self.strip = FilmStrip()
        self.first, self.last, self.every = (QSpinBox(minimum=1, maximum=1) for _ in range(3))
        for w in (self.first, self.last, self.every):
            w.valueChanged.connect(self.refresh)
        self.strip.moved.connect(lambda i: self.first.setValue(i + 1))
        self.count = label("", 13, SOFT)
        controls = Card(row(label("Images", 13, SOFT), self.first, label("to", 13, SOFT), self.last, label("every", 13, SOFT), self.every,
                            self.count, 1, button("Save all as PNG", self.save_all), button("Save this sheet…", self.save_sheet, main=True), gap=10),
                        margins=(14, 12, 14, 12))
        box = QVBoxLayout(self)
        box.setContentsMargins(0, 0, 0, 0)
        box.setSpacing(12)
        box.addWidget(self.paper, 1)
        box.addWidget(self.strip)
        box.addWidget(controls)

    def set_film(self, film):
        self.film, self.cuts = film, {}
        self.strip.set_film(film)
        n = len(film.images)
        for w, top, value in ((self.first, n, 1), (self.last, n, n), (self.every, n, max(n // 14, 1))):
            w.blockSignals(True)
            w.setMaximum(top)
            w.setValue(value)
            w.blockSignals(False)
        self.refresh()

    def chosen(self):
        return range(self.first.value() - 1, self.last.value(), self.every.value())

    def piece(self, i) -> Image.Image | None:
        if i not in self.cuts:
            try:
                with Image.open(self.film.images[i]) as im:
                    self.cuts[i] = cut(im)
            except ValueError:
                self.cuts[i] = None
        return self.cuts[i]

    def refresh(self):
        if not self.film or not self.isVisible():
            return
        self.strip.i = self.first.value() - 1
        self.strip.update()
        found = [(self.piece(i), self.film.time(i)) for i in self.chosen()]
        found = [(im, ms) for im, ms in found if im]
        if not found:
            self.sheet.show_pieces([], 0)
            return
        boxes = [im.getchannel("A").getbbox() for im, _ in found]
        floor, top = max(b[3] for b in boxes), min(b[1] for b in boxes)
        self.sheet.show_pieces([(to_pixmap(im.crop((b[0], top, b[2], floor))), ms) for (im, ms), b in zip(found, boxes)], floor - top)
        self.count.setText(f"{len(found)} on the sheet")

    def showEvent(self, event):
        super().showEvent(event)
        self.refresh()

    def save_all(self):
        if self.film:
            done, skipped = cut_folder(self.film.folder)
            self.window_.say(f"{len(done)} transparent PNGs in {self.film.folder / 'cutout'}" + (f", {len(skipped)} without a drop" if skipped else ""))

    def save_sheet(self):
        pieces = [im for im in map(self.piece, self.chosen()) if im] if self.film else []
        if pieces:
            path, _ = QFileDialog.getSaveFileName(self, "Save", f"{self.film.name}.png", "PNG (*.png)")
            if path:
                strip(pieces).save(path)
                self.window_.say(f"Saved {path}")
