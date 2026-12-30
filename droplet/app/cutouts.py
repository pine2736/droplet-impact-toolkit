"""Step 2: cut the drop out of its background and line the pieces up in time."""

from PIL import Image
from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QColor, QFont, QImage, QPainter, QPen, QPixmap
from PySide6.QtWidgets import QFileDialog, QSpinBox, QWidget

from ..cutout import cut, cut_folder
from .look import button, column, label, row, times


def to_pixmap(image: Image.Image) -> QPixmap:
    data = image.convert("RGBA")
    return QPixmap.fromImage(QImage(data.tobytes(), data.width, data.height, data.width * 4, QImage.Format_RGBA8888).copy())


class Sheet(QWidget):
    """The cut-outs in rows, all at one scale and standing on the same line."""

    def __init__(self):
        super().__init__()
        self.pieces, self.foot = [], 0

    def show_pieces(self, pieces, foot):
        self.pieces, self.foot = pieces, foot
        self.update()

    def picture(self, scale=2.5) -> QPixmap:
        """The sheet as it is on the screen, in finer pixels."""
        out = QPixmap(self.size() * scale)
        out.setDevicePixelRatio(scale)
        out.fill(QColor("white"))
        p = QPainter(out)
        self.paint(p)
        p.end()
        return out

    def paintEvent(self, event):
        if self.pieces:
            self.paint(QPainter(self))

    def paint(self, p):
        p.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform)
        n, wide = len(self.pieces), max(piece.width() for piece, _ in self.pieces)

        def layout(rows):
            columns = -(-n // rows)
            w, h = self.width() / columns, self.height() / rows
            return min((w - 12) / wide, (h - 40) / self.foot), rows, columns, w, h

        k, rows, columns, w, h = max(layout(rows) for rows in range(1, 5))  # the one that shows the drops largest
        font = QFont(times())
        font.setPixelSize(17)
        p.setFont(font)
        for i, (piece, ms) in enumerate(self.pieces):
            x, floor = (i % columns + 0.5) * w, (i // columns + 1) * h - 30
            p.drawPixmap(QRectF(x - k * piece.width() / 2, floor - k * piece.height(), k * piece.width(), k * piece.height()),
                         piece, QRectF(piece.rect()))
            p.drawText(QRectF(x - w / 2, floor + 5, w, 22), Qt.AlignCenter, f"{ms:.2f} ms".replace("-", "−"))
        p.setPen(QPen(QColor("black"), 1))
        for r in range(rows):
            y = int((r + 1) * h - 30)
            p.drawLine(4, y, self.width() - 4, y)


class CutoutPage(QWidget):
    title = "Cut out"

    def __init__(self, window):
        super().__init__()
        self.window_, self.film, self.cuts = window, None, {}
        self.sheet = Sheet()
        self.first, self.last, self.every = (QSpinBox(minimum=1, maximum=1) for _ in range(3))
        for w in (self.first, self.last, self.every):
            w.valueChanged.connect(self.refresh)
        self.setLayout(column(self.sheet, row(
            label("Images"), self.first, label("to"), self.last, label("every"), self.every, 1,
            button("Save all as PNG", self.save_all), button("Save this sheet…", self.save_sheet))))

    def set_film(self, film):
        self.film, self.cuts = film, {}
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
                    self.cuts[i] = cut(im, self.film.ground)
            except ValueError:
                self.cuts[i] = None
        return self.cuts[i]

    def refresh(self):
        if not self.film or not self.isVisible():
            return
        found = [(self.piece(i), self.film.time(i)) for i in self.chosen()]
        found = [(im, ms) for im, ms in found if im]
        if not found:
            self.sheet.show_pieces([], 0)
            return
        boxes = [im.getchannel("A").getbbox() for im, _ in found]
        floor, top = max(b[3] for b in boxes), min(b[1] for b in boxes)
        self.sheet.show_pieces([(to_pixmap(im.crop((b[0], top, b[2], floor))), ms) for (im, ms), b in zip(found, boxes)], floor - top)

    def showEvent(self, event):
        super().showEvent(event)
        self.refresh()

    def save_all(self):
        if self.film:
            done, skipped = cut_folder(self.film.folder, self.film.ground)
            self.window_.say(f"{len(done)} transparent PNGs in {self.film.folder / 'cutout'}" + (f", {len(skipped)} without a drop" if skipped else ""))

    def save_sheet(self):
        if self.sheet.pieces:
            path, _ = QFileDialog.getSaveFileName(self, "Save", f"{self.film.name}.png", "PNG (*.png)")
            if path:
                self.sheet.picture().save(path)
                self.window_.say(f"Saved {path}")
