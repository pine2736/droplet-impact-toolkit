"""The picture of the current image, with the measured lines on it."""

from PySide6.QtCore import QPointF, QRectF, Qt, Signal
from PySide6.QtGui import QColor, QFont, QImage, QPainter, QPen, QPixmap
from PySide6.QtWidgets import QGraphicsScene, QGraphicsView

from ..project import Film, grey
from .look import AXES, times


def picture(path) -> QPixmap:
    g = grey(path)
    return QPixmap.fromImage(QImage(g.tobytes(), g.shape[1], g.shape[0], g.shape[1], QImage.Format_Grayscale8))


class FilmView(QGraphicsView):
    """Ctrl+wheel zooms, a double click fits the image again, a plain click picks a point."""

    picked = Signal(float, float)
    hovered = Signal(float, float)

    def __init__(self):
        super().__init__()
        self.setScene(QGraphicsScene(self))
        self.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform)
        self.setTransformationAnchor(QGraphicsView.AnchorUnderMouse)
        self.setStyleSheet("border: none")
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setMouseTracking(True)
        self.fitted = True

    def show_image(self, film: Film, i: int, marks=True):
        scene = self.scene()
        scene.clear()
        pixmap = picture(film.images[i])
        scene.addPixmap(pixmap)
        frame = QPen(QColor("black"), 1)
        frame.setCosmetic(True)
        scene.addRect(QRectF(pixmap.rect()), frame)
        scene.setSceneRect(QRectF(pixmap.rect()))
        if marks:
            size = film.size(i)
            for name, (a, b) in film.lines.get(i, {}).items():
                number = {"needle": film.needle_mm, "dh": size and size[0], "dv": size and size[1]}[name]
                self.dimension(name, a, b, f"{number:.4g}" if number else "")
        if self.fitted:
            self.fit()

    def line(self, name, a, b, width=1.6):
        pen = QPen(QColor(AXES[name]), width)
        pen.setCosmetic(True)
        return self.scene().addLine(*a, *b, pen)

    def dimension(self, name, a, b, text):
        """The line itself with short end bars and its length beside it."""
        self.line(name, a, b)
        (x0, y0), (x1, y1) = a, b
        bar = 0.05 * (abs(x1 - x0) + abs(y1 - y0)) + 3
        for x, y in (a, b):
            self.line(name, (x - bar, y), (x + bar, y)) if name == "dv" else self.line(name, (x, y - bar), (x, y + bar))
        font = QFont(times())
        font.setPixelSize(18)
        item = self.scene().addSimpleText(text, font)
        item.setFlag(item.GraphicsItemFlag.ItemIgnoresTransformations)
        item.setBrush(QColor(AXES[name]))
        item.setPos(QPointF(x1 + bar + 4, y1 - 2 * bar) if name != "dv" else QPointF((x0 + x1) / 2 + bar + 4, y1 + bar))

    def fit(self):
        self.fitted = True
        self.fitInView(self.sceneRect().adjusted(-1, -1, 1, 1), Qt.KeepAspectRatio)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if self.fitted:
            self.fit()

    def wheelEvent(self, event):
        if event.modifiers() & Qt.ControlModifier:
            self.fitted = False
            k = 1.2 if event.angleDelta().y() > 0 else 1 / 1.2
            self.scale(k, k)

    def mouseDoubleClickEvent(self, event):
        self.fit()

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            p = self.mapToScene(event.position().toPoint())
            self.picked.emit(p.x(), p.y())

    def mouseMoveEvent(self, event):
        p = self.mapToScene(event.position().toPoint())
        self.hovered.emit(p.x(), p.y())
