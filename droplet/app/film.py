"""The picture of the current image, and the strip of thumbnails that moves through the film."""

import numpy as np
from PySide6.QtCore import QPointF, QRectF, Qt, QTimer, Signal
from PySide6.QtGui import QColor, QFont, QImage, QPainter, QPainterPath, QPen, QPixmap
from PySide6.QtWidgets import QGraphicsScene, QGraphicsView, QWidget

from ..project import Film, grey
from .look import AXES, BACK, CARD, CORAL, EDGE, SKY, SOFT, TEXT


def picture(path) -> QPixmap:
    """The grey image in a slightly cool tint, so that it does not glare on the dark page."""
    g = grey(path).astype(float)[..., None] / 255
    rgb = np.array([9, 13, 18]) + g * (np.array([214, 230, 243]) - np.array([9, 13, 18]))
    rgb = np.ascontiguousarray(rgb.round().astype("uint8"))
    return QPixmap.fromImage(QImage(rgb.data, rgb.shape[1], rgb.shape[0], rgb.shape[1] * 3, QImage.Format_RGB888))


def rounded(p: QPainter, rect: QRectF, radius, outside):
    """Paint the corners of rect over, which leaves a rounded picture."""
    path = QPainterPath()
    path.addRect(rect.adjusted(-4, -4, 4, 4))
    hole = QPainterPath()
    hole.addRoundedRect(rect, radius, radius)
    p.fillPath(path - hole, QColor(outside))


class FilmView(QGraphicsView):
    """Ctrl+wheel zooms, Ctrl+drag pans, a plain click picks a point."""

    picked = Signal(float, float)
    hovered = Signal(float, float)

    def __init__(self, surface=CARD):
        super().__init__()
        self.surface = surface
        self.setScene(QGraphicsScene(self))
        self.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform)
        self.setTransformationAnchor(QGraphicsView.AnchorUnderMouse)
        self.setBackgroundBrush(QColor(surface))
        self.setStyleSheet("border: none")
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setMouseTracking(True)
        self.fitted = True
        self.caption = ""

    def show_image(self, film: Film, i: int, marks=True):
        scene = self.scene()
        scene.clear()
        pixmap = picture(film.images[i])
        scene.addPixmap(pixmap)
        scene.setSceneRect(QRectF(pixmap.rect()))
        self.caption = f"{film.time(i):+.2f} ms"
        if marks:
            size = film.size(i)
            for name, (a, b) in film.lines.get(i, {}).items():
                number = {"needle": film.needle_mm, "dh": size and size[0], "dv": size and size[1]}[name]
                self.dimension(name, a, b, f"{number:.2f} mm" if number else "")
        if self.fitted:
            self.fit()
        self.viewport().update()

    def line(self, name, a, b, width=2.0):
        pen = QPen(QColor(AXES[name]), width)
        pen.setCosmetic(True)
        pen.setCapStyle(Qt.RoundCap)
        return self.scene().addLine(*a, *b, pen)

    def dimension(self, name, a, b, text):
        """A line outside the body with end marks and its length, as on a drawing."""
        (x0, y0), (x1, y1) = a, b
        body = self.scene().sceneRect()
        if name == "dv":
            across = max(abs(q[0] - p[0]) for p, q in [(a, b)])
            x = min(x0 + across + 0.62 * abs(y1 - y0) + 14, body.right() - 90)
            self.line(name, (x, y0), (x, y1))
            for y in (y0, y1):
                self.line(name, (x0, y), (x + 7, y), 0.8)
            at = QPointF(x + 12, (y0 + y1) / 2 - 11)
        else:
            y = y0 if name == "needle" else y0 + 0.62 * abs(x1 - x0) + 14
            self.line(name, (x0, y), (x1, y))
            if name == "dh":
                for x in (x0, x1):
                    self.line(name, (x, y0), (x, y + 7), 0.8)
            at = QPointF(x1 + 12, y - 11) if name == "needle" else QPointF((x0 + x1) / 2 - 32, y + 8)
        if text:
            font = QFont(self.font())
            font.setPixelSize(16)
            font.setWeight(QFont.DemiBold)
            item = self.scene().addSimpleText(text, font)
            item.setPos(at)
            box = item.sceneBoundingRect().adjusted(-7, -3, 7, 3)
            path = QPainterPath()
            path.addRoundedRect(box, 6, 6)
            item.setBrush(QColor("#0b1015"))
            back = self.scene().addPath(path, QPen(Qt.NoPen), QColor(AXES[name]))
            item.setZValue(2)
            back.setZValue(1)

    def drawForeground(self, painter, rect):
        painter.save()
        painter.resetTransform()
        painter.setRenderHint(QPainter.Antialiasing)
        shown = self.mapFromScene(self.sceneRect()).boundingRect().intersected(self.viewport().rect())
        rounded(painter, QRectF(shown).adjusted(1, 1, -1, -1), 9, self.surface)
        if self.caption:
            font = QFont(self.font())
            font.setPixelSize(13)
            font.setWeight(QFont.DemiBold)
            painter.setFont(font)
            box = QRectF(shown.left() + 12, shown.top() + 12, painter.fontMetrics().horizontalAdvance(self.caption) + 18, 25)
            painter.setPen(Qt.NoPen)
            painter.setBrush(QColor(11, 16, 21, 215))
            painter.drawRoundedRect(box, 6, 6)
            painter.setPen(QColor(TEXT))
            painter.drawText(box, Qt.AlignCenter, self.caption)
        painter.restore()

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

    def mouseDoubleClickEvent(self, event):
        self.fit()

    def mousePressEvent(self, event):
        if event.modifiers() & Qt.ControlModifier:
            self.fitted = False
            self.setDragMode(QGraphicsView.ScrollHandDrag)
        elif event.button() == Qt.LeftButton:
            p = self.mapToScene(event.position().toPoint())
            self.picked.emit(p.x(), p.y())
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        p = self.mapToScene(event.position().toPoint())
        self.hovered.emit(p.x(), p.y())
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        super().mouseReleaseEvent(event)
        self.setDragMode(QGraphicsView.NoDrag)


class FilmStrip(QWidget):
    """Thumbnails over the whole film. Click or drag to move, `play` runs through it."""

    moved = Signal(int)
    played = Signal(bool)

    def __init__(self, height=78):
        super().__init__()
        self.setFixedHeight(height)
        self.setCursor(Qt.PointingHandCursor)
        self.film: Film | None = None
        self.i = 0
        self.back: QPixmap | None = None
        self.timer = QTimer(self, interval=50)
        self.timer.timeout.connect(self.step)

    def set_film(self, film: Film | None):
        self.stop()
        self.film, self.back, self.i = film, None, 0
        self.update()

    def go(self, i):
        if self.film:
            self.i = int(np.clip(i, 0, len(self.film.images) - 1))
            self.update()
            self.moved.emit(self.i)

    def play(self):
        if self.film and not self.timer.isActive():
            if self.i == len(self.film.images) - 1:
                self.go(0)
            self.timer.start()
            self.played.emit(True)

    def stop(self):
        if self.timer.isActive():
            self.timer.stop()
            self.played.emit(False)

    def toggle(self):
        self.stop() if self.timer.isActive() else self.play()

    def step(self):
        self.go(self.i + 1)
        if self.i == len(self.film.images) - 1:
            self.stop()

    # ---- drawing

    def resizeEvent(self, event):
        self.back = None

    def _tiles(self) -> QPixmap:
        """The row of thumbnails; each shows the lower, square part of an image."""
        ratio = self.devicePixelRatioF()
        h = self.height() - 18
        n = max(int(self.width() / h), 1)
        width = self.width() / n
        out = QPixmap(int(self.width() * ratio), int(self.height() * ratio))
        out.setDevicePixelRatio(ratio)
        out.fill(QColor(BACK))
        p = QPainter(out)
        p.setRenderHints(QPainter.SmoothPixmapTransform | QPainter.Antialiasing)
        last = len(self.film.images) - 1
        for k in range(n):
            image = picture(self.film.images[round((k + 0.5) / n * last)])
            side = min(image.width(), image.height())
            crop = side * 0.94
            source = QRectF((image.width() - crop) / 2, image.height() - crop, crop, crop * h / width)
            source.moveBottom(image.height())
            p.drawPixmap(QRectF(k * width, 0, width + 0.5, h), image, source)
        rounded(p, QRectF(0, 0, self.width(), h), 8, BACK)
        p.end()
        return out

    def x_of(self, i):
        return (i + 0.5) / len(self.film.images) * self.width()

    def paintEvent(self, event):
        if self.film is None:
            return
        if self.back is None:
            self.back = self._tiles()
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.drawPixmap(0, 0, self.back)
        h = self.height() - 18
        x = self.x_of(self.i)
        p.fillRect(QRectF(x, 0, self.width() - x, h), QColor(11, 16, 21, 130))
        font = QFont(self.font())
        font.setPixelSize(11)
        p.setFont(font)
        touch = self.x_of(self.film.touch)
        p.setPen(QPen(QColor(CORAL), 1.4))
        p.drawLine(QPointF(touch, 0), QPointF(touch, h))
        p.setPen(QColor(SOFT))
        end = self.film.time(len(self.film.images) - 1)
        for ms in range(int(np.ceil(self.film.time(0))), int(end) + 1, 2 if end < 20 else 5):
            at = self.x_of(ms * self.film.fps / 1000 + self.film.touch)
            if 14 < at < self.width() - 20:
                p.drawText(QRectF(at - 30, h + 3, 60, 14), Qt.AlignCenter, f"{ms} ms" if ms else "contact")
        p.setPen(QPen(QColor(EDGE), 1))
        p.setBrush(Qt.NoBrush)
        p.drawRoundedRect(QRectF(0.5, 0.5, self.width() - 1, h - 1), 8, 8)
        p.setPen(QPen(QColor(SKY), 2.4))
        p.drawLine(QPointF(x, 0), QPointF(x, h))
        p.setBrush(QColor(SKY))
        p.setPen(Qt.NoPen)
        p.drawEllipse(QPointF(x, h), 4.5, 4.5)

    def mousePressEvent(self, event):
        self.stop()
        self.mouseMoveEvent(event)

    def mouseMoveEvent(self, event):
        if self.film and event.buttons() & Qt.LeftButton:
            self.go(int(event.position().x() / self.width() * len(self.film.images)))
