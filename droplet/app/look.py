"""One style for the window and its plots: Times on white, thin black frames, inward ticks."""

import matplotlib as mpl
from matplotlib import font_manager
from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg
from matplotlib.colors import to_hex, to_rgb
from matplotlib.figure import Figure
from PySide6.QtCore import QPointF, QRectF, Qt, Signal
from PySide6.QtGui import QColor, QFont, QIcon, QPainter, QPalette, QPen, QPixmap, QPolygonF
from PySide6.QtWidgets import QComboBox, QGridLayout, QHBoxLayout, QLabel, QPushButton, QSizePolicy, QSlider, QVBoxLayout, QWidget

BLUE, ORANGE, GREEN, RED, NAVY, PURPLE, GREY = "#4c72b0", "#dd8452", "#55a868", "#c44e52", "#0d57a1", "#8172b3", "#8c8c8c"
FLUID_COLOURS = [BLUE, ORANGE, GREEN, RED, PURPLE, NAVY]
MARKERS = "os^Dos"
AXES = {"dh": RED, "dv": BLUE, "needle": ORANGE}
SHEET = f"""
QWidget {{ background: white; color: black; }}
QPushButton, QComboBox, QDoubleSpinBox, QSpinBox {{ border: 1px solid #8c8c8c; padding: 4px 12px; }}
QComboBox, QDoubleSpinBox, QSpinBox {{ padding: 4px 6px; selection-background-color: {BLUE}; }}
QPushButton:hover, QComboBox:hover, QDoubleSpinBox:hover, QSpinBox:hover {{ border-color: black; }}
QPushButton:checked {{ border-color: {BLUE}; color: {BLUE}; }}
QPushButton:disabled {{ color: #aaa; border-color: #ddd; }}
QPushButton[tab="true"] {{ border: none; border-bottom: 1px solid white; padding: 6px 2px; margin-right: 22px; color: #8c8c8c; }}
QPushButton[tab="true"]:hover {{ color: black; }}
QPushButton[tab="true"]:checked {{ border-bottom: 1px solid black; color: black; }}
QDoubleSpinBox::up-button, QDoubleSpinBox::down-button, QSpinBox::up-button, QSpinBox::down-button {{ width: 0; }}
QComboBox::drop-down {{ border: none; width: 22px; }}
QComboBox QAbstractItemView {{ border: 1px solid #8c8c8c; selection-background-color: #dbe3ef; selection-color: black; }}
QTableWidget {{ border: none; border-top: 1px solid black; border-bottom: 1px solid black; }}
QHeaderView::section {{ background: white; border: none; border-bottom: 1px solid black; padding: 4px 6px; }}
QSlider::groove:horizontal {{ height: 1px; background: black; }}
QSlider::handle:horizontal {{ width: 12px; height: 12px; margin: -7px 0; border: 1px solid black; border-radius: 7px; background: white; }}
"""


def style(app):
    app.setStyle("Fusion")
    p = QPalette()
    for role, c in ((QPalette.Window, "white"), (QPalette.Base, "white"), (QPalette.Button, "white"), (QPalette.Highlight, BLUE),
                    (QPalette.WindowText, "black"), (QPalette.Text, "black"), (QPalette.ButtonText, "black")):
        p.setColor(role, QColor(c))
    app.setPalette(p)
    font = QFont(times())
    font.setPixelSize(17)
    app.setFont(font)
    # a desktop theme sets its own font for buttons and labels, which only the style sheet overrides
    app.setStyleSheet(SHEET + f'QWidget {{ font-family: "{font.family()}"; font-size: 17px; }}')
    plot_style()


def times() -> str:
    known = {f.name for f in font_manager.fontManager.ttflist}
    return next((f for f in ("Times New Roman", "Nimbus Roman", "Liberation Serif") if f in known), "STIXGeneral")


def plot_style(size=12.75):
    """The plots in the letters of the window: 17 px at 96 dots per inch."""
    name = times()
    mpl.rcParams.update({
        "figure.dpi": 96, "font.family": name, "font.size": size, "mathtext.fontset": "custom", "mathtext.rm": name,
        "mathtext.it": f"{name}:italic", "mathtext.bf": f"{name}:bold", "mathtext.fallback": "stix", "axes.labelsize": size, "xtick.labelsize": size, "ytick.labelsize": size,
        "legend.fontsize": size, "axes.linewidth": 0.7, "xtick.direction": "in", "ytick.direction": "in", "xtick.major.width": 0.7,
        "ytick.major.width": 0.7, "xtick.major.size": 3.3, "ytick.major.size": 3.3, "lines.linewidth": 1.2, "lines.markersize": 5,
        "lines.markeredgewidth": 1.2, "legend.frameon": False, "axes.grid": False, "savefig.dpi": 300,
    })


def shades(colour, n):
    """n steps of one colour, light to dark, for an ordered parameter."""
    c = to_rgb(colour)
    out = []
    for k in range(n):
        s = k / max(n - 1, 1)
        out.append(to_hex([v + (1 - v) * 0.62 * (1 - 2 * s) if s < 0.5 else v * (1 - 0.55 * (2 * s - 1)) for v in c]))
    return out


def label(text=""):
    return QLabel(text)


def panel(letter, title, body):
    """A panel as in a paper: (a) at the left, a short title over the middle, the framed picture below."""
    head = QGridLayout()
    head.addWidget(label(f"(<i>{letter}</i>)"), 0, 0, Qt.AlignLeft)
    head.addWidget(title if isinstance(title, QLabel) else label(title), 0, 0, Qt.AlignHCenter)
    box = QVBoxLayout()
    box.setSpacing(4)
    box.addLayout(head)
    box.addWidget(body, 1)
    return box


def button(text, slot, check=False, tab=False):
    b = QPushButton(text)
    b.setCheckable(check)
    b.setProperty("tab", tab)
    b.clicked.connect(slot)
    return b


def row(*items, gap=8):
    """Horizontal layout; a number is a stretch."""
    box = QHBoxLayout()
    box.setSpacing(gap)
    for w in items:
        if isinstance(w, int):
            box.addStretch(w)
        else:
            box.addLayout(w) if isinstance(w, (QHBoxLayout, QVBoxLayout)) else box.addWidget(w)
    return box


def column(*items, gap=10, margins=(0, 0, 0, 0)):
    """Vertical layout; the first item takes the free height."""
    box = QVBoxLayout()
    box.setSpacing(gap)
    box.setContentsMargins(*margins)
    for k, w in enumerate(items):
        box.addLayout(w, k == 0) if isinstance(w, (QHBoxLayout, QVBoxLayout)) else box.addWidget(w, k == 0)
    return box


class Choice(QComboBox):
    """Drop-down with a plain arrow (a style sheet removes the native one)."""

    def __init__(self, width=0):
        super().__init__()
        self.setSizeAdjustPolicy(QComboBox.AdjustToContents)
        self.setMinimumWidth(width)

    def paintEvent(self, event):
        super().paintEvent(event)
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(QPen(QColor("black"), 1.1))
        x, y = self.width() - 13, self.height() / 2
        p.drawPolyline(QPolygonF([QPointF(x - 4, y - 2), QPointF(x, y + 2), QPointF(x + 4, y - 2)]))


class Plot(FigureCanvasQTAgg):
    def __init__(self):
        super().__init__(Figure(layout="constrained", facecolor="white"))
        self.figure.get_layout_engine().set(w_pad=0.02, h_pad=0.02)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)

    def axes(self):
        self.figure.clear()
        return self.figure.add_subplot()


class Transport(QWidget):
    """Play button, slider and time of a film."""

    moved = Signal(int)

    def __init__(self):
        super().__init__()
        self.film, self.i = None, 0
        self.timer = self.startTimer(50)
        self.running = False
        self.play_button = button("", self.toggle)
        self.play_button.setFixedWidth(34)
        self.slider = QSlider(Qt.Horizontal)
        self.slider.valueChanged.connect(self._slid)
        self.clock = label()
        self.clock.setFixedWidth(84)
        self.clock.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        box = row(self.play_button, self.slider, self.clock, gap=10)
        box.setContentsMargins(0, 0, 0, 0)
        self.setLayout(box)
        self.run(False)

    def set_film(self, film):
        self.run(False)
        self.film, self.i = film, 0
        self.slider.blockSignals(True)
        self.slider.setRange(0, len(film.images) - 1 if film else 0)
        self.slider.setValue(0)
        self.slider.blockSignals(False)
        self.show_time()

    def show_time(self):
        self.clock.setText(f"{self.film.time(self.i):+.2f} ms".replace("-", "−") if self.film else "")

    def go(self, i):
        if self.film:
            i = min(max(int(i), 0), len(self.film.images) - 1)
            self.slider.blockSignals(True)
            self.slider.setValue(i)
            self.slider.blockSignals(False)
            self._slid(i)

    def _slid(self, i):
        self.i = i
        self.show_time()
        self.moved.emit(i)

    def run(self, on):
        self.running = on
        self.play_button.setIcon(_icon(on))

    def toggle(self):
        if self.film:
            if not self.running and self.i == len(self.film.images) - 1:
                self.go(0)
            self.run(not self.running)

    def timerEvent(self, _):
        if self.running:
            self.go(self.i + 1)
            if self.i == len(self.film.images) - 1:
                self.run(False)


def _icon(playing):
    pixmap = QPixmap(32, 32)
    pixmap.fill(Qt.transparent)
    p = QPainter(pixmap)
    p.setRenderHint(QPainter.Antialiasing)
    p.setPen(Qt.NoPen)
    p.setBrush(QColor("black"))
    if playing:
        p.drawRect(QRectF(8, 6, 5, 20))
        p.drawRect(QRectF(19, 6, 5, 20))
    else:
        p.drawPolygon(QPolygonF([QPointF(9, 5), QPointF(27, 16), QPointF(9, 27)]))
    p.end()
    return QIcon(pixmap)
