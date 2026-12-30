"""Colours, style sheet and the small parts every page is built from."""

import matplotlib as mpl
from matplotlib import font_manager
from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg
from matplotlib.figure import Figure
from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QFontDatabase, QIcon, QPainter, QPalette, QPen, QPixmap, QPolygonF
from PySide6.QtWidgets import QComboBox, QFrame, QHBoxLayout, QLabel, QPushButton, QSizePolicy, QVBoxLayout

BACK, SIDE, CARD, RAISED, EDGE = "#0f151b", "#0b1015", "#172029", "#212d38", "#2b3946"
TEXT, SOFT, FAINT = "#e9f0f6", "#93a4b4", "#5b6b7a"
SKY, CORAL, AMBER, MINT, LILAC = "#57b6ff", "#ff7d6b", "#ffc454", "#5ed8ab", "#b79cff"
FLUID_COLOURS = [SKY, AMBER, LILAC, MINT, CORAL, "#f08bc0"]
AXES = {"dh": CORAL, "dv": AMBER, "needle": MINT}

SHEET = f"""
QWidget {{ color: {TEXT}; }}
QMainWindow, QWidget#page {{ background: {BACK}; }}
QWidget#side {{ background: {SIDE}; }}
QFrame#card {{ background: {CARD}; border: 1px solid {EDGE}; border-radius: 12px; }}
QLabel {{ background: transparent; }}
QLabel[soft="true"] {{ color: {SOFT}; }}
QPushButton {{ background: {RAISED}; border: 1px solid {EDGE}; border-radius: 7px; padding: 7px 13px; }}
QPushButton:hover {{ border-color: {SKY}; }}
QPushButton:checked {{ background: #1d3a52; border-color: {SKY}; color: {SKY}; }}
QPushButton:disabled {{ color: {FAINT}; }}
QPushButton[main="true"] {{ background: {SKY}; border-color: {SKY}; color: #06131f; font-weight: 600; }}
QPushButton[main="true"]:hover {{ background: #7cc7ff; }}
QPushButton[nav="true"] {{ background: transparent; border: none; text-align: left; padding: 11px 14px; color: {SOFT}; }}
QPushButton[nav="true"]:hover {{ color: {TEXT}; }}
QPushButton[nav="true"]:checked {{ background: {RAISED}; color: {TEXT}; font-weight: 600; }}
QComboBox, QDoubleSpinBox, QSpinBox {{ background: {RAISED}; border: 1px solid {EDGE}; border-radius: 7px; padding: 6px 10px;
    selection-background-color: {SKY}; selection-color: #06131f; }}
QComboBox:hover, QDoubleSpinBox:hover, QSpinBox:hover {{ border-color: {SKY}; }}
QComboBox::drop-down {{ border: none; width: 22px; }}
QComboBox QAbstractItemView {{ background: {RAISED}; border: 1px solid {EDGE}; selection-background-color: #1d3a52; }}
QDoubleSpinBox::up-button, QDoubleSpinBox::down-button, QSpinBox::up-button, QSpinBox::down-button {{ width: 0; border: none; }}
QTableWidget {{ background: transparent; border: none; gridline-color: {EDGE}; }}
QTableWidget::item {{ padding: 4px 8px; }}
QTableWidget::item:selected {{ background: #1d3a52; color: {TEXT}; }}
QHeaderView::section {{ background: transparent; color: {SOFT}; border: none; border-bottom: 1px solid {EDGE}; padding: 6px 8px; }}
QToolTip {{ background: {RAISED}; color: {TEXT}; border: 1px solid {EDGE}; }}
"""


def style(app):
    app.setStyle("Fusion")
    p = QPalette()
    for role, c in ((QPalette.Window, BACK), (QPalette.Base, CARD), (QPalette.Button, RAISED), (QPalette.Highlight, SKY),
                    (QPalette.WindowText, TEXT), (QPalette.Text, TEXT), (QPalette.ButtonText, TEXT)):
        p.setColor(role, QColor(c))
    app.setPalette(p)
    here = set(QFontDatabase.families())
    family = next((f for f in ("Inter", "Segoe UI", "SF Pro Text", "Helvetica Neue", "Noto Sans") if f in here), None)
    font = QFont(family) if family else app.font()
    font.setPixelSize(13)
    app.setFont(font)
    app.setStyleSheet(SHEET)
    known = {f.name for f in font_manager.fontManager.ttflist}
    mpl.rcParams.update({
        "font.family": "sans-serif", "font.sans-serif": [family if family in known else "DejaVu Sans"], "font.size": 9,
        "mathtext.fontset": "custom", "mathtext.rm": "sans", "mathtext.it": "sans:italic", "mathtext.fallback": "stixsans",
        "text.color": TEXT, "axes.labelcolor": SOFT, "xtick.color": SOFT, "ytick.color": SOFT, "axes.edgecolor": EDGE,
        "axes.facecolor": CARD, "figure.facecolor": CARD, "axes.spines.top": False, "axes.spines.right": False,
        "axes.grid": True, "grid.color": "#22303b", "grid.linewidth": 0.8, "axes.axisbelow": True, "xtick.major.size": 0,
        "ytick.major.size": 0, "xtick.minor.size": 0, "ytick.minor.size": 0, "legend.frameon": False, "axes.unicode_minus": True,
    })


class Choice(QComboBox):
    """Drop-down as wide as its longest entry, with its own arrow (a style sheet removes the native one)."""

    def __init__(self, width=0):
        super().__init__()
        self.setSizeAdjustPolicy(QComboBox.AdjustToContents)
        self.setMinimumWidth(width)
        self.setCursor(Qt.PointingHandCursor)

    def paintEvent(self, event):
        super().paintEvent(event)
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(QPen(QColor(SOFT), 1.7, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
        x, y = self.width() - 17, self.height() / 2
        p.drawPolyline(QPolygonF([QPointF(x - 4, y - 2), QPointF(x, y + 2), QPointF(x + 4, y - 2)]))


def label(text="", size=13, colour=TEXT, bold=False):
    w = QLabel(text)
    w.setStyleSheet(f"font-size: {size}px; color: {colour}; font-weight: {600 if bold else 400};")
    return w


def button(text, slot, main=False, check=False):
    b = QPushButton(text)
    b.setCursor(Qt.PointingHandCursor)
    b.setProperty("main", main)
    b.setCheckable(check)
    b.clicked.connect(slot)
    return b


def row(*items, gap=8):
    """Horizontal layout; a number is a stretch."""
    box = QHBoxLayout()
    box.setSpacing(gap)
    box.setContentsMargins(0, 0, 0, 0)
    for w in items:
        if isinstance(w, int):
            box.addStretch(w)
        elif isinstance(w, (QHBoxLayout, QVBoxLayout)):
            box.addLayout(w)
        else:
            box.addWidget(w)
    return box


class Card(QFrame):
    def __init__(self, *items, title=None, margins=(16, 14, 16, 14), gap=10):
        super().__init__(objectName="card")
        self.box = QVBoxLayout(self)
        self.box.setContentsMargins(*margins)
        self.box.setSpacing(gap)
        if title:
            self.box.addWidget(label(title, 12, SOFT))
        for w in items:
            self.box.addLayout(w) if isinstance(w, (QHBoxLayout, QVBoxLayout)) else self.box.addWidget(w)


class Value(QLabel):
    """A number with its unit, the number large."""

    def __init__(self, size=30, colour=TEXT):
        super().__init__("–")
        self.size, self.colour = size, colour
        self.show_value(None)

    def show_value(self, number, unit=""):
        self.setText(f'<span style="font-size:{self.size}px; font-weight:600; color:{self.colour if number else FAINT}">{number or "–"}</span>'
                     f'<span style="font-size:{max(self.size // 2, 12)}px; color:{SOFT}">&nbsp;{unit if number else ""}</span>')


class Plot(FigureCanvasQTAgg):
    def __init__(self, height=None):
        super().__init__(Figure(layout="constrained"))
        self.setPalette(QPalette(QColor(CARD)))  # shows as a hairline at fractional screen scales
        self.figure.get_layout_engine().set(w_pad=0.03, h_pad=0.03)
        if height:
            self.setFixedHeight(height)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)


def play_icon(playing, colour="#06131f"):
    pixmap = QPixmap(48, 48)
    pixmap.fill(Qt.transparent)
    p = QPainter(pixmap)
    p.setRenderHint(QPainter.Antialiasing)
    p.setPen(Qt.NoPen)
    p.setBrush(QColor(colour))
    if playing:
        p.drawRoundedRect(QRectF(11, 8, 9, 32), 2, 2)
        p.drawRoundedRect(QRectF(28, 8, 9, 32), 2, 2)
    else:
        p.drawPolygon(QPolygonF([QPointF(13, 7), QPointF(41, 24), QPointF(13, 41)]))
    p.end()
    return QIcon(pixmap)
