"""Step 3: the force of one impact beside its film, the two peaks, and corrections by hand."""

import numpy as np
from matplotlib.collections import PolyCollection
from PySide6.QtCore import QRectF
from PySide6.QtGui import QColor, QKeySequence, QPainter, QPixmap, QShortcut
from PySide6.QtWidgets import QDoubleSpinBox, QFileDialog, QHBoxLayout, QLabel, QVBoxLayout, QWidget

from .film import FilmStrip, FilmView, picture, rounded
from .look import AMBER, CARD, CORAL, FAINT, MINT, SKY, SOFT, TEXT, Card, Choice, Plot, Value, button, label, play_icon, row

PICKS = {"contact": ("Contact", MINT), "peak 1": ("Peak 1", CORAL), "peak 2": ("Peak 2", AMBER)}


class PeakCard(Card):
    """A peak in numbers, with what the drop looks like at that moment."""

    def __init__(self, title, colour):
        self.image = QLabel()
        self.image.setFixedSize(104, 104)
        self.force, self.scaled, self.time = Value(28, colour), label("", 13, SOFT), label("", 13, SOFT)
        text = QVBoxLayout()
        text.setSpacing(2)
        for w in (label(title, 12, SOFT), self.force, self.scaled, self.time):
            text.addWidget(w)
        text.addStretch(1)
        super().__init__(row(self.image, text, 1, gap=14), margins=(12, 12, 14, 12))
        self.colour, self.lit = colour, False

    def light(self, on):
        """Coloured edge once the film has passed the peak."""
        if on != self.lit:
            self.lit = on
            self.setStyleSheet(f"QFrame#card {{ border-color: {self.colour}; }}" if on else "")

    def show_peak(self, peak, values, film):
        self.force.show_value(f"{peak.f * 1000:.2f}" if peak else None, "mN")
        self.scaled.setText(f"<i>F</i>* = {values[0]:.3f}" if peak else "no distinct peak")
        self.time.setText(f"{peak.t * 1000:.2f} ms  ·  <i>t</i>/<i>τ</i><sub>γ</sub> = {values[1]:.3f}" if peak else "")
        self.image.setVisible(film is not None)
        if film is None:
            return
        ratio = self.devicePixelRatioF()
        out = QPixmap(int(104 * ratio), int(104 * ratio))
        out.setDevicePixelRatio(ratio)
        out.fill(QColor("#0b1015"))
        if peak:
            source = picture(film.images[film.index(peak.t * 1000)])
            side = min(source.width(), source.height()) * 0.8
            p = QPainter(out)
            p.setRenderHints(QPainter.SmoothPixmapTransform | QPainter.Antialiasing)
            p.drawPixmap(QRectF(0, 0, 104, 104), source, QRectF((source.width() - side) / 2, source.height() - side, side, side))
            rounded(p, QRectF(0, 0, 104, 104), 8, CARD)
            p.end()
        self.image.setPixmap(out)


class ForcePage(QWidget):
    title, note = "Read the force", "Film and force run together from the moment of contact."

    def __init__(self, window):
        super().__init__(objectName="page")
        self.window_, self.run, self.film = window, None, None
        self.now, self.back, self.moving = None, None, []

        self.runs = Choice(230)
        self.runs.currentIndexChanged.connect(self.show_run)
        self.condition = label("", 13, SOFT)
        self.done = button("Mark as checked", self.check, main=True)
        head = row(self.runs, self.condition, 1, self.done, gap=14)

        self.view = FilmView()
        self.film_card = Card(self.view, margins=(8, 8, 8, 8))
        self.plot = Plot()
        self.plot.mpl_connect("button_press_event", self.click)
        self.plot.mpl_connect("draw_event", self._drawn)
        middle = QHBoxLayout()
        middle.setSpacing(12)
        middle.addWidget(self.film_card, 41)
        middle.addWidget(Card(self.plot, margins=(12, 12, 12, 8)), 59)

        self.strip = FilmStrip()
        self.strip.moved.connect(self.follow)
        self.playing = button("", self.strip.toggle, main=True)
        self.playing.setFixedSize(42, 60)
        self.playing.setIcon(play_icon(False))
        self.strip.played.connect(self._played)

        self.cards = PeakCard("First peak, F₁", CORAL), PeakCard("Second peak, F₂", AMBER)
        self.cutoff = QDoubleSpinBox(minimum=100, maximum=50000, value=2000, decimals=0, singleStep=250, suffix=" Hz")
        self.sigma = QDoubleSpinBox(minimum=0, maximum=100, value=0, decimals=1, suffix=" samples")
        for w in (self.cutoff, self.sigma):
            w.valueChanged.connect(self.refilter)
        self.targets = {k: button(text, lambda _=False, k=k: self.aim(k), check=True) for k, (text, _) in PICKS.items()}
        hand = Card(row(label("Low-pass", 13, SOFT), self.cutoff, label("Gaussian", 13, SOFT), self.sigma, 1),
                    row(label("Move", 13, SOFT), *self.targets.values(), 1),
                    row(label("Click in the plot, or Shift+←/→ by one sample.", 12, FAINT), 1, button("Undo", self.reset)),
                    margins=(14, 12, 14, 12), gap=8)
        bottom = QHBoxLayout()
        bottom.setSpacing(12)
        for w in self.cards:
            bottom.addWidget(w, 1)
        bottom.addWidget(hand, 0)

        box = QVBoxLayout(self)
        box.setContentsMargins(0, 0, 0, 0)
        box.setSpacing(12)
        box.addLayout(head)
        box.addLayout(middle, 1)
        self.transport = QWidget()
        self.transport.setLayout(row(self.playing, self.strip, gap=12))
        box.addWidget(self.transport)
        box.addLayout(bottom)
        self.target = None
        for key, step in (("Left", -1), ("Right", 1)):
            QShortcut(QKeySequence(f"Shift+{key}"), self, lambda s=step: self.nudge(s))

    # ---- choosing a run

    def set_project(self, project):
        self.runs.blockSignals(True)
        self.runs.clear()
        self.runs.addItems([r.name for r in project.runs])
        self.runs.blockSignals(False)
        self.setEnabled(bool(project.runs))
        self.show_run()

    def show_run(self, *_):
        project = self.window_.project
        if not project or not project.runs:
            return
        self.run = project.runs[max(self.runs.currentIndex(), 0)]
        i = self.run.record.impact
        self.condition.setText(f"<b style='color:{TEXT}'>We = {i.weber:.1f}</b> &nbsp;&nbsp; U₀ = {i.u:g} m/s &nbsp;&nbsp; D₀ = {i.d * 1000:g} mm")
        for w, v in ((self.cutoff, self.run.cutoff), (self.sigma, self.run.sigma)):
            w.blockSignals(True)
            w.setValue(v)
            w.blockSignals(False)
        film = project.film_of(self.run)
        self.film_card.setVisible(film is not None)
        self.transport.setVisible(film is not None)
        self.strip.set_film(film)
        self.film, self.now = film, None
        if film:
            self.strip.i = len(film.images) - 1
            self.view.show_image(film, film.index(self.run.peaks[1].t * 1000 if self.run.peaks[1] else 0), marks=False)
        self.show_checked()
        self.draw()

    def show_checked(self):
        self.done.setText("Checked ✓" if self.run.checked else "Mark as checked")
        self.done.setProperty("main", not self.run.checked)
        self.done.style().polish(self.done)

    def check(self):
        if self.run:
            self.run.checked = not self.run.checked
            self.show_checked()

    # ---- corrections

    def refilter(self):
        if self.run:
            self.run.cutoff, self.run.sigma = self.cutoff.value(), self.sigma.value()
            self.change(self.run.analyse)

    def change(self, action, *arguments):
        try:
            action(*arguments)
        except ValueError as e:
            self.window_.say(str(e))
            return
        self.draw()

    def aim(self, name):
        self.target = None if self.target == name else name
        for k, b in self.targets.items():
            b.setChecked(k == self.target)

    def click(self, event):
        if self.run and self.target and event.button == 1 and event.xdata is not None:
            self.change(self.run.set, self.target, self.run.contact + event.xdata / 1000)
        elif self.film and event.xdata is not None:
            self.strip.go(self.film.index(event.xdata))

    def nudge(self, step):
        if self.run and self.target:
            self.change(self.run.nudge, self.target, step)

    def reset(self):
        if self.run:
            self.run.picks.clear()
            self.change(self.run.analyse)

    # ---- drawing

    def draw(self):
        tr, peaks = self.run.trace, self.run.peaks
        fig = self.plot.figure
        fig.clear()
        ax = self.ax = fig.add_subplot()
        ms, f = tr.t * 1000, tr.force * 1000
        ax.plot(ms, tr.raw * 1000, color="#4a5a69", lw=0.7)
        ax.plot(ms, f, color=SKY, lw=1.4, alpha=0.35)
        ax.axvline(0, color=MINT, lw=1, ls=(0, (4, 3)))
        ax.set(xlabel="time after contact (ms)", ylabel="force on the plate (mN)")
        end = min(ms[-1], self.film.time(len(self.film.images) - 1)) if self.film else ms[-1]
        ax.set_xlim(max(ms[0], self.film.time(0)) if self.film else ms[0], end)
        top = max((tr.raw * 1000).max(), f.max())
        ax.set_ylim(-0.08 * top, 1.24 * top)
        ax.annotate("contact", (0, 1.2 * top), (6, 0), textcoords="offset points", color=MINT, va="top")
        # what follows the film: the curve so far, the area under it, the peaks once passed, the present point
        self.fill = PolyCollection([], facecolor=SKY, alpha=0.16, lw=0, animated=True)
        ax.add_collection(self.fill, autolim=False)
        self.curve, = ax.plot([], [], color=SKY, lw=2.4, solid_capstyle="round", animated=True)
        self.point, = ax.plot([], [], "o", ms=9, mfc=TEXT, mec=SKY, mew=2.4, animated=True)
        self.marks = []
        for p, c, name in zip(peaks, (CORAL, AMBER), ("F₁", "F₂")):
            if p:
                dot, = ax.plot(p.t * 1000, p.f * 1000, "o", ms=10, mfc=CARD, mec=c, mew=2.6, animated=True)
                text = ax.annotate(f"{name}  {p.f * 1000:.2f} mN", (p.t * 1000, p.f * 1000), (12, 12), textcoords="offset points",
                                   color=c, fontsize=11, fontweight="semibold", animated=True)
                self.marks.append((p.t * 1000, dot, text))
        self.plot.draw_idle()

        values = self.run.row()
        for k, card in enumerate(self.cards, 1):
            card.light(False)
            card.show_peak(peaks[k - 1], values and (values[f"F{k}*"], values[f"t{k}/τγ"]), self.film)

    def _drawn(self, _):
        self.back = self.plot.copy_from_bbox(self.plot.figure.bbox)
        self.paint_present(blit=False)  # the canvas is about to be shown anyway

    def paint_present(self, blit=True):
        """Redraw only what moves, over the picture of the rest."""
        if self.back is None or self.run is None:
            return
        ms, f = self.run.trace.t * 1000, self.run.trace.force * 1000
        now = ms[-1] if self.now is None else self.now
        past = ms <= now
        self.plot.restore_region(self.back)
        if past.any():
            self.curve.set_data(ms[past], f[past])
            self.fill.set_verts([np.r_[[(ms[0], 0)], np.c_[ms[past], np.clip(f[past], 0, None)], [(ms[past][-1], 0)]]])
            self.ax.draw_artist(self.fill)
            self.ax.draw_artist(self.curve)
        for t, dot, text in self.marks:
            if now >= t:
                self.ax.draw_artist(dot)
                self.ax.draw_artist(text)
        if self.now is not None and past.any():
            self.point.set_data([now], [np.interp(now, ms, f)])
            self.ax.draw_artist(self.point)
        if blit:
            self.plot.blit(self.plot.figure.bbox)

    def follow(self, i):
        """The strip moved: show that image and the force up to it."""
        if self.film:
            self.view.show_image(self.film, i, marks=False)
            self.now = self.film.time(i)
            self.paint_present()
        for peak, card in zip(self.run.peaks, self.cards):
            card.light(peak is not None and self.now is not None and self.now >= peak.t * 1000)

    def _played(self, on):
        self.playing.setIcon(play_icon(on))

    def export(self):
        path, _ = QFileDialog.getSaveFileName(self, "Export", "summary.xlsx", "Excel (*.xlsx)")
        if path:
            self.window_.project.write_forces(path)
            self.window_.say(f"Saved {path}")
