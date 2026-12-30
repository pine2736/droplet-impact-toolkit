"""Step 3: the force of one impact beside its film, the two peaks, and corrections by hand."""

import numpy as np
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import QDoubleSpinBox, QFileDialog, QWidget

from .film import FilmView
from .look import BLUE, GREEN, GREY, ORANGE, RED, Choice, Plot, Transport, button, column, label, panel, row

PICKS = {"contact": "Contact", "peak 1": "Peak 1", "peak 2": "Peak 2"}


class ForcePage(QWidget):
    title = "Force"

    def __init__(self, window):
        super().__init__()
        self.window_, self.run, self.film, self.now, self.back, self.target = window, None, None, None, None, None
        self.runs = Choice(240)
        self.runs.currentIndexChanged.connect(self.show_run)
        self.next = button("Next drop", lambda: self.change(self.run.choose, self.run.drop + 1))
        self.condition, self.result = label(), label()
        self.view, self.plot, self.strip = FilmView(), Plot(), Transport()
        self.plot.mpl_connect("button_press_event", self.click)
        self.plot.mpl_connect("draw_event", self._drawn)
        self.strip.moved.connect(self.follow)
        self.cutoff = QDoubleSpinBox(minimum=100, maximum=50000, value=2000, decimals=0, singleStep=250, suffix=" Hz")
        self.sigma = QDoubleSpinBox(minimum=0, maximum=100, value=0, decimals=1, suffix=" samples")
        for w in (self.cutoff, self.sigma):
            w.valueChanged.connect(self.refilter)
        self.targets = {k: button(text, lambda _=False, k=k: self.aim(k), check=True) for k, text in PICKS.items()}
        self.done = button("Checked", self.check, check=True)
        self.left = QWidget()
        self.left.setLayout(column(panel("a", "High-speed film", self.view), self.strip))
        both = row(gap=24)
        both.addWidget(self.left, 4)
        both.addLayout(panel("b", self.result, self.plot), 6)
        self.setLayout(column(both, row(
            self.runs, self.next, self.condition, 1, label("Low-pass"), self.cutoff, label("Gaussian"), self.sigma), row(
            label("Move"), *self.targets.values(), button("Undo", self.reset), 1, self.done)))
        for key, step in (("Left", -1), ("Right", 1)):
            QShortcut(QKeySequence(f"Shift+{key}"), self, lambda s=step: self.nudge(s))

    # ---- choosing a run

    def set_project(self, project):
        self.runs.blockSignals(True)
        self.runs.clear()
        self.runs.addItems([r.name for r in project.runs])
        first = next((k for k, r in enumerate(project.runs) if project.film_of(r)), 0)
        self.runs.setCurrentIndex(first)
        self.runs.blockSignals(False)
        self.setEnabled(bool(project.runs))
        self.show_run()

    def show_run(self, *_):
        project = self.window_.project
        if not project or not project.runs:
            return
        self.run = project.runs[max(self.runs.currentIndex(), 0)]
        i = self.run.record.impact
        self.condition.setText(f"<i>We</i> = {i.weber:.1f}, &nbsp;<i>U</i><sub>0</sub> = {i.u:g} m/s, &nbsp;<i>D</i><sub>0</sub> = {i.d * 1000:g} mm")
        for w, v in ((self.cutoff, self.run.cutoff), (self.sigma, self.run.sigma)):
            w.blockSignals(True)
            w.setValue(v)
            w.blockSignals(False)
        self.next.setVisible(len(self.run.impacts) > 1)
        self.film, self.now = project.film_of(self.run), None
        self.left.setVisible(self.film is not None)
        self.strip.set_film(self.film)
        if self.film:
            self.view.show_image(self.film, self.film.index(self.run.peaks[1].t * 1000 if self.run.peaks[1] else 0), marks=False)
        self.done.setChecked(self.run.checked)
        self.draw()

    def check(self):
        if self.run:
            self.run.checked = self.done.isChecked()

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
        self.window_.say(f"{PICKS[name]}: click in the plot, or Shift+←/→ by one sample." if self.target else "")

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
        tr, values = self.run.trace, self.run.row() or {}
        ms, f = tr.t * 1000, tr.force * 1000
        ax = self.ax = self.plot.axes()
        ax.plot(ms, tr.raw * 1000, color=GREY, lw=0.4, alpha=0.6, label="raw")
        ax.plot(ms, f, color=BLUE, label="filtered")
        ax.axvline(0, color=GREY, lw=0.8, ls=":")
        for k, (p, c, marker) in enumerate(zip(self.run.peaks, (RED, ORANGE), "os"), 1):
            if p:
                ax.plot(p.t * 1000, p.f * 1000, marker, ms=6.5, mfc="white", mec=c, zorder=4)
                ax.annotate(rf"$F_{k}^*={values[f'F{k}*']:.2f}$", (p.t * 1000, p.f * 1000), (9, 5), textcoords="offset points", color=c)
        ax.set(xlabel=r"$t$ (ms)", ylabel=r"$F$ (mN)", xlim=(max(ms[0], -2), ms[-1]))
        top = max((tr.raw * 1000).max(), f.max())
        ax.set_ylim(min(-0.08 * top, 1.1 * f.min()), 1.12 * top)
        ax.legend(loc="upper right")
        self.present = ax.axvline(0, color=GREEN, lw=1.2, animated=True)
        ax.locator_params(nbins=5)
        self.plot.draw_idle()
        self.result.setText(", &nbsp; ".join(f"<i>F</i><sub>{k}</sub> = {p.f * 1000:.2f} mN" if p else f"no <i>F</i><sub>{k}</sub>"
                                            for k, p in enumerate(self.run.peaks, 1)))

    def _drawn(self, _):
        self.back = self.plot.copy_from_bbox(self.plot.figure.bbox)
        self.paint_present(blit=False)  # the canvas is about to be shown anyway

    def paint_present(self, blit=True):
        """The line at the time of the film, over the picture of the rest."""
        if self.back is None or self.run is None:
            return
        self.plot.restore_region(self.back)
        if self.now is not None:
            self.present.set_xdata([self.now, self.now])
            self.ax.draw_artist(self.present)
        if blit:
            self.plot.blit(self.plot.figure.bbox)

    def follow(self, i):
        if self.film:
            self.view.show_image(self.film, i, marks=False)
            self.now = float(np.clip(self.film.time(i), *self.ax.get_xlim()))
            self.paint_present()

    def export(self):
        path, _ = QFileDialog.getSaveFileName(self, "Save", "summary.xlsx", "Excel (*.xlsx)")
        if path:
            self.window_.project.write_forces(path)
            self.window_.say(f"Saved {path}")
