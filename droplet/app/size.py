"""Step 1: the diameter of the falling drop."""

from PySide6.QtWidgets import QDoubleSpinBox, QFileDialog, QHBoxLayout, QVBoxLayout, QWidget

from .film import FilmStrip, FilmView
from .look import AMBER, AXES, CORAL, SOFT, TEXT, Card, Plot, Value, button, label, play_icon, row

HAND = {"needle": "Needle", "dh": "Horizontal", "dv": "Vertical"}


class SizePage(QWidget):
    title, note = "Size the drop", "The needle sets the scale; the outline gives both axes."

    def __init__(self, window):
        super().__init__(objectName="page")
        self.window_, self.film, self.mode, self.start, self.rubber = window, None, None, None, None
        self.view = FilmView()
        self.view.picked.connect(self.pick)
        self.view.hovered.connect(self.preview)
        self.strip = FilmStrip()
        self.strip.moved.connect(self.show_image)
        self.playing = button("", self.strip.toggle, main=True)
        self.playing.setFixedSize(42, 60)
        self.playing.setIcon(play_icon(False))
        self.strip.played.connect(lambda on: self.playing.setIcon(play_icon(on)))

        self.d0, self.dh, self.dv = Value(46), Value(22, CORAL), Value(22, AMBER)
        self.count = label("", 12, SOFT)
        numbers = Card(row(self.d0, 1, self._small("horizontal", self.dh), self._small("vertical", self.dv), gap=26), self.count,
                       title="Equivalent diameter D₀", gap=4)
        self.plot = Plot()
        chart = Card(self.plot, title="Axes of the falling drop", margins=(14, 12, 10, 8), gap=4)

        self.needle = QDoubleSpinBox(minimum=0.001, maximum=50, value=0.41, decimals=3, suffix=" mm")
        self.fps = QDoubleSpinBox(minimum=0.01, maximum=1e6, value=4000, decimals=0, suffix=" fps")
        self.needle.valueChanged.connect(self.rescale)
        self.fps.valueChanged.connect(self.rescale)
        scale = Card(row(label("Needle", 13, SOFT), self.needle, label("Camera", 13, SOFT), self.fps, gap=10))
        self.hand = {k: button(text, lambda _=False, k=k: self.begin(k), check=True) for k, text in HAND.items()}
        actions = Card(row(button("Measure until contact", self.measure_all, main=True), button("This image", self.measure_one), 1,
                           button("Contact is here", self.set_touch)),
                       row(label("Two clicks:", 13, SOFT), *self.hand.values(), 1),
                       row(button("Clear", self.clear), 1, button("Export to Excel…", self.export)))

        right = QVBoxLayout()
        right.setSpacing(12)
        for w in (numbers, chart, scale, actions):
            right.addWidget(w, 1 if w is chart else 0)
        top = QHBoxLayout()
        top.setSpacing(12)
        top.addWidget(Card(self.view, margins=(10, 10, 10, 10)), 58)
        top.addLayout(right, 42)
        box = QVBoxLayout(self)
        box.setContentsMargins(0, 0, 0, 0)
        box.setSpacing(12)
        box.addLayout(top, 1)
        box.addLayout(row(self.playing, self.strip, gap=12))
        box.setStretch(1, 0)

    @staticmethod
    def _small(text, value):
        box = QVBoxLayout()
        box.setSpacing(0)
        box.addWidget(label(text, 12, SOFT))
        box.addWidget(value)
        return box

    # ---- film

    def set_film(self, film):
        self.film = film
        self.strip.set_film(film)
        for w, v in ((self.needle, film.needle_mm), (self.fps, film.fps)):
            w.blockSignals(True)
            w.setValue(v)
            w.blockSignals(False)
        self.strip.go(0)
        self.refresh()

    def show_image(self, i):
        self.cancel()
        self.view.show_image(self.film, i)
        self.numbers()

    def rescale(self):
        if self.film:
            self.film.needle_mm, self.film.fps = self.needle.value(), self.fps.value()
            self.strip.update()
            self.refresh()

    def set_touch(self):
        if self.film:
            self.film.touch = self.strip.i
            self.strip.update()
            self.refresh()

    # ---- measuring

    def measure_one(self):
        self.measure([self.strip.i])

    def measure_all(self):
        self.measure(range(self.film.touch or len(self.film.images)) if self.film else [])

    def measure(self, images):
        failed = 0
        for i in images:
            try:
                self.film.measure(i)
            except ValueError as e:
                failed += 1
                self.window_.say(f"{self.film.images[i].name}: {e}; draw the lines by hand")
        if self.film and not failed:
            self.window_.say("")
        self.refresh()

    def begin(self, name):
        self.cancel()
        if self.film:
            self.mode = name
            self.hand[name].setChecked(True)
            self.window_.say(f"{HAND[name]}: click both ends. Esc cancels.")

    def cancel(self):
        self.mode = self.start = None
        self._drop_rubber()
        for b in self.hand.values():
            b.setChecked(False)

    def _drop_rubber(self):
        if self.rubber is not None:
            self.view.scene().removeItem(self.rubber)
            self.rubber = None

    def _level(self, x, y):
        """The second point, held level with the first, or right below it."""
        return (self.start[0], y) if self.mode == "dv" else (x, self.start[1])

    def preview(self, x, y):
        if self.start:
            self._drop_rubber()
            self.rubber = self.view.line(self.mode, self.start, self._level(x, y))

    def pick(self, x, y):
        if self.mode is None:
            return
        if self.start is None:
            self.start = (x, y)
            return
        end = self._level(x, y)
        if abs(end[0] - self.start[0]) + abs(end[1] - self.start[1]) >= 1:
            self.film.draw(self.strip.i, self.mode, *sorted([self.start, end]))
            self.window_.say("")
            self.refresh()

    # ---- results

    def refresh(self):
        if self.film:
            self.show_image(self.strip.i)
            self.draw()

    def numbers(self):
        table = self.film.sizes()
        size = self.film.size(self.strip.i)
        mean = table["D0 (mm)"].mean() if len(table) else None
        self.d0.show_value(f"{mean:.3f}" if mean else None, "mm")
        self.dh.show_value(f"{size[0]:.3f}" if size else None, "mm")
        self.dv.show_value(f"{size[1]:.3f}" if size else None, "mm")
        spread = f", ±{table['D0 (mm)'].std() * 1000:.1f} µm" if len(table) > 1 else ""
        self.count.setText(f"mean of {len(table)} image{'s' * (len(table) != 1)}{spread}" if len(table) else "not measured yet")

    def draw(self):
        table = self.film.sizes()
        fig = self.plot.figure
        fig.clear()
        ax = fig.add_subplot()
        for column, colour, name in (("Dh (mm)", AXES["dh"], "horizontal"), ("Dv (mm)", AXES["dv"], "vertical"), ("D0 (mm)", TEXT, "D₀")):
            ax.plot(table["time (ms)"], table[column], "-", color=colour, lw=2 if name != "D₀" else 1.4, marker="o", ms=4, label=name)
        ax.set(xlabel="time to contact (ms)", ylabel="mm")
        if len(table):
            lo, hi = table[["Dh (mm)", "Dv (mm)"]].min().min(), table[["Dh (mm)", "Dv (mm)"]].max().max()
            pad = max(0.35 * (hi - lo), 0.02)
            ax.set_ylim(lo - 0.5 * pad, hi + pad)
            ax.legend(ncols=3, loc="upper center", handlelength=1.2, columnspacing=1.6)
        else:
            ax.set(xlim=(self.film.time(0), 0), ylim=(2, 3) if not len(table) else None)
            ax.set_yticks([])
        self.plot.draw_idle()

    def clear(self):
        if self.film:
            self.film.lines.clear()
            self.film.needle_px = None
            self.refresh()

    def export(self):
        if not self.film or not any(len(f.sizes()) for f in self.window_.project.films):
            self.window_.say("Measure at least one image first.")
            return
        path, _ = QFileDialog.getSaveFileName(self, "Export", "diameter.xlsx", "Excel (*.xlsx)")
        if path:
            self.window_.project.write_sizes(path)
            self.window_.say(f"Saved {path}")
