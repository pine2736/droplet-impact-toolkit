"""Step 1: the diameter of the falling drop."""

from PySide6.QtWidgets import QDoubleSpinBox, QFileDialog, QWidget

from .film import FilmView
from .look import AXES, Plot, Transport, button, column, label, panel, row

HAND = {"needle": "Needle", "dh": "Horizontal", "dv": "Vertical"}


class SizePage(QWidget):
    title = "Size"

    def __init__(self, window):
        super().__init__()
        self.window_, self.film, self.mode, self.start, self.rubber = window, None, None, None, None
        self.view = FilmView()
        self.view.picked.connect(self.pick)
        self.view.hovered.connect(self.preview)
        self.strip = Transport()
        self.strip.moved.connect(self.show_image)
        self.plot = Plot()
        self.result, self.name = label(), label()
        self.needle = QDoubleSpinBox(minimum=0.001, maximum=50, value=0.41, decimals=3, suffix=" mm")
        self.fps = QDoubleSpinBox(minimum=0.01, maximum=1e6, value=4000, decimals=0, suffix=" fps")
        self.needle.valueChanged.connect(self.rescale)
        self.fps.valueChanged.connect(self.rescale)
        self.hand = {k: button(text, lambda _=False, k=k: self.begin(k), check=True) for k, text in HAND.items()}
        right = column(panel("b", self.result, self.plot),
                       row(label("Needle"), self.needle, label("Camera"), self.fps, 1),
                       row(button("Measure until contact", self.measure_all), button("This image", self.measure_one),
                           button("Contact is here", self.set_touch), 1),
                       row(label("By hand"), *self.hand.values(), 1),
                       row(button("Clear", self.clear), button("Save to Excel…", self.export), 1))
        both = row(gap=24)
        both.addLayout(column(panel("a", self.name, self.view), self.strip), 1)
        both.addLayout(right, 1)
        self.setLayout(both)

    # ---- film

    def set_film(self, film):
        self.film = film
        self.name.setText(film.name)
        self.strip.set_film(film)
        for w, v in ((self.needle, film.needle_mm), (self.fps, film.fps)):
            w.blockSignals(True)
            w.setValue(v)
            w.blockSignals(False)
        self.refresh()

    def show_image(self, i):
        self.cancel()
        self.view.show_image(self.film, i)

    def rescale(self):
        if self.film:
            self.film.needle_mm, self.film.fps = self.needle.value(), self.fps.value()
            self.refresh()

    def set_touch(self):
        if self.film:
            self.film.touch = self.strip.i
            self.refresh()

    # ---- measuring

    def measure_one(self):
        self.measure([self.strip.i])

    def measure_all(self):
        self.measure(range(self.film.touch or len(self.film.images)) if self.film else [])

    def measure(self, images):
        self.window_.say("")
        for i in images:
            try:
                self.film.measure(i)
            except ValueError as e:
                self.window_.say(f"{self.film.images[i].name}: {e}; draw the lines by hand")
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
        if not self.film:
            return
        self.show_image(self.strip.i)
        self.strip.show_time()
        table, unit = self.film.sizes(), self.film.unit
        d = table["D0"]
        spread = f" ± {d.std():.2g}" if len(d) > 1 else ""
        self.result.setText(f"<i>D</i><sub>0</sub> = {d.mean():.4g}{spread} {unit}" if len(d) else "Diameter")
        ax = self.plot.axes()
        for column_, key, name in (("Dh", "dh", r"$D_h$"), ("Dv", "dv", r"$D_v$")):
            ax.plot(table["time (ms)"], table[column_], "-", color=AXES[key], marker="o" if key == "dh" else "s", mfc="white", label=name)
        ax.plot(table["time (ms)"], d, "--", color="black", label=r"$D_0$")
        ax.set(xlabel=r"$t$ (ms)", ylabel=f"$D$ ({unit})")
        if len(table):
            lo, hi = table[["Dh", "Dv"]].min().min(), table[["Dh", "Dv"]].max().max()
            pad = max(hi - lo, 0.02 * hi)
            ax.set_ylim(lo - 0.5 * pad, hi + 0.7 * pad)
            ax.legend(ncols=3, loc="upper center")
        else:
            ax.set(xticks=[], yticks=[])
        if len(table):
            ax.locator_params(nbins=5)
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
        path, _ = QFileDialog.getSaveFileName(self, "Save", "diameter.xlsx", "Excel (*.xlsx)")
        if path:
            self.window_.project.write_sizes(path)
            self.window_.say(f"Saved {path}")
