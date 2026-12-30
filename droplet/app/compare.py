"""Step 4: every run in scaled form, with corrected fluid properties and an export for Origin."""

import pandas as pd
from matplotlib.ticker import FixedFormatter, FixedLocator, NullLocator
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QFileDialog, QHeaderView, QTableWidget, QTableWidgetItem, QWidget

from ..table import PROPERTIES, corrected, log_ticks, origin_table, properties, series
from .look import BLUE, FLUID_COLOURS, MARKERS, Choice, Plot, button, column, label, panel, row, shades

NAMES = {"We": "We", "F1*": "F₁*", "F2*": "F₂*", "t1/τρ": "t₁/τρ", "t2/τρ": "t₂/τρ", "t1/τγ": "t₁/τγ", "t2/τγ": "t₂/τγ"}
AXIS = {"We": r"$We$", "F1*": r"$F_1/\rho U_0^2D_0^2$", "F2*": r"$F_2/\rho U_0^2D_0^2$",
        "t1/τρ": r"$t_1/\tau_\rho$", "t2/τρ": r"$t_2/\tau_\rho$", "t1/τγ": r"$t_1/\tau_\gamma$", "t2/τγ": r"$t_2/\tau_\gamma$"}
ERRORS = {"standard deviation": "std", "standard error": "sem", "95% interval": "ci95"}


class ComparePage(QWidget):
    title = "Compare"

    def __init__(self, window):
        super().__init__()
        self.window_, self.data = window, None
        self.x, self.y, self.points, self.error, self.curve = (Choice() for _ in range(5))
        self.points.addItems(["mean of repeats", "every run"])
        self.error.addItems(ERRORS)
        for w in (self.x, self.y, self.points, self.error, self.curve):
            w.currentIndexChanged.connect(self.draw)
        self.scatter, self.curves = Plot(), Plot()
        plots = row(gap=24)
        plots.addLayout(column(panel("a", "Peaks", self.scatter), row(self.y, label("against"), self.x, self.points, self.error, 1)), 1)
        plots.addLayout(column(panel("b", "Force curves", self.curves), row(self.curve, 1)), 1)
        self.table = QTableWidget(0, 4)
        self.table.setHorizontalHeaderLabels(["Fluid", "ρ (kg/m³)", "σ (N/m)", "D₀ (mm)"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.horizontalHeader().setDefaultAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        self.table.verticalHeader().hide()
        self.table.setShowGrid(False)
        self.table.cellChanged.connect(self.draw)
        self.setLayout(column(plots, self.table, row(
            button("Reset properties", self.fill), 1, button("Save summary…", lambda: self.window_.force.export()),
            button("Save for Origin…", self.save_origin))))

    def set_project(self, project):
        self.setEnabled(bool(project.runs))
        self.data = None
        impacts = [(r.record.fluid, r.record.impact.u) for r in project.runs]
        self.curve.blockSignals(True)
        self.curve.clear()
        for name in dict.fromkeys(f for f, _ in impacts):
            self.curve.addItem(f"{name}, all speeds", ("fluid", name))
        for u in sorted({u for _, u in impacts}):
            self.curve.addItem(f"{u:g} m/s, all fluids", ("u", u))
        self.curve.blockSignals(False)
        for w, start in ((self.x, "We"), (self.y, "F2*")):
            w.blockSignals(True)
            w.clear()
            for key, name in NAMES.items():
                w.addItem(name, key)
            w.setCurrentIndex(list(NAMES).index(start))
            w.blockSignals(False)
        self.refresh()

    def showEvent(self, event):
        super().showEvent(event)
        self.refresh()

    def refresh(self):
        """Take over what was corrected on the force page."""
        if self.isVisible() and self.window_.project and self.window_.project.runs:
            first = self.data is None
            self.data = self.window_.project.table()
            self.fill() if first else self.draw()

    def fill(self):
        if self.data is None:
            return
        self.table.blockSignals(True)
        self.old = properties(self.data)
        self.table.setRowCount(len(self.old))
        self.table.setFixedHeight(36 + 32 * min(len(self.old), 5))
        for r, values in enumerate(self.old.itertuples(index=False)):
            for c, v in enumerate(values):
                item = QTableWidgetItem(str(v))
                if c == 0:
                    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                self.table.setItem(r, c, item)
        self.table.blockSignals(False)
        self.draw()

    def new(self) -> pd.DataFrame:
        """The properties as they stand in the table; an entry that is no positive number is put back."""
        rows = []
        for r, values in enumerate(self.old.itertuples(index=False)):
            line = [values[0]]
            for c in (1, 2, 3):
                try:
                    v = float(self.table.item(r, c).text())
                    assert v > 0
                except (ValueError, AssertionError):
                    v = values[c]
                    self.table.blockSignals(True)
                    self.table.item(r, c).setText(str(v))
                    self.table.blockSignals(False)
                line.append(v)
            rows.append(line)
        return pd.DataFrame(rows, columns=PROPERTIES)

    def chosen(self):
        table = corrected(self.data, self.old, self.new())
        x, y = self.x.currentData(), self.y.currentData()
        return table, x, y, series(table, x, y, self.points.currentIndex() == 0, ERRORS[self.error.currentText()])

    def draw(self, *_):
        if self.data is None or not self.isVisible():
            return
        _, x, y, groups = self.chosen()
        style = {name: (FLUID_COLOURS[k % 6], MARKERS[k % 6]) for k, (name, _) in enumerate(groups)}
        ax = self.scatter.axes()
        for name, d in groups:
            colour, marker = style[name]
            if "error" in d:
                ax.fill_between(d[x], (d[y] - d["error"]).clip(lower=d[y] * 0.05), d[y] + d["error"], color=colour, alpha=0.18, lw=0)
            ax.plot(d[x], d[y], "-" if "error" in d else "", marker=marker, mfc="white", color=colour, label=name)
        ax.set(xscale="log", yscale="log", xlabel=AXIS[x], ylabel=AXIS[y])
        for axis, column_ in ((ax.xaxis, x), (ax.yaxis, y)):
            values = [v for _, d in groups for v in d[column_]]
            if values:
                at = log_ticks(values)
                axis.set_major_locator(FixedLocator(at))
                axis.set_major_formatter(FixedFormatter([f"{t:.3g}" for t in at]))
            axis.set_minor_locator(NullLocator())
        ax.legend(loc="best")
        self.scatter.draw_idle()

        kind, value = self.curve.currentData()
        shown = {}
        for r in self.window_.project.runs:
            i = r.record.impact
            if (r.record.fluid if kind == "fluid" else i.u) == value:
                shown.setdefault(i.u if kind == "fluid" else r.record.fluid, r)
        colours = shades(BLUE, len(shown)) if kind == "fluid" else [style.get(k, (BLUE,))[0] for k in shown]
        ax = self.curves.axes()
        for (key, r), colour in zip(shown.items(), colours):
            ax.plot(r.trace.t_gamma, r.trace.f_star, color=colour, label=f"${r.record.impact.weber:.0f}$" if kind == "fluid" else key)
        ax.set(xlim=(-0.05, 0.8), xlabel=r"$t/\tau_\gamma$", ylabel=r"$F/\rho U_0^2D_0^2$")
        ax.legend(loc="upper right", title="$We$" if kind == "fluid" else None, ncols=1 + (len(shown) > 5), handlelength=1.4)
        ax.locator_params(nbins=5)
        self.curves.draw_idle()

    def save_origin(self):
        if self.data is None:
            return
        path, _ = QFileDialog.getSaveFileName(self, "Save", "scaling.xlsx", "Excel (*.xlsx)")
        if path:
            table, x, y, groups = self.chosen()
            with pd.ExcelWriter(path) as book:
                origin_table(groups, x, y).to_excel(book, sheet_name="origin", index=False)
                table.to_excel(book, sheet_name="corrected", index=False)
            self.window_.say(f"Saved {path}")
