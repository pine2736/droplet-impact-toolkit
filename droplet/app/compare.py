"""Step 4: every run in scaled form, with corrected fluid properties and an export for Origin."""

import pandas as pd
from matplotlib.ticker import FixedFormatter, FixedLocator, NullLocator
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QFileDialog, QHBoxLayout, QHeaderView, QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget

from ..table import PROPERTIES, corrected, log_ticks, origin_table, properties, series
from .look import CARD, FLUID_COLOURS, SOFT, Card, Choice, Plot, button, label, row

MARKERS = "osD^vP"
NAMES = {"We": "We", "F1*": "F₁*", "F2*": "F₂*", "t1/τρ": "t₁/τρ", "t2/τρ": "t₂/τρ", "t1/τγ": "t₁/τγ", "t2/τγ": "t₂/τγ"}
AXIS = {"We": r"$We=\rho U_0^2D_0/\sigma$", "F1*": r"$F_1/\rho U_0^2D_0^2$", "F2*": r"$F_2/\rho U_0^2D_0^2$",
        "t1/τρ": r"$t_1/\tau_\rho$", "t2/τρ": r"$t_2/\tau_\rho$", "t1/τγ": r"$t_1/\tau_\gamma$", "t2/τγ": r"$t_2/\tau_\gamma$"}
ERRORS = {"standard deviation": "std", "standard error": "sem", "95% interval": "ci95"}


class ComparePage(QWidget):
    title, note = "Compare", "All runs in scaled form. Correct a property and every value follows."

    def __init__(self, window):
        super().__init__(objectName="page")
        self.window_, self.data = window, None
        self.x, self.y, self.points, self.error, self.speed = (Choice() for _ in range(5))
        self.points.addItems(["mean of repeats", "every run"])
        self.error.addItems(ERRORS)
        for w in (self.x, self.y, self.points, self.error, self.speed):
            w.currentIndexChanged.connect(self.draw)
        self.scatter, self.curves = Plot(), Plot()
        left = Card(row(self.y, label("against", 13, SOFT), self.x, 1, self.points, self.error, gap=10), self.scatter, margins=(14, 12, 14, 8))
        right = Card(row(label("Force curves at", 13, SOFT), self.speed, 1, gap=10), self.curves, margins=(14, 12, 14, 8))
        plots = QHBoxLayout()
        plots.setSpacing(12)
        plots.addWidget(left, 56)
        plots.addWidget(right, 44)

        self.table = QTableWidget(0, 4)
        self.table.setHorizontalHeaderLabels(["Fluid", "Density (kg/m³)", "Surface tension (N/m)", "D₀ (mm)"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.horizontalHeader().setDefaultAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        self.table.verticalHeader().hide()
        self.table.setShowGrid(False)
        self.table.setFixedHeight(142)
        self.table.cellChanged.connect(self.draw)
        side = QVBoxLayout()
        side.setSpacing(8)
        side.addWidget(button("Save for Origin…", self.save_origin, main=True))
        side.addWidget(button("Save summary…", lambda: self.window_.force.export()))
        side.addWidget(button("Reset properties", self.fill))
        side.addStretch(1)
        bottom = Card(row(self.table, side, gap=20), margins=(14, 8, 14, 10))
        box = QVBoxLayout(self)
        box.setContentsMargins(0, 0, 0, 0)
        box.setSpacing(12)
        box.addLayout(plots, 1)
        box.addWidget(bottom)

    def set_project(self, project):
        self.setEnabled(bool(project.runs))
        self.data = None
        self.speed.blockSignals(True)
        self.speed.clear()
        self.speed.addItems([f"{u:g} m/s" for u in sorted({r.record.impact.u for r in project.runs})])
        self.speed.blockSignals(False)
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
        colours = {name: FLUID_COLOURS[k % 6] for k, (name, _) in enumerate(groups)}
        fig = self.scatter.figure
        fig.clear()
        ax = fig.add_subplot()
        for k, (name, d) in enumerate(groups):
            c = colours[name]
            ax.errorbar(d[x], d[y], d.get("error"), fmt=MARKERS[k % 6], ms=8.5, mfc=CARD, mec=c, mew=2.2, ecolor=c, elinewidth=1.4,
                        label=name, ls="-" if "error" in d else "", color=c, lw=1, alpha=0.95)
        ax.set(xscale="log", yscale="log", xlabel=AXIS[x], ylabel=AXIS[y])
        for axis, column in ((ax.xaxis, x), (ax.yaxis, y)):
            values = [v for _, d in groups for v in d[column]]
            if values:
                at = log_ticks(values)
                axis.set_major_locator(FixedLocator(at))
                axis.set_major_formatter(FixedFormatter([f"{t:.3g}" for t in at]))
            axis.set_minor_locator(NullLocator())
        ax.legend(loc="best", fontsize=10, handlelength=1.4)
        self.scatter.draw_idle()

        fig = self.curves.figure
        fig.clear()
        ax = fig.add_subplot()
        seen = set()
        u = float(self.speed.currentText().split()[0])
        for r in self.window_.project.runs:
            if r.record.impact.u == u and r.record.fluid not in seen:
                seen.add(r.record.fluid)
                c = colours.get(r.record.fluid, SOFT)
                ax.plot(r.trace.t_gamma, r.trace.f_star, color=c, lw=2)
                ax.fill_between(r.trace.t_gamma, 0, r.trace.f_star.clip(0), color=c, alpha=0.09, lw=0)
        ax.set(xlim=(-0.08, 0.95), xlabel=r"$t/\tau_\gamma$", ylabel=r"$F/\rho U_0^2D_0^2$")
        ax.set_ylim(bottom=-0.04)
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
