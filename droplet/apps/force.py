"""Inspect force recordings one by one, and correct the contact time or the peaks by hand."""

from __future__ import annotations

from pathlib import Path

import matplotlib as mpl
import numpy as np
import pandas as pd
from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg
from matplotlib.figure import Figure
from PySide6.QtCore import Qt
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QComboBox, QDoubleSpinBox, QFileDialog, QFormLayout, QGroupBox, QHBoxLayout, QLabel,
    QListWidget, QListWidgetItem, QMainWindow, QMessageBox, QPushButton, QSplitter, QVBoxLayout, QWidget,
)

from ..signal import Peak, calibrate, find_contact, find_impact_peaks, load
from ..table import COLUMNS, summary_row

BLUE, ORANGE, RED, GREY = "#4c72b0", "#dd8452", "#c44e52", "#b8bcc4"
PICKS = ("Contact", "Peak 1", "Peak 2")
STYLE = {
    "font.size": 9, "axes.linewidth": 0.8, "xtick.direction": "in", "ytick.direction": "in",
    "axes.prop_cycle": mpl.cycler(color=[BLUE, ORANGE, "#55a868", RED, "#8172b3", "#0d57a1"]),
}


class ForceWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Impact force")
        self.resize(1280, 780)
        self.record = self.trace = None
        self.contact = 0.0                              # on the clock of the recording, seconds
        self.picks: dict[Path, dict[str, float]] = {}   # corrections made by hand, seconds
        self.rows: dict[Path, dict] = {}                # accepted results
        self.compared: dict[str, object] = {}
        self.peaks = [None, None]

        split = QSplitter()
        split.addWidget(self._panel())
        self.figure = Figure(layout="constrained")
        self.canvas = FigureCanvasQTAgg(self.figure)
        self.canvas.mpl_connect("button_press_event", self.click)
        split.addWidget(self.canvas)
        split.setSizes([340, 940])
        self.setCentralWidget(split)
        for key, step in (("Left", -1), ("Right", 1)):
            QShortcut(QKeySequence(f"Shift+{key}"), self, lambda s=step: self.nudge(s))
        self.statusBar().showMessage("Open a folder of recordings named fluid_D0_U0_run.csv.")

    def _panel(self):
        def button(text, slot, box):
            b = QPushButton(text)
            b.clicked.connect(slot)
            box.addWidget(b)
            return b

        panel = QWidget()
        box = QVBoxLayout(panel)
        button("Open folder…", self.browse, box)
        self.fluid = QComboBox()
        self.fluid.currentTextChanged.connect(self.fill)
        box.addWidget(self.fluid)
        self.files = QListWidget()
        self.files.currentItemChanged.connect(self.show_file)
        box.addWidget(self.files, 1)

        group = QGroupBox("Filter")
        form = QFormLayout(group)
        self.cutoff = QDoubleSpinBox(minimum=100, maximum=50000, value=2000, decimals=0, singleStep=250, suffix=" Hz")
        self.sigma = QDoubleSpinBox(minimum=0, maximum=100, value=0, decimals=1, suffix=" samples")
        for w in (self.cutoff, self.sigma):
            w.valueChanged.connect(self.update_trace)
        form.addRow("Low-pass cut-off", self.cutoff)
        form.addRow("Gaussian width", self.sigma)
        box.addWidget(group)

        group = QGroupBox("Correct by hand")
        inner = QVBoxLayout(group)
        self.target = QComboBox()
        self.target.addItems(PICKS)
        inner.addWidget(self.target)
        hint = QLabel("Click in the force panel to place it.\nShift+←/→ moves it by one sample.")
        hint.setStyleSheet("color: #7b8794")
        inner.addWidget(hint)
        button("Back to automatic", self.reset, inner)
        box.addWidget(group)

        self.values = QLabel("–")
        self.values.setTextFormat(Qt.RichText)
        box.addWidget(self.values)
        row = QHBoxLayout()
        button("Accept", self.accept, row).setProperty("main", True)
        button("Compare", self.compare, row)
        button("Clear", self.clear_compared, row)
        box.addLayout(row)
        button("Export accepted runs…", self.export, box)
        return panel

    # ---- files

    def browse(self):
        folder = QFileDialog.getExistingDirectory(self, "Recordings")
        if folder:
            self.open(folder)

    def open(self, folder):
        self.paths = sorted(Path(folder).glob("*.csv"))
        if not self.paths:
            QMessageBox.warning(self, "Impact force", f"No CSV files in\n{folder}")
            return
        self.picks.clear()
        self.rows.clear()
        self.fluid.blockSignals(True)
        self.fluid.clear()
        self.fluid.addItems(sorted({p.name.split("_")[0] for p in self.paths}))
        self.fluid.blockSignals(False)
        self.fill(self.fluid.currentText())
        self.statusBar().showMessage(f"{len(self.paths)} recordings in {Path(folder).name}")

    def fill(self, fluid):
        self.files.clear()
        for p in self.paths:
            if p.name.split("_")[0] == fluid:
                item = QListWidgetItem(("✓ " if p in self.rows else "") + p.stem)
                item.setData(Qt.UserRole, p)
                self.files.addItem(item)
        self.files.setCurrentRow(0)

    def show_file(self, item, _=None):
        if item is None:
            return
        try:
            self.record = load(item.data(Qt.UserRole))
        except ValueError as e:
            self.record = None
            self.statusBar().showMessage(str(e))
            return
        self.update_trace()

    # ---- analysis

    def update_trace(self, *_):
        if self.record is None:
            return
        hand = self.picks.get(self.record.path, {})
        try:
            self.contact = hand.get("Contact", self.record.t[find_contact(self.record.v)])
            self.trace = calibrate(self.record, cutoff=self.cutoff.value(), sigma=self.sigma.value(),
                                   contact=self.contact)
        except ValueError as e:
            self.record = self.trace = None
            self.statusBar().showMessage(str(e))
            return
        try:
            self.peaks = list(find_impact_peaks(self.trace))
        except ValueError:
            self.peaks = [None, None]
        for k, name in enumerate(PICKS[1:]):
            if name in hand:
                t = hand[name] - self.contact
                self.peaks[k] = Peak(t, float(np.interp(t, self.trace.t, self.trace.force)))
        self.draw()

    def set_pick(self, t):
        self.picks.setdefault(self.record.path, {})[self.target.currentText()] = float(t)
        self.update_trace()

    def click(self, event):
        if self.trace is not None and event.inaxes is self.force_axes and event.button == 1 and event.xdata is not None:
            self.set_pick(self.contact + event.xdata / 1000)

    def nudge(self, step):
        if self.trace is None:
            return
        k = self.target.currentIndex()
        peak = None if k == 0 else self.peaks[k - 1]
        if k and peak is None:
            return
        now = self.contact + (peak.t if peak else 0.0)
        self.set_pick(now + step * float(np.median(np.diff(self.record.t))))

    def reset(self):
        if self.record is not None:
            self.picks.pop(self.record.path, None)
            self.update_trace()

    # ---- drawing

    def draw(self):
        tr, i = self.trace, self.trace.impact
        with mpl.rc_context(STYLE):
            self.figure.clear()
            grid = self.figure.add_gridspec(2, 2, height_ratios=[1.35, 1])
            ax = self.force_axes = self.figure.add_subplot(grid[0, :])
            ms = tr.t * 1000
            ax.plot(ms, tr.raw * 1000, color=GREY, lw=0.7, label="raw")
            ax.plot(ms, tr.force * 1000, color=BLUE, lw=1.6, label=f"low-pass {self.cutoff.value():g} Hz")
            ax.axvline(0, color="k", lw=0.8, ls="--")
            ax.axhline(0, color="k", lw=0.5, ls=":")
            for p, name, c in zip(self.peaks, ("$F_1$", "$F_2$"), (RED, ORANGE)):
                if p:
                    ax.plot(p.t * 1000, p.f * 1000, "o", ms=7, mfc="none", mec=c, mew=1.6)
                    ax.annotate(name, (p.t * 1000, p.f * 1000), (0, 22), textcoords="offset points", ha="center", color=c)
            ax.set(xlabel="$t$ (ms), $t=0$ at contact", ylabel="$F$ (mN)", xlim=(ms[0], ms[-1]))
            ax.margins(y=0.18)
            ax.set_title(self.record.path.stem, fontsize=10, loc="left")
            ax.legend(frameon=False, loc="upper right")

            ax = self.figure.add_subplot(grid[1, 0])
            ax.plot(self.record.t * 1000, self.record.v, color=GREY, lw=0.6)
            ax.axvline(self.contact * 1000, color="k", lw=0.8, ls="--")
            ax.set(xlabel="recording time (ms)", ylabel="sensor (V)")
            ax.margins(x=0)

            ax = self.figure.add_subplot(grid[1, 1])
            for name, other in self.compared.items():
                ax.plot(other.t_gamma, other.f_star, lw=1.1, label=name)
            if self.record.path.stem not in self.compared:
                ax.plot(tr.t_gamma, tr.f_star, color="k", lw=1.3, label="this run")
            ax.set(xlabel=r"$t/\tau_\gamma$", ylabel=r"$F^*=F/\rho U_0^2D_0^2$", xlim=(-0.1, 1))
            if self.compared:
                ax.legend(frameon=False, fontsize=7)
            self.canvas.draw_idle()

        row = summary_row(self.record, self.peaks[0], self.peaks[1]) if self.peaks[0] else None
        text = f"<b>We = {i.weber:.1f}</b> &nbsp; U₀ = {i.u:g} m/s &nbsp; D₀ = {i.d * 1000:g} mm"
        if row:
            for k in (1, 2):
                if self.peaks[k - 1]:
                    text += (f"<br>F{k}* = {row[f'F{k}*']:.3f} &nbsp; t{k}/τρ = {row[f't{k}/τρ']:.3f}"
                             f" &nbsp; t{k}/τγ = {row[f't{k}/τγ']:.3f}")
                else:
                    text += f"<br>F{k}: no distinct peak"
        self.values.setText(text)

    # ---- results

    def accept(self):
        if self.trace is None or self.peaks[0] is None:
            return
        self.rows[self.record.path] = summary_row(self.record, *self.peaks)
        item = self.files.currentItem()
        item.setText("✓ " + self.record.path.stem)
        self.files.setCurrentRow(min(self.files.currentRow() + 1, self.files.count() - 1))

    def compare(self):
        if self.trace is not None:
            self.compared[self.record.path.stem] = self.trace
            self.draw()

    def clear_compared(self):
        self.compared.clear()
        if self.trace is not None:
            self.draw()

    def export(self):
        if not self.rows:
            self.statusBar().showMessage("Accept at least one run first.")
            return
        path, _ = QFileDialog.getSaveFileName(self, "Export", "summary.xlsx", "Excel (*.xlsx)")
        if path:
            self.write(path)
            self.statusBar().showMessage(f"Saved {path}")

    def write(self, path):
        """Accepted runs in the first sheet, then the curves put up for comparison."""
        with pd.ExcelWriter(path) as book:
            pd.DataFrame(self.rows.values(), columns=COLUMNS).to_excel(book, sheet_name="summary", index=False)
            for name, tr in self.compared.items():
                pd.DataFrame({"t (s)": tr.t, "F raw (N)": tr.raw, "F (N)": tr.force, "t/τρ": tr.t_rho,
                              "t/τγ": tr.t_gamma, "F*": tr.f_star}).to_excel(book, sheet_name=name[:31], index=False)
