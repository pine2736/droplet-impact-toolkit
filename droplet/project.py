"""What the window works on: the films and the force records of one folder, with everything measured so far."""

from __future__ import annotations

from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path

import numpy as np
import pandas as pd
from PIL import Image

from .cutout import IMAGES, axes, needle, plate, silhouette
from .physics import FLUIDS, equivalent_diameter
from .signal import Peak, Record, Trace, calibrate, find_impact_peaks, find_impacts, load
from .table import COLUMNS, summary_row

SIZES = ["film", "image", "time (ms)", "Dh", "Dv", "D0", "unit"]


@lru_cache(maxsize=400)
def grey(path: Path) -> np.ndarray:
    with Image.open(path) as im:
        return np.asarray(im.convert("L"))


@dataclass
class Film:
    """One sub-folder of images. The needle gives the scale, `touch` is the image where the drop meets the plate."""

    folder: Path
    images: list[Path]
    fps: float = 4000.0
    needle_mm: float = 0.41
    needle_px: float | None = None
    touch: int = 0
    ground: int | None = None  # pixel row of the plate; the camera stands still, so one value holds for the film
    lines: dict[int, dict[str, tuple]] = field(default_factory=dict)  # image -> "dh", "dv", "needle" -> two points

    @property
    def name(self) -> str:
        return self.folder.name

    @property
    def mm_per_px(self) -> float | None:
        return self.needle_mm / self.needle_px if self.needle_px else None

    def time(self, i: int) -> float:
        """Milliseconds after the contact."""
        return (i - self.touch) / self.fps * 1000

    def index(self, ms: float) -> int:
        return int(np.clip(round(ms * self.fps / 1000) + self.touch, 0, len(self.images) - 1))

    def find_touch(self) -> int:
        """First image in which nothing is left between the drop and the plate; 0 if no plate is in view."""
        self.ground = plate(grey(self.images[0]).astype(float))
        for i, path in enumerate(self.images if self.ground else []):
            try:
                if silhouette(grey(path).astype(float), self.ground)[self.ground - 2].any():
                    self.touch = i
                    return i
            except ValueError:
                continue
        return self.touch

    def draw(self, i: int, name: str, a, b):
        """Keep a line. The needle holds for the whole film, the axes for their image."""
        self.lines.setdefault(i, {})[name] = (tuple(a), tuple(b))
        if name == "needle":
            self.needle_px = float(np.hypot(b[0] - a[0], b[1] - a[1]))

    def measure(self, i: int):
        """Both axes from the silhouette, and the needle if it is in view and the scale is not set yet."""
        with Image.open(self.images[i]) as im:
            for name, line in zip(("dh", "dv"), axes(im, self.ground)):
                self.draw(i, name, *line)
            if self.needle_px is None:
                try:
                    self.draw(i, "needle", *needle(im))
                except ValueError:
                    pass

    @property
    def unit(self) -> str:
        return "mm" if self.needle_px else "px"

    def size(self, i: int) -> tuple[float, float, float] | None:
        """Dh, Dv and D0 once both axes are there: in mm, or in pixels as long as there is no scale."""
        lines, k = self.lines.get(i, {}), self.mm_per_px or 1.0
        if not {"dh", "dv"} <= set(lines):
            return None
        dh, dv = (k * float(np.hypot(b[0] - a[0], b[1] - a[1])) for a, b in (lines["dh"], lines["dv"]))
        return dh, dv, equivalent_diameter(dh, dv)

    def sizes(self) -> pd.DataFrame:
        rows = [[self.name, self.images[i].name, self.time(i), *self.size(i), self.unit] for i in sorted(self.lines) if self.size(i)]
        return pd.DataFrame(rows, columns=SIZES)


@dataclass
class Run:
    """One force record with its automatic analysis and the corrections made by hand."""

    path: Path
    cutoff: float = 2000.0
    sigma: float = 0.0
    picks: dict[str, float] = field(default_factory=dict)  # "contact", "peak 1", "peak 2" -> s on the recording's clock
    checked: bool = False
    impacts: list[float] = field(default_factory=list)  # s, one for every drop in the recording
    drop: int = 0  # which of them
    record: Record | None = None
    trace: Trace | None = None
    contact: float = 0.0
    peaks: list[Peak | None] = field(default_factory=lambda: [None, None])

    @property
    def name(self) -> str:
        return self.path.stem

    def analyse(self) -> Run:
        """Raises ValueError if the file cannot be read or holds no impact."""
        if self.record is None:
            self.record = load(self.path)
            self.impacts = [float(self.record.t[i]) for i in find_impacts(self.record.t, self.record.v)]
        if not self.impacts and "contact" not in self.picks:
            raise ValueError(f"{self.path.name}: no impact found, the signal never leaves the noise band")
        self.contact = self.picks["contact"] if "contact" in self.picks else self.impacts[self.drop]
        self.trace = calibrate(self.record, cutoff=self.cutoff, sigma=self.sigma, contact=self.contact)
        try:
            self.peaks = list(find_impact_peaks(self.trace))
        except ValueError:
            self.peaks = [None, None]
        for k in (0, 1):
            if f"peak {k + 1}" in self.picks:
                t = self.picks[f"peak {k + 1}"] - self.contact
                self.peaks[k] = Peak(t, float(np.interp(t, self.trace.t, self.trace.force)))
        return self

    def choose(self, drop: int):
        """Go to another drop of the same recording."""
        self.drop = drop % len(self.impacts)
        self.picks.clear()
        self.analyse()

    def set(self, what: str, t: float):
        self.picks[what] = float(t)
        self.analyse()

    def nudge(self, what: str, samples: int):
        """Move the contact or a peak by single samples."""
        peak = None if what == "contact" else self.peaks[int(what[-1]) - 1]
        if what == "contact" or peak:
            step = samples * float(np.median(np.diff(self.record.t)))
            self.set(what, self.contact + (peak.t if peak else 0.0) + step)

    def row(self) -> dict | None:
        return summary_row(self.record, *self.peaks) if self.peaks[0] else None


class Project:
    """FOLDER/images/<film>/*.png and FOLDER/force/*.csv; either may be missing, or be the folder itself."""

    def __init__(self, folder):
        self.folder = Path(folder)
        images = self.folder / "images" if (self.folder / "images").is_dir() else self.folder
        force = self.folder / "force" if (self.folder / "force").is_dir() else self.folder
        self.films = []
        for sub in sorted(p for p in images.iterdir() if p.is_dir()):
            found = sorted(p for p in sub.iterdir() if p.suffix.lower() in IMAGES)
            if found:
                self.films.append(Film(sub, found))
                self.films[-1].find_touch()
        self.runs, self.errors = [], []
        for path in sorted(force.glob("*.csv")):
            try:
                self.runs.append(Run(path).analyse())
            except ValueError as e:
                self.errors.append(str(e))
        order = list(FLUIDS)
        self.runs.sort(key=lambda r: (order.index(r.record.fluid), r.record.impact.u, r.name))
        if not self.films and not self.runs:
            raise ValueError(f"no films and no usable recordings in {folder}")

    def film_of(self, run: Run) -> Film | None:
        """The film named fluid_U0 of the same condition."""
        name = f"{run.record.fluid}_{run.record.impact.u:g}"
        return next((f for f in self.films if f.name == name), None)

    def table(self) -> pd.DataFrame:
        rows = [r.row() for r in self.runs]
        return pd.DataFrame([r for r in rows if r], columns=COLUMNS)

    def write_sizes(self, path):
        table = pd.concat([f.sizes() for f in self.films])
        mean = table.groupby(["film", "unit"])[SIZES[3:6]].agg(["mean", "std", "count"])
        mean.columns = [" ".join(c) for c in mean.columns]
        with pd.ExcelWriter(path) as book:
            mean.reset_index().to_excel(book, sheet_name="summary", index=False)
            table.to_excel(book, sheet_name="images", index=False)

    def write_forces(self, path):
        """All runs in the first sheet, then the curves of the checked ones."""
        table = self.table()
        table["checked"] = table["file"].map({r.path.name: r.checked for r in self.runs})
        with pd.ExcelWriter(path) as book:
            table.to_excel(book, sheet_name="summary", index=False)
            for r in self.runs:
                if r.checked:
                    tr = r.trace
                    pd.DataFrame({"t (s)": tr.t, "F raw (N)": tr.raw, "F (N)": tr.force, "t/τρ": tr.t_rho,
                                  "t/τγ": tr.t_gamma, "F*": tr.f_star}).to_excel(book, sheet_name=r.name[:31], index=False)
