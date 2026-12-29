"""From the voltage of a force sensor to the two peaks of an impact."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

import numpy as np
from scipy.ndimage import gaussian_filter1d
from scipy.signal import find_peaks, firwin

from .physics import FLUIDS, Impact

NEWTON_PER_VOLT = 0.05  # sensor and charge amplifier
HEADER_LINES = 9


@dataclass(frozen=True)
class Record:
    """A raw recording, with the condition read from its file name."""

    path: Path
    t: np.ndarray  # s
    v: np.ndarray  # V
    fluid: str
    impact: Impact


def parse_name(path) -> tuple[str, float, float]:
    """'2000ppm_2.39_1.25_run1.csv' -> ('2000ppm', 2.39 mm, 1.25 m/s)."""
    parts = Path(path).stem.split("_")
    if len(parts) < 3 or parts[0].lower() not in FLUIDS:
        raise ValueError(f"{Path(path).name}: expected fluid_D0_U0[_anything].csv, fluid in {', '.join(FLUIDS)}")
    return parts[0].lower(), float(parts[1]), float(parts[2])


def load(path) -> Record:
    fluid, d_mm, u = parse_name(path)
    data = np.loadtxt(path, delimiter=",", skiprows=HEADER_LINES, encoding="utf-8-sig", ndmin=2)
    if data.shape[0] < 100 or data.shape[1] < 2:
        raise ValueError(f"{Path(path).name}: expected at least 100 rows of time, voltage")
    return Record(Path(path), data[:, 0], data[:, 1], fluid, Impact(FLUIDS[fluid], d_mm / 1000, u))


def lowpass(v: np.ndarray, dt: float, cutoff: float, taps: int = 101) -> np.ndarray:
    """Hamming-window FIR low-pass. The kernel is symmetric, so peaks are not delayed."""
    if cutoff >= 0.5 / dt:
        return v.copy()
    kernel = firwin(taps, cutoff, fs=1 / dt)
    return np.convolve(np.pad(v, taps // 2, mode="edge"), kernel, mode="valid")


def smooth(v: np.ndarray, sigma: float) -> np.ndarray:
    """Optional Gaussian smoothing, sigma in samples."""
    return gaussian_filter1d(v, sigma, mode="nearest") if sigma > 0 else v.copy()


def find_contact(v: np.ndarray, window: int = 9) -> int:
    """Index where the voltage, averaged over a short window, first leaves its noise band.

    The first 10% of the record must be recorded before the impact.
    """
    mean = np.convolve(np.pad(v, window // 2, mode="edge"), np.ones(window) / window, mode="valid")
    quiet = mean[: max(len(v) // 10, 10)]
    base = quiet.mean()
    above = mean > base + max(5 * quiet.std(), 0.01 * (mean.max() - base))
    if not above.any():
        raise ValueError("no impact found: the signal never leaves the noise band")
    return int(np.argmax(above))


@dataclass(frozen=True)
class Trace:
    """Calibrated force around one impact; t = 0 is the contact."""

    t: np.ndarray      # s
    raw: np.ndarray    # N
    force: np.ndarray  # N, filtered
    impact: Impact

    @property
    def t_rho(self):
        return self.t / self.impact.tau_rho

    @property
    def t_gamma(self):
        return self.t / self.impact.tau_gamma

    @property
    def f_star(self):
        return self.force / self.impact.force


def calibrate(rec: Record, *, cutoff=2000.0, sigma=0.0, contact: float | None = None,
              before=0.005, after=0.015, newton_per_volt=NEWTON_PER_VOLT) -> Trace:
    """Subtract the pre-impact baseline, filter, convert to newtons and shift t to the contact."""
    dt = float(np.median(np.diff(rec.t)))
    if contact is None:
        contact = rec.t[find_contact(rec.v)]
    pre = rec.t < contact - 0.0005
    base = rec.v[pre].mean() if pre.sum() >= 10 else rec.v[0]
    filtered = smooth(lowpass(rec.v, dt, cutoff), sigma)
    keep = (rec.t >= contact - before) & (rec.t <= contact + after)
    return Trace(rec.t[keep] - contact, newton_per_volt * (rec.v[keep] - base),
                 newton_per_volt * (filtered[keep] - base), rec.impact)


@dataclass(frozen=True)
class Peak:
    t: float  # s
    f: float  # N


def find_impact_peaks(trace: Trace, prominence: float = 0.05) -> tuple[Peak, Peak | None]:
    """The inertial peak and, if there is one, the retraction peak.

    F1 is the first local maximum after contact, F2 the highest one after it. Both must stand out
    by `prominence` times the largest force; a response too flat for a second peak returns None.
    """
    after = trace.t > 0
    t, f = trace.t[after], trace.force[after]
    idx, _ = find_peaks(f, prominence=prominence * f.max())
    if len(idx) == 0:
        raise ValueError("no peak after the contact")
    later = idx[1:]
    first = Peak(float(t[idx[0]]), float(f[idx[0]]))
    if len(later) == 0:
        return first, None
    j = later[np.argmax(f[later])]
    return first, Peak(float(t[j]), float(f[j]))
