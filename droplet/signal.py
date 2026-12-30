"""From the voltage of a force sensor to the two peaks of an impact."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

import numpy as np
import pandas as pd
from scipy.ndimage import gaussian_filter1d, median_filter
from scipy.signal import fftconvolve, find_peaks, firwin

from .physics import FLUIDS, Impact

NEWTON_PER_VOLT = 0.05  # sensor and charge amplifier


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
    try:
        data = pd.read_csv(path, header=None, comment="%", usecols=[0, 1], encoding="utf-8-sig").to_numpy(float)
    except (ValueError, pd.errors.ParserError) as e:
        raise ValueError(f"{Path(path).name}: expected rows of time, voltage") from e
    if len(data) < 100:
        raise ValueError(f"{Path(path).name}: expected at least 100 rows of time, voltage")
    return Record(Path(path), data[:, 0], data[:, 1], fluid, Impact(FLUIDS[fluid], d_mm / 1000, u))


def lowpass(v: np.ndarray, dt: float, cutoff: float) -> np.ndarray:
    """Hamming-window FIR low-pass, as steep at any sampling rate. The kernel is symmetric, so peaks are not delayed."""
    if cutoff >= 0.5 / dt:
        return v.copy()
    taps = 2 * int(1.65 / (cutoff * dt)) + 1
    kernel = firwin(taps, cutoff, fs=1 / dt)
    return fftconvolve(np.pad(v, taps // 2, mode="edge"), kernel, mode="valid")


def smooth(v: np.ndarray, sigma: float) -> np.ndarray:
    """Optional Gaussian smoothing, sigma in samples."""
    return gaussian_filter1d(v, sigma, mode="nearest") if sigma > 0 else v.copy()


def find_impacts(t: np.ndarray, v: np.ndarray) -> list[int]:
    """Samples at which a drop lands.

    A recording may drift and hold several drops, each followed by its own small rebounds. Only an impact
    after 0.1 s without another one counts, and a knock that swings the signal both ways does not.
    """
    dt = float(np.median(np.diff(t)))
    n = max(round(1e-4 / dt), 1)
    x = v[: len(v) // n * n].reshape(-1, n).mean(1)  # 0.1 ms per value
    x = x - median_filter(x, min(601, len(x)), mode="nearest")
    level = max(6 * 1.48 * np.median(abs(x)), 0.25 * np.percentile(x, 99.95))
    found, last = [], -10**9
    for i in np.flatnonzero((x[1:] > level) & (x[:-1] <= level)) + 1:
        after = x[i : i + 30]
        fresh, last = i - last > 1000, i
        if fresh and i > 10 and after.min() > -0.3 * after.max():
            found.append((i, after.max()))
    typical = np.median([height for _, height in found]) if found else 0
    return [_foot(v, i * n, dt) for i, height in found if height > 0.4 * typical]


def _foot(v, i, dt, window=9):
    """Go back from the rising edge to where the signal leaves its quiet level."""
    a = max(i - round(0.004 / dt), 0)
    mean = np.convolve(np.pad(v[a : i + round(0.001 / dt)], window // 2, mode="edge"), np.ones(window) / window, mode="valid")
    quiet = mean[: max(i - a - round(0.0005 / dt), 10)]
    limit = quiet.mean() + max(4 * quiet.std(), 0.02 * (mean.max() - quiet.mean()))
    top = int(np.argmax(mean))
    below = np.flatnonzero(mean[:top] <= limit)
    return a + (int(below[-1]) + 1 if len(below) else 0)


def find_contact(t: np.ndarray, v: np.ndarray) -> float:
    """Time of the first impact."""
    found = find_impacts(t, v)
    if not found:
        raise ValueError("no impact found: the signal never leaves the noise band")
    return float(t[found[0]])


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
    """Subtract the level just before the impact, filter, convert to newtons and shift t to the contact."""
    dt = float(np.median(np.diff(rec.t)))
    if contact is None:
        contact = find_contact(rec.t, rec.v)
    near = (rec.t >= contact - before - 0.005) & (rec.t <= contact + after + 0.005)
    t, v = rec.t[near] - contact, rec.v[near]
    pre = (t > -0.004) & (t < -0.0003)
    base = v[pre].mean() if pre.sum() >= 10 else v[0]
    filtered = smooth(lowpass(v, dt, cutoff), sigma)
    keep = (t >= -before) & (t <= after)
    return Trace(t[keep], newton_per_volt * (v[keep] - base), newton_per_volt * (filtered[keep] - base), rec.impact)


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
