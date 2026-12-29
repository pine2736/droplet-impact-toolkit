"""The summary table: one row per run, with the peaks in dimensionless form."""

from __future__ import annotations

from math import sqrt
from pathlib import Path

import numpy as np
import pandas as pd

from .physics import Fluid
from .signal import Peak, Record, calibrate, find_impact_peaks, load

COLUMNS = ["file", "fluid", "We", "U0 (m/s)", "D0 (mm)", "F1*", "t1/τρ", "t1/τγ", "F2*", "t2/τρ", "t2/τγ"]


def summary_row(rec: Record, first: Peak, second: Peak | None) -> dict:
    i = rec.impact
    row = {"file": rec.path.name, "fluid": rec.fluid, "We": i.weber, "U0 (m/s)": i.u, "D0 (mm)": i.d * 1000}
    for k, p in ((1, first), (2, second)):
        row |= {f"F{k}*": p.f / i.force if p else np.nan,
                f"t{k}/τρ": p.t / i.tau_rho if p else np.nan,
                f"t{k}/τγ": p.t / i.tau_gamma if p else np.nan}
    return row


def summarise(folder, **options) -> tuple[pd.DataFrame, list[str]]:
    """Process every CSV in a folder. Files that fail are reported, not skipped silently."""
    rows, errors = [], []
    for path in sorted(Path(folder).glob("*.csv")):
        try:
            rec = load(path)
            rows.append(summary_row(rec, *find_impact_peaks(calibrate(rec, **options))))
        except ValueError as e:
            errors.append(str(e) if path.name in str(e) else f"{path.name}: {e}")
    return pd.DataFrame(rows, columns=COLUMNS), errors


def group_stats(df: pd.DataFrame, x: str, y: str, error: str = "std") -> pd.DataFrame:
    """Mean of y for each repeated x, with the standard deviation, standard error or 95% interval."""
    d = df[[x, y]].apply(pd.to_numeric, errors="coerce").dropna()
    g = d.groupby(x)[y].agg(["mean", "std", "count"]).reset_index()
    sem = g["std"] / np.sqrt(g["count"])
    g["error"] = {"std": g["std"], "sem": sem, "ci95": 1.96 * sem}[error].fillna(0.0)
    return g.rename(columns={"mean": y, "count": "n"})[[x, y, "error", "n"]]


def rescale(df: pd.DataFrame, old: Fluid, d_old: float, new: Fluid, d_new: float) -> pd.DataFrame:
    """Redo the scaling after a corrected density, surface tension or diameter (m).

    The measured forces, times and speeds do not change; only the groups built from them do.
    """
    out = df.copy()
    force = old.rho * d_old**2 / (new.rho * d_new**2)
    inertial = d_old / d_new
    capillary = sqrt(old.rho * d_old**3 / old.sigma) / sqrt(new.rho * d_new**3 / new.sigma)
    for k in (1, 2):
        for column, factor in ((f"F{k}*", force), (f"t{k}/τρ", inertial), (f"t{k}/τγ", capillary)):
            if column in out:
                out[column] *= factor
    if "D0 (mm)" in out:
        out["D0 (mm)"] = d_new * 1000
    if {"We", "U0 (m/s)"} <= set(out):
        out["We"] = new.rho * out["U0 (m/s)"] ** 2 * d_new / new.sigma
    return out


def origin_table(series: list[tuple[str, pd.DataFrame]], x: str, y: str) -> pd.DataFrame:
    """Lay the series out as Origin expects: one X column, then a Y and an error column per series."""
    blocks = []
    for name, g in series:
        blocks.append(pd.DataFrame({x: g[x], name: g[y], f"{name} error": g.get("error", np.nan)}))
        blocks.append(pd.DataFrame({x: [np.nan]}))
    return pd.concat(blocks[:-1], ignore_index=True) if blocks else pd.DataFrame(columns=[x])
