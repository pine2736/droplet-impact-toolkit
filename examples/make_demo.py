"""Write a synthetic data set, so that the tools can be tried without a laboratory.

    python examples/make_demo.py demo

The force traces are two smooth pulses with sensor ringing and noise, the films come from film.py.
They have realistic sizes and formats but are not measurements.
"""

import sys
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

import numpy as np
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from droplet.physics import FLUIDS, Impact  # noqa: E402
from droplet.signal import NEWTON_PER_VOLT  # noqa: E402
from examples import film  # noqa: E402
from examples.film import falling  # noqa: E402

DIAMETER = {"water": 2.45, "2000ppm": 2.39, "6000ppm": 2.33}  # mm
SPEEDS = (0.6, 0.9, 1.3, 1.8, 2.4)
THICK = {"water": 0.0, "2000ppm": 0.35, "6000ppm": 0.75}
CONTACT = 0.012  # s, in the force records
FPS, FRAMES, TOUCH = 4000, 72, 16  # TOUCH is the image of the contact
PX_PER_MM, SIZE, PLATE = 80, (560, 560), 520


def force(t, impact, f1, t1, f2, t2):
    """F1* at t1/tau_rho, F2* at t2/tau_gamma."""
    a, b = t1 * impact.tau_rho, t2 * impact.tau_gamma
    x = np.clip(t, 0, None) / a
    first = f1 * x * np.exp(1 - x)
    second = f2 * np.exp(-(((t - b) / (0.07 * impact.tau_gamma)) ** 2))
    return impact.force * (first + second) * (t > 0)


def recording(path, name, u, rng):
    impact = Impact(FLUIDS[name], DIAMETER[name] / 1000, u)
    t = np.arange(0, 0.04, 1e-5)
    s = t - CONTACT
    # the second peak is strongest near We = 12, where the closing cavity throws up a jet
    f2 = 0.37 * (1 + np.exp(-(((impact.weber - 12) / 12) ** 2))) * (1 - 0.8 * THICK[name])
    f = force(s, impact, 0.82 * rng.normal(1, 0.02), 0.30, f2 * rng.normal(1, 0.05), 0.42)
    ring = 0.10 * impact.force * np.exp(-np.clip(s, 0, None) / 0.0025) * np.sin(2 * np.pi * 9000 * s) * (s > 0)
    v = 0.31 + (f + ring) / NEWTON_PER_VOLT + rng.normal(0, 0.0012, t.size)
    header = ["% synthetic recording", *["%"] * 7, "% Time (s), Input 1 (V)"]
    path.write_text("\n".join(header + [f"{a:.6f},{b:.6f}" for a, b in zip(t, v)]) + "\n")


def stretch(k):
    """Horizontal axis over D0 in image k: the drop wobbles at constant volume and touches down as a sphere."""
    return 1 + 0.05 * np.sin(0.4 * (TOUCH - k))


def image(path, name, u, k):
    impact = Impact(FLUIDS[name], DIAMETER[name] / 1000, u)
    t = (k - TOUCH) / FPS
    if t < 0:
        points = falling(t * u / (impact.d / 2), stretch(k))
    else:
        points = film.impact(t / impact.tau_gamma, THICK[name])
    grey = film.frame(film.outline(points), PX_PER_MM * DIAMETER[name] / 2, SIZE, PLATE, (0.41 * PX_PER_MM, 80), k)
    Image.fromarray(grey).save(path / f"image{k:03d}.png")


def main(root, films=tuple(DIAMETER)):
    rng = np.random.default_rng(7)
    (root / "force").mkdir(parents=True, exist_ok=True)
    jobs = []
    for name in DIAMETER:
        for u in SPEEDS:
            for run in range(3):
                recording(root / "force" / f"{name}_{DIAMETER[name]}_{u}_run{run + 1}.csv", name, u, rng)
    for name in films:
        folder = root / "images" / f"{name}_{SPEEDS[0]}"
        folder.mkdir(parents=True, exist_ok=True)
        jobs += [(folder, name, SPEEDS[0], k) for k in range(FRAMES)]
    with ProcessPoolExecutor() as pool:
        list(pool.map(image, *zip(*jobs), chunksize=8))
    print("wrote", root)


if __name__ == "__main__":
    main(Path(sys.argv[1] if len(sys.argv) > 1 else "demo"))
