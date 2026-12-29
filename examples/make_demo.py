"""Write a synthetic data set, so that the tools can be tried without a laboratory.

    python examples/make_demo.py demo

The force traces are two smooth pulses with sensor ringing and noise, the images a needle and a
falling spheroid. They have realistic sizes and formats but are not measurements.
"""

import sys
from pathlib import Path

import numpy as np
from PIL import Image
from scipy.ndimage import gaussian_filter

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from droplet.physics import FLUIDS, Impact  # noqa: E402
from droplet.signal import NEWTON_PER_VOLT  # noqa: E402

DIAMETER = {"water": 2.45, "2000ppm": 2.39, "6000ppm": 2.33}  # mm
SPEEDS = (0.6, 0.9, 1.3, 1.8, 2.4)
CONTACT = 0.012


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
    thick = {"water": 0.0, "2000ppm": 0.35, "6000ppm": 0.75}[name]
    f = force(s, impact, 0.82 * rng.normal(1, 0.02), 0.30, (0.42 - 0.35 * thick) * rng.normal(1, 0.05), 0.42)
    ring = 0.10 * impact.force * np.exp(-np.clip(s, 0, None) / 0.0025) * np.sin(2 * np.pi * 9000 * s) * (s > 0)
    v = 0.31 + (f + ring) / NEWTON_PER_VOLT + rng.normal(0, 0.0012, t.size)
    header = ["% synthetic recording", *["%"] * 7, "% Time (s), Input 1 (V)"]
    path.write_text("\n".join(header + [f"{a:.6f},{b:.6f}" for a, b in zip(t, v)]) + "\n")


def axes_mm(d_mm, k):
    """Horizontal and vertical axis in image k: the drop oscillates at constant volume."""
    w = 1 + 0.05 * np.cos(0.5 * k)
    return d_mm * w, d_mm * w**-2


def images(folder, d_mm, u, fps=4000, px_per_mm=62, size=(420, 640)):
    folder.mkdir(parents=True, exist_ok=True)
    y, x = np.mgrid[: size[1], : size[0]] + 0.5
    x -= size[0] / 2
    needle = np.clip(0.41 * px_per_mm / 2 - abs(x) + 0.5, 0, 1) * (y < 90)
    for k in range(24):
        a, b = (d * px_per_mm / 2 for d in axes_mm(d_mm, k))
        yk = (y - 190 - u * 1000 * k / fps * px_per_mm * 0.5) / b
        r = np.hypot(x / a, yk)
        im = 214 - 0.06 * abs(x)  # light falls off a little to the sides
        im += needle * (38 - im)
        im += np.clip((1 - r) * np.sqrt(a * b) + 0.5, 0, 1) * (40 - im)  # soft edge, exact size
        im[(r < 0.86) & (yk > -0.08) & (yk < 0.5)] = 212  # the lamp seen through the drop
        noise = np.random.default_rng(k).normal(0, 3, im.shape)
        im = np.clip(gaussian_filter(im, 1.1) + noise, 0, 255)
        Image.fromarray(im.astype("uint8")).save(folder / f"image{k:03d}.png")


def main(root):
    rng = np.random.default_rng(7)
    (root / "force").mkdir(parents=True, exist_ok=True)
    for name in DIAMETER:
        for u in SPEEDS:
            for run in range(3):
                recording(root / "force" / f"{name}_{DIAMETER[name]}_{u}_run{run + 1}.csv", name, u, rng)
        images(root / "images" / f"{name}_0.6", DIAMETER[name], 0.6)
    print("wrote", root)


if __name__ == "__main__":
    main(Path(sys.argv[1] if len(sys.argv) > 1 else "demo"))
