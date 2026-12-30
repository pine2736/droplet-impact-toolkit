"""Backlit film of a drop that falls, spreads on a water-repellent plate, throws up a jet and rebounds.

The outline follows hand-placed key shapes at constant volume, not a flow solver. The brightness is
traced: each ray is bent on entering and leaving the water, and is bright if it then points at the lamp.
"""

import numpy as np
from scipy.interpolate import CubicSpline, PchipInterpolator
from scipy.ndimage import gaussian_filter, map_coordinates
from scipy.spatial import cKDTree

WATER = 1.33  # refractive index
STEP = 0.02   # grid of the distance field, in drop radii

# t / tau_gamma -> outline from the lower to the upper pole, (r, z) in drop radii above the plate
KEYS = {
    0.00: [(0, 0), (0.38, 0.075), (0.707, 0.293), (0.924, 0.617), (1, 1), (0.924, 1.383), (0.707, 1.707), (0.38, 1.925), (0, 2)],
    0.05: [(0, 0), (0.50, 0.00), (0.84, 0.10), (1.03, 0.40), (1.05, 0.75), (0.95, 1.10), (0.70, 1.42), (0.37, 1.62), (0, 1.68)],
    0.10: [(0, 0), (0.75, 0.00), (1.14, 0.08), (1.28, 0.30), (1.18, 0.58), (0.96, 0.86), (0.68, 1.10), (0.36, 1.27), (0, 1.33)],
    0.17: [(0, 0), (0.95, 0.00), (1.40, 0.07), (1.56, 0.28), (1.42, 0.50), (1.10, 0.62), (0.75, 0.74), (0.38, 0.84), (0, 0.88)],
    0.24: [(0, 0), (1.00, 0.00), (1.48, 0.07), (1.66, 0.30), (1.50, 0.54), (1.15, 0.56), (0.75, 0.50), (0.38, 0.46), (0, 0.45)],
    0.31: [(0, 0), (0.85, 0.00), (1.28, 0.08), (1.47, 0.36), (1.32, 0.66), (0.98, 0.76), (0.62, 0.70), (0.30, 0.62), (0, 0.60)],
    0.37: [(0, 0), (0.62, 0.00), (1.04, 0.10), (1.24, 0.42), (1.12, 0.78), (0.80, 1.00), (0.48, 1.12), (0.24, 1.32), (0, 1.42)],
    0.43: [(0, 0), (0.45, 0.00), (0.88, 0.12), (1.10, 0.48), (0.98, 0.90), (0.62, 1.22), (0.38, 1.72), (0.25, 2.32), (0, 2.60)],
    0.52: [(0, 0), (0.34, 0.00), (0.70, 0.12), (0.94, 0.50), (0.90, 0.98), (0.64, 1.48), (0.45, 2.05), (0.32, 2.66), (0, 2.98)],
    0.64: [(0, 0), (0.26, 0.00), (0.55, 0.14), (0.78, 0.54), (0.82, 1.08), (0.70, 1.66), (0.55, 2.22), (0.36, 2.68), (0, 2.92)],
    0.78: [(0, 0), (0.18, 0.01), (0.50, 0.17), (0.80, 0.58), (0.94, 1.08), (0.86, 1.58), (0.62, 2.02), (0.32, 2.26), (0, 2.34)],
    0.90: [(0, 0.03), (0.36, 0.08), (0.72, 0.28), (0.98, 0.62), (1.07, 0.98), (0.96, 1.36), (0.72, 1.66), (0.37, 1.85), (0, 1.90)],
    1.06: [(0, 0.27), (0.42, 0.32), (0.80, 0.50), (1.04, 0.76), (1.10, 1.06), (1.02, 1.36), (0.78, 1.62), (0.40, 1.78), (0, 1.83)],
    1.25: [(0, 0.62), (0.40, 0.68), (0.75, 0.86), (0.97, 1.16), (1.03, 1.50), (0.95, 1.86), (0.73, 2.15), (0.39, 2.33), (0, 2.38)],
}
_keys = PchipInterpolator(list(KEYS), np.array(list(KEYS.values()), float))


def impact(t, thick=0.0):
    """Control points at t / tau_gamma after contact. `thick` (0 to 1) damps the jet, as polymer does."""
    w = thick * np.clip((t - 0.27) / 0.12, 0, 1) * np.clip((0.95 - t) / 0.15, 0, 1)
    return (1 - w) * _keys(t) + w * np.array(KEYS[0.05]) * (1, 0.75)


def falling(t, stretch):
    """Spheroid of unit volume above the plate; t < 0 is the time to contact in units of radius/speed."""
    a = np.linspace(-np.pi / 2, np.pi / 2, 9)
    b = stretch**-2
    return np.c_[np.cos(a) * stretch, (np.sin(a) + 1) * b - t]


def outline(points, n=1500):
    """Smooth closed outline through the points, mirrored at the axis, then stretched in r to the volume of a sphere."""
    points = np.array(points, float)
    points[[0, -1], 0] = 0
    ring = np.vstack([points, (points * (-1, 1))[-2:0:-1], points[:1]])
    s = np.r_[0, np.cumsum(np.hypot(*np.diff(ring, axis=0).T))]
    r, z = CubicSpline(s, ring, bc_type="periodic")(np.linspace(0, s[len(points) - 1], n)).T
    r, z = np.clip(r, 0, None), np.maximum(z, points[:, 1].min())
    volume = np.pi * abs(np.sum((r[1:] ** 2 + r[:-1] ** 2) / 2 * np.diff(z)))
    return np.c_[r * np.sqrt(4 / 3 * np.pi / volume), z]


def distance_field(curve):
    """Signed distance to the outline on a (z, r) grid, negative inside."""
    r, z = np.arange(0, 2.6, STEP), np.arange(-0.3, 6.5, STEP)
    grid = np.stack(np.meshgrid(r, z), -1).reshape(-1, 2)
    d, i = cKDTree(curve).query(grid)
    along = np.gradient(curve, axis=0)[i]
    out = ((grid - curve[i]) * np.stack([along[:, 1], -along[:, 0]], -1)).sum(1) > 0
    return np.where(out, d, -d).reshape(len(z), len(r))


class Drop:
    def __init__(self, curve):
        self.field = distance_field(curve)
        self.slope = np.gradient(self.field, STEP)

    def look(self, table, r, z):
        return map_coordinates(table, [(z + 0.3) / STEP, r / STEP], order=1, mode="nearest")

    def normal(self, p):
        r = np.hypot(p[0], p[1])
        dz, dr = (self.look(s, r, p[2]) for s in self.slope)
        n = np.array([dr * p[0] / np.maximum(r, 1e-6), dr * p[1] / np.maximum(r, 1e-6), dz])
        return n / np.linalg.norm(n, axis=0)

    def march(self, p, d, sign, steps=45):
        """Walk along d until the surface is reached (from outside: sign 1, from inside: sign -1)."""
        for _ in range(steps):
            p = p + d * np.clip(sign * self.look(self.field, np.hypot(p[0], p[1]), p[2]), 1e-4, 0.5)
        return p

    def light(self, x, z, lamp=(0.36, 0.27)):
        """Share of the lamp seen at (x, z) through the drop, for a camera looking along y."""
        d = np.zeros((3, x.size))
        d[1] = 1
        p = self.march(np.array([x, np.full(x.size, -2.6), z]), d, 1)
        d, _ = refract(d, self.normal(p), 1 / WATER)
        p = self.march(p + 0.02 * d, d, -1)
        d, lost = refract(d, -self.normal(p), WATER)
        q = (abs(d[0]) / lamp[0]) ** 3 + (abs(d[2]) / lamp[1]) ** 3
        return np.where(lost | (d[1] <= 0), 0, 1 / (1 + np.clip(q, 0, 1e3) ** 3))


def refract(d, n, ratio):
    """Snell's law for unit vectors; n points against d. Also returns where the ray is totally reflected."""
    c = -(d * n).sum(0)
    k = 1 - ratio**2 * (1 - c**2)
    out = ratio * d + (ratio * c - np.sqrt(np.clip(k, 0, None))) * n
    return out / np.linalg.norm(out, axis=0), k < 0


def frame(curve, scale, size, plate, needle=None, seed=0):
    """Grey image of a drop with this outline. `scale` is px per drop radius, `plate` the row of the surface."""
    drop = Drop(curve)
    y, x = np.mgrid[: size[1], : size[0]] + 0.5
    u, z = (x - size[0] / 2) / scale, (plate - y) / scale
    image = 218 - 24 * u**2 / (size[0] / 2 / scale) ** 2 - 10 * (z / 6) ** 2
    if needle:
        width, tip = needle
        image += np.clip(width / 2 - abs(x - size[0] / 2) + 0.5, 0, 1) * (y < tip) * (30 - image)
    depth = -drop.look(drop.field, abs(u), z)
    cover = np.clip(0.5 + depth * scale, 0, 1)
    body = cover > 0
    seen = np.zeros_like(image)
    half = body & (u > 0)  # the picture is symmetric, trace one side
    seen[half] = drop.light(u[half], z[half])
    seen = np.maximum(seen, seen[:, ::-1]) * np.clip(depth / 0.09, 0, 1) ** 2  # the edge itself stays dark
    image += cover * (28 + 176 * gaussian_filter(seen, 0.8) - image)
    image += np.clip(y - plate + 0.5, 0, 1) * (24 - image)
    noise = np.random.default_rng(seed).normal(0, 1.3, image.shape)
    return np.clip(gaussian_filter(image, 0.8) + noise, 0, 255).astype("uint8")
