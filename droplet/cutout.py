"""Cut the drop out of backlit high-speed images: transparent PNGs, a time strip, its axes and the needle."""

from __future__ import annotations

from pathlib import Path

import numpy as np
from PIL import Image
from scipy import ndimage

IMAGES = {".png", ".bmp", ".jpg", ".jpeg", ".tif", ".tiff"}


def levels(grey) -> tuple[float, float]:
    """Typical grey of the dark drop and of the bright background, split by Otsu's threshold."""
    count, edge = np.histogram(grey, bins=256)
    mid = (edge[1:] + edge[:-1]) / 2
    n0, s0 = np.cumsum(count), np.cumsum(count * mid)
    n1, s1 = n0[-1] - n0, s0[-1] - s0
    ok = (n0 > 0) & (n1 > 0)
    spread = np.zeros(256)
    spread[ok] = n0[ok] * n1[ok] * (s0[ok] / n0[ok] - s1[ok] / n1[ok]) ** 2
    dark = grey <= mid[spread.argmax()]
    if dark.all() or not dark.any():  # a blank image
        return float(grey.min()), float(grey.min())
    return float(np.median(grey[dark])), float(np.median(grey[~dark]))


def _dark(grey):
    """Everything darker than the back light, down to the pale rim beside the window of the drop."""
    drop, back = levels(grey)
    return ndimage.gaussian_filter(grey, 1) < back - 0.15 * (back - drop)


def plate(grey) -> int | None:
    """Pixel row where a plate seen edge-on begins: from there down, the lit part of the image is dark across."""
    dark = _dark(grey)
    lit = ~dark.all(0)
    if not lit.any():
        return None
    across = dark[:, lit].mean(1) > 0.8
    return int(len(across) - np.argmin(across[::-1])) if across[-1] and not across.all() else None


def _clear_edges(dark, bottom=True):
    """Drop what hangs in from the edges: the needle, and the dark corners of a round back light."""
    label, _ = ndimage.label(dark)
    sides = [label[0], label[:, 0], label[:, -1]] + ([label[-1]] if bottom else [])
    return dark & ~np.isin(label, np.setdiff1d(np.concatenate(sides), 0))


def silhouette(grey, ground: int | None = None, satellites=False):
    """Mask of the largest dark body clear of the edges, bright window filled; with satellites, of the small drops too.

    `ground` is the pixel row of the plate, found by itself if it is seen edge-on. Everything from it down
    is dropped, and a window that opens onto the plate is closed along it.
    """
    ground = plate(grey) if ground is None else ground
    dark = _dark(grey)
    if ground is None:
        dark = ndimage.binary_fill_holes(_clear_edges(dark))
    else:
        # just above the plate the dark corners and a flat drop run together: keep there only what is below the drop
        low = max(ground - 12, 1)
        above = _clear_edges(dark[:low], bottom=False)
        under = ndimage.binary_dilation(above[-1], iterations=16)
        body = np.zeros_like(dark)
        body[:low] = above
        body[low:ground] = dark[low:ground] & under
        dark = body
        dark[ground] = True
        dark = ndimage.binary_fill_holes(dark)
        dark[ground] = False
    dark = ndimage.binary_opening(dark, iterations=2)
    label, n = ndimage.label(dark)
    size = np.bincount(label.ravel(), minlength=n + 1)
    size[0] = 0
    if size.max() < 100:  # specks of dust
        raise ValueError("no drop found")
    return np.isin(label, np.flatnonzero(size > 0.01 * size.max())) if satellites else label == size.argmax()


def matte(grey, mask):
    """Opacity 0..1: solid inside, and in a thin band on the outline the share of dark in each pixel."""
    rows, cols = np.flatnonzero(mask.any(1)), np.flatnonzero(mask.any(0))
    near = slice(max(rows[0] - 20, 0), rows[-1] + 21), slice(max(cols[0] - 20, 0), cols[-1] + 21)
    out = np.zeros(grey.shape)
    out[near], back = _matte(grey[near], mask[near])
    return out, back


def _matte(grey, mask):
    inside = ndimage.binary_erosion(mask, iterations=3)
    near = ndimage.binary_dilation(mask, iterations=2)
    drop = np.percentile(grey[mask & ~inside], 25)
    around = grey[~ndimage.binary_dilation(mask, iterations=6)]
    back = np.median(around[around > (drop + around.max()) / 2])  # not the plate
    raw = np.where(near, (back - grey) / (back - drop), 0)
    alpha = np.where(near, raw, 0)
    # the bright window must not show through where the rim is thinner than the band
    for level in np.linspace(0.1, 1, 19):
        alpha[ndimage.binary_fill_holes(raw >= level) & (alpha < level)] = level
    alpha[alpha < 0.05] = 0
    alpha[inside] = 1
    return alpha.clip(0, 1), back


def cut(image: Image.Image, ground: int | None = None) -> Image.Image:
    """The drop alone, on a transparent background."""
    grey = np.asarray(image.convert("L"), float)
    ground = plate(grey) if ground is None else ground
    alpha, back = matte(grey, silhouette(grey, ground, satellites=True))
    if ground is not None:
        alpha[ground:] = 0
    # take the background's share out of the edge pixels, so no bright fringe shows on another colour
    colour = np.where(alpha > 0.02, (grey - (1 - alpha) * back) / np.maximum(alpha, 0.02), 0)
    return Image.fromarray(np.dstack([colour.clip(0, 255), alpha * 255]).round().astype("uint8"), "LA")


def _ends(opacity, mask):
    """Both ends of a row to a fraction of a pixel: the partly covered pixels count by their share."""
    x = np.flatnonzero(mask)
    a, b = x[0] + 4, x[-1] - 3
    return a - opacity[max(a - 9, 0) : a].sum(), b + opacity[b : b + 9].sum()


def axes(image: Image.Image, ground: int | None = None):
    """End points ((x, y), (x, y)) of the widest row and of the tallest column, in pixels from the corner."""
    grey = np.asarray(image.convert("L"), float)
    mask = silhouette(grey, ground)
    alpha, _ = matte(grey, mask)

    def longest(a, m):
        length = m.sum(1)
        i = int(round(np.flatnonzero(length == length.max()).mean()))
        return i + 0.5, *_ends(a[max(i - 1, 0) : i + 2].mean(0), m[i])

    y, x0, x1 = longest(alpha, mask)
    x, y0, y1 = longest(alpha.T, mask.T)
    return ((x0, y), (x1, y)), ((x, y0), (x, y1))


def needle(image: Image.Image):
    """End points across the needle, at half the depth of its edges, from the upper half of what hangs in at the top."""
    grey = np.asarray(image.convert("L"), float)
    black, back = np.percentile(grey, 1), levels(grey)[1]
    label, _ = ndimage.label(ndimage.gaussian_filter(grey, 1) < black + 0.25 * (back - black))
    top = np.bincount(label[0])
    top[[0, label[0, 0], label[0, -1]]] = 0  # nor the dark corners
    if not top.any():
        raise ValueError("no needle at the top edge")
    mask = label == top.argmax()
    rows = np.flatnonzero(mask.any(1))
    rows = rows[: max(len(rows) // 2, 1)]
    ends = []
    for i in rows:
        x = np.flatnonzero(mask[i])
        a, b = max(x[0] - 6, 0), x[-1] + 7
        line, m = grey[i, a:b], len(range(a, b)) // 2
        left, right = line[:m], line[m:]
        lo = line.min()
        ends.append((a + np.interp(-(lo + left.max()) / 2, -left, np.arange(m) + 0.5),
                     a + m + np.interp((lo + right.max()) / 2, right, np.arange(len(right)) + 0.5)))
    x0, x1 = np.median(ends, axis=0)
    return (x0, rows.mean()), (x1, rows.mean())


def strip(images: list[Image.Image], gap=16) -> Image.Image:
    """Cut-outs side by side on white, all cropped to the same window so that heights compare."""
    boxes = np.array([im.getchannel("A").getbbox() for im in images])
    top, bottom, width = boxes[:, 1].min(), boxes[:, 3].max(), (boxes[:, 2] - boxes[:, 0]).max()
    out = Image.new("L", (len(images) * (width + gap) + gap, bottom - top + 2 * gap), 255)
    for i, (im, box) in enumerate(zip(images, boxes)):
        part = im.crop((box[0], top, box[2], bottom))
        x = gap + i * (width + gap) + (width - part.width) // 2
        out.paste(part.convert("L"), (x, gap), part.getchannel("A"))
    return out


def cut_folder(folder, ground=None):
    """Write FOLDER/cutout/*.png for every image. Returns the cut-outs and the images without a drop."""
    folder, done, skipped = Path(folder), [], []
    out = folder / "cutout"
    for path in sorted(p for p in folder.iterdir() if p.suffix.lower() in IMAGES):
        if ground is None:  # the camera stands still, so the plate of the first image holds for all
            with Image.open(path) as im:
                ground = plate(np.asarray(im.convert("L"), float))
        try:
            with Image.open(path) as im:
                done.append(cut(im, ground))
        except ValueError as e:
            skipped.append(f"{path.name}: {e}")
            continue
        out.mkdir(exist_ok=True)
        done[-1].save(out / f"{path.stem}.png")
    return done, skipped
