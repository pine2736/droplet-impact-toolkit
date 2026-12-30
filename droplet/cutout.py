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


def plate(grey) -> int | None:
    """Pixel row where a plate seen edge-on begins: the first of the rows that are dark across, down to the bottom."""
    drop, back = levels(grey)
    dark = (grey < (drop + back) / 2).mean(1) > 0.97
    return None if not dark[-1] else 0 if dark.all() else int(len(dark) - np.argmin(dark[::-1]))


def silhouette(grey, ground: int | None = None):
    """Mask of the largest dark body clear of the top edge (the needle hangs from there), bright window filled.

    `ground` is the pixel row of the plate, found by itself if it is seen edge-on. Everything from it down
    is dropped, and a window that opens onto the plate is closed along it.
    """
    drop, back = levels(grey)
    ground = plate(grey) if ground is None else ground
    # a quarter of the way down from the background, to keep the pale rim beside the window
    dark = ndimage.gaussian_filter(grey, 1) < back - 0.25 * (back - drop)
    if ground is not None:
        dark[ground:] = False
        dark[ground] = True
    dark = ndimage.binary_fill_holes(dark)
    if ground is not None:
        dark[ground] = False
    dark = ndimage.binary_opening(dark, iterations=2)
    label, n = ndimage.label(dark)
    size = np.bincount(label.ravel(), minlength=n + 1)
    size[0] = 0
    size[np.unique(label[0])] = 0
    if not size.any():
        raise ValueError("no drop found")
    return label == size.argmax()


def matte(grey, mask):
    """Opacity 0..1: solid inside, and in a thin band on the outline the share of dark in each pixel."""
    inside = ndimage.binary_erosion(mask, iterations=3)
    near = ndimage.binary_dilation(mask, iterations=2)
    back = np.median(grey[~ndimage.binary_dilation(mask, iterations=6)])
    drop = np.percentile(grey[mask & ~inside], 25)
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
    alpha, back = matte(grey, silhouette(grey, ground))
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
    """End points across the needle, averaged over the upper quarter of what hangs from the top edge."""
    grey = np.asarray(image.convert("L"), float)
    drop, back = levels(grey)
    label, _ = ndimage.label(ndimage.gaussian_filter(grey, 1) < (drop + back) / 2)
    top = np.bincount(label[0])
    top[0] = 0
    if not top.any():
        raise ValueError("no needle at the top edge")
    mask = label == top.argmax()
    rows = np.flatnonzero(mask.any(1))
    rows = rows[2 : max(len(rows) // 4, 3)]
    alpha, _ = matte(grey, mask)
    x0, x1 = np.mean([_ends(alpha[i], mask[i]) for i in rows], axis=0)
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
        try:
            with Image.open(path) as im:
                done.append(cut(im, ground))
        except ValueError as e:
            skipped.append(f"{path.name}: {e}")
            continue
        out.mkdir(exist_ok=True)
        done[-1].save(out / f"{path.stem}.png")
    return done, skipped
