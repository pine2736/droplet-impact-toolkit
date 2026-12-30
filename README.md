<h1 align="center">Droplet Impact Toolkit</h1>

<p align="center">From high-speed images and force signals to scaled results, in one window</p>

<p align="center">
  <a href="#features">Features</a> · <a href="#usage">Usage</a> · <a href="#definitions">Definitions</a> · <a href="README_zh.md">中文</a>
</p>

<p align="center"><img src="docs/demo.gif" width="800" alt="A water drop lands, spreads and rebounds, while the measured force on the plate is drawn beside it"></p>

<p align="center"><sub>A water drop on a superhydrophobic plate, <i>We</i> ≈ 21. Film and force are measurements of the same condition, taken separately.</sub></p>

A drop that hits a plate pushes on it twice: once when it lands, and again when it recoils and throws up a jet. This toolkit measures the drop in the images, finds both force peaks in the sensor signal, and compares runs in scaled form. It was written for an undergraduate thesis on the impact of non-Newtonian drops.

## Features

**Drop size.** The needle gives the scale and the outline gives both axes, for every image up to the contact. Any line can also be drawn by hand.

<p align="center"><img src="docs/size.png" width="760" alt="A falling drop with its two axes marked, and the axes over time"></p>

**Cut-outs.** The background and the needle are removed, and the bright window inside the drop is kept. The result is saved as transparent PNGs or as one sheet. The method is a threshold with soft edges, so the back light has to be even.

<p align="center"><img src="docs/cutout.png" width="760" alt="Ten cut-outs of one impact, from the fall to the rebound"></p>

**Force peaks.** The impacts in a recording are located, the baseline is removed, the signal is filtered, and the contact and both peaks are marked. Each mark can be moved by hand, with the film beside it.

<p align="center"><img src="docs/force.png" width="760" alt="The force page: film on the left, raw and filtered force with both peaks on the right"></p>

**Comparison.** All runs in scaled form, with the mean and standard deviation of the repeats. Fluid properties can be corrected afterwards. The data are saved for Excel or Origin.

<p align="center"><img src="docs/compare.png" width="600" alt="Both force peaks against the Weber number, and force curves at five Weber numbers"></p>

## Usage

```bash
pip install -e .
python -m zipfile -e examples/water.zip examples
python -m droplet app examples/water
```

On Ubuntu, Qt also needs `sudo apt install libxcb-cursor0`.

Space plays the film, the arrow keys step through it, and Ctrl+wheel zooms. Two of the steps also run on a whole folder from the command line:

```bash
python -m droplet cutout examples/water/images/water_0.782 --strip strip.png --every 8
python -m droplet peaks examples/water/force -o summary.xlsx
```

[`examples/`](examples/) holds measured water drops: two films and 27 force records. Other data go into a folder of the same form:

| Folder | Content | Name |
|---|---|---|
| `images/` | one sub-folder of images per film | `fluid_U0`, such as `water_0.782` |
| `force/` | CSV files with time (s) and signal (V) | `fluid_D0_U0_run`, such as `water_2.42_0.782_run1.csv` |

*D*<sub>0</sub> is in mm and *U*<sub>0</sub> in m/s. Fluid properties are set in [`physics.py`](droplet/physics.py), the calibration of the sensor in [`signal.py`](droplet/signal.py). The low-pass filter is at 2 kHz by default; a sharp second peak needs a higher value.

## Definitions

| Quantity | Definition |
|---|---|
| Diameter | *D*<sub>0</sub> = (*D*<sub>h</sub>² *D*<sub>v</sub>)<sup>1/3</sup> |
| Weber number | *We* = *ρU*<sub>0</sub>²*D*<sub>0</sub> / *σ* |
| Scaled force | *F*\* = *F* / (*ρU*<sub>0</sub>²*D*<sub>0</sub>²) |
| Inertial time | *τ*<sub>ρ</sub> = *D*<sub>0</sub> / *U*<sub>0</sub> |
| Capillary time | *τ*<sub>γ</sub> = (*ρD*<sub>0</sub>³ / *σ*)<sup>1/2</sup> |

Tests: `python -m pytest`
