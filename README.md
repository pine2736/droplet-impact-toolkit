<h1 align="center">Droplet Impact Toolkit</h1>

<p align="center">Films and force records of impacting drops, in one window</p>

<p align="center">
  <a href="#four-steps">Four steps</a> · <a href="#try-it">Try it</a> · <a href="#definitions">Definitions</a> · <a href="README_zh.md">中文</a>
</p>

<p align="center"><img src="docs/demo.gif" width="880" alt="A drop lands, spreads and throws up a jet while its force on the plate is drawn beside it; the two peaks are marked as the film passes them"></p>

A drop that hits a plate pushes on it twice: once when it lands, and again when it recoils and throws up a jet. This tool puts the film and the force side by side and takes both through to the scaled result. It grew out of the scripts I wrote for my undergraduate thesis on non-Newtonian drops, where every condition had several repeats, each with a film and a force record.

The pictures here use the synthetic data from [`examples/`](examples/), not measurements: force pulses with noise added, and a film ray-traced from outlines I placed by hand.

## Four steps

**1. Size the drop.** The needle sets the scale, and the outline gives both axes in every image up to the contact. If an outline is unclear, draw the line yourself with two clicks. On the synthetic films the diameter comes out within 0.5%.

<p align="center"><img src="docs/size.png" width="820" alt="Step 1: the drop with its two axes, the mean diameter, and the axes over time"></p>

**2. Cut it out.** Background and needle are removed, the bright window inside the drop stays. Save single transparent PNGs, or the whole sequence as one sheet for a figure. It is a threshold with soft edges, no trained model, so the back light has to be even.

<p align="center"><img src="docs/cutout.png" width="820" alt="Step 2: fifteen cut-outs of one impact, from the fall to the rebound"></p>

**3. Read the force.** Shown at the top. The baseline is removed, the signal filtered, and the contact and both peaks are found. Any of the three can be moved with a click, or by one sample at a time.

**4. Compare.** All runs in scaled form, with means and error bars. If a density, a surface tension or a diameter was wrong, correct it in the table and the plots follow. The points can be saved in a layout that Origin opens directly.

<p align="center"><img src="docs/compare.png" width="820" alt="Step 4: second peak against Weber number for three fluids, and their force curves"></p>

## Try it

```bash
pip install -e .
python examples/make_demo.py demo     # synthetic films and force records, takes under a minute
python -m droplet app demo
```

Space plays the film, the arrow keys step through it, Ctrl+wheel zooms. Steps 2 and 3 also run without the window, for a whole folder at once:

```bash
python -m droplet cutout demo/images/water_0.6 --strip strip.png --every 6
python -m droplet peaks demo/force -o summary.xlsx
```

**Your own data** goes into one folder like `demo`:

- `images/`: one sub-folder per film. Name it `fluid_U0`, such as `water_0.6`, and it is shown beside the force records of that condition.
- `force/`: two-column CSV files (time in s, signal in V) named `fluid_D0_U0_run.csv`, such as `water_2.45_0.6_run1.csv`, with *D*<sub>0</sub> in mm and *U*<sub>0</sub> in m/s.

Fluid properties are in [`physics.py`](droplet/physics.py), the sensor's calibration factor in [`signal.py`](droplet/signal.py). The low-pass is set to 2 kHz, at which no peak can come out narrower than about 0.27 ms; raise it if your second peak is sharper.

## Definitions

| Quantity | Definition |
|---|---|
| Diameter | *D*<sub>0</sub> = (*D*<sub>h</sub>² *D*<sub>v</sub>)<sup>1/3</sup> |
| Weber number | *We* = *ρU*<sub>0</sub>²*D*<sub>0</sub> / *σ* |
| Scaled force | *F*\* = *F* / (*ρU*<sub>0</sub>²*D*<sub>0</sub>²) |
| Inertial time | *τ*<sub>ρ</sub> = *D*<sub>0</sub> / *U*<sub>0</sub> |
| Capillary time | *τ*<sub>γ</sub> = (*ρD*<sub>0</sub>³ / *σ*)<sup>1/2</sup> |

Run `python -m pytest` to check the measurements against the values the synthetic data was made with.
