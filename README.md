<h1 align="center">Droplet Impact Toolkit</h1>

<p align="center">From high-speed images and force signals to scaled, plotted results</p>

<p align="center">
  <a href="#the-four-steps">The four steps</a> · <a href="#try-it">Try it</a> · <a href="#definitions">Definitions</a> · <a href="README_zh.md">中文</a>
</p>

<p align="center"><img src="docs/demo.gif" width="880" alt="The four steps in the real windows: size the drop, cut it out, read the force, compare in scaled form"></p>

When a drop hits a plate, the plate feels two force peaks: one as the drop lands and one as it recoils. This toolkit covers the whole path from the raw recordings to that result. I wrote it for my undergraduate thesis on the impact of non-Newtonian drops, where every condition meant several repeats, each with a film and a force record, and doing it by hand was slow and hard to repeat.

All pictures here come from the synthetic data set in [`examples/`](examples/make_demo.py), not from measurements.

## The four steps

### 1. Size the drop

<p align="center"><img src="docs/diameter.png" width="760" alt="Window for measuring the drop diameter"></p>

The needle sets the scale. One button measures the needle and both axes of the drop from its outline to a fraction of a pixel; two clicks per line do the same by hand when the outline is unclear. On the synthetic images, the automatic diameter is within 1% of the true one.

### 2. Cut it out

<p align="center"><img src="docs/cutout.png" width="640" alt="Six cut-out drops side by side"></p>

Removes the background and the needle, keeps the bright window inside the drop, and saves transparent PNGs. It also lines the cut-outs up as a time strip, ready for a figure. The method is a threshold plus an opacity estimate along the outline, so it needs even back light but no trained model.

### 3. Read the force

<p align="center"><img src="docs/force.png" width="820" alt="Window for checking force recordings"></p>

Subtracts the baseline before impact, filters the signal, finds the contact and picks both peaks. A folder can be processed in one go, then checked run by run: any pick can be moved with a click or by one sample at a time. Results go to one Excel table.

### 4. Compare in scaled form

<p align="center"><img src="docs/scaling.png" width="760" alt="Log-log plot of the summary table in the browser"></p>

Plots any two quantities of the table with means and error bars. If a density, surface tension or diameter turns out to be wrong, correct it on the page and every scaled value follows, without going back to the raw signals. The plotted points can be downloaded in a layout that Origin opens directly.

## Try it

```bash
pip install -e .
python examples/make_demo.py demo                       # synthetic images and force records

python -m droplet diameter demo/images                  # 1. measure
python -m droplet cutout demo/images/water_0.6 --strip strip.png --every 4   # 2. cut out
python -m droplet peaks demo/force -o summary.xlsx      # 3. whole folder
python -m droplet force demo/force                      #    check run by run
python -m droplet plot summary.xlsx                     # 4. open http://127.0.0.1:8050
```

**Your own data.** Images: one sub-folder per condition. Force records: two-column CSV files (time in s, signal in V) named `fluid_D0_U0_run.csv`, with *D*<sub>0</sub> in mm and *U*<sub>0</sub> in m/s, for example `water_2.45_1.3_run1.csv`. Fluid properties are in [`physics.py`](droplet/physics.py) and the sensor's calibration factor in [`signal.py`](droplet/signal.py).

**Choosing the cut-off.** The default is a 2 kHz low-pass. No peak can come out narrower than about 0.27 ms at that setting, so raise it if the second peak is sharper than this.

## Definitions

| Quantity | Definition |
|---|---|
| Diameter | *D*<sub>0</sub> = (*D*<sub>h</sub>² *D*<sub>v</sub>)<sup>1/3</sup> |
| Weber number | *We* = *ρU*<sub>0</sub>²*D*<sub>0</sub> / *σ* |
| Scaled force | *F*\* = *F* / (*ρU*<sub>0</sub>²*D*<sub>0</sub>²) |
| Inertial time | *τ*<sub>ρ</sub> = *D*<sub>0</sub> / *U*<sub>0</sub> |
| Capillary time | *τ*<sub>γ</sub> = (*ρD*<sub>0</sub>³ / *σ*)<sup>1/2</sup> |

`tests/` checks the filter's cut-off, the contact time, the peak picks, the cut-out and the scaling against known values: `python -m pytest`.
