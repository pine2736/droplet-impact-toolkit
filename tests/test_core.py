import numpy as np
import pandas as pd
import pytest
from PIL import Image

from droplet.cutout import axes, cut, cut_folder, needle, plate, silhouette, strip
from droplet.physics import FLUIDS, Fluid, Impact, equivalent_diameter
from droplet.signal import Record, calibrate, find_contact, find_impact_peaks, load, lowpass, parse_name
from droplet.table import group_stats, log_ticks, origin_table, rescale, summarise, summary_row
from examples.make_demo import CONTACT, DIAMETER, PLATE, PX_PER_MM, stretch
from examples.make_demo import main as make_demo

DT = 1e-5


def test_groups_of_a_water_drop():
    i = Impact(Fluid(1000.0, 0.072), 2e-3, 1.0)
    assert i.weber == pytest.approx(27.78, abs=0.01)
    assert i.tau_rho == pytest.approx(2e-3)
    assert i.tau_gamma == pytest.approx(10.54e-3, abs=1e-5)
    assert i.force == pytest.approx(4e-3)
    assert equivalent_diameter(2.0, 2.0) == pytest.approx(2.0)


def test_file_name():
    assert parse_name("a/2000ppm_2.39_1.25_run1.csv") == ("2000ppm", 2.39, 1.25)
    with pytest.raises(ValueError):
        parse_name("oil_2.39_1.25.csv")


@pytest.mark.parametrize("cutoff", [2000.0, 3000.0])
def test_lowpass_cuts_at_the_requested_frequency(cutoff):
    t = np.arange(20000) * DT
    gain = {f: np.ptp(lowpass(np.sin(2 * np.pi * f * t), DT, cutoff)[500:-500]) / 2
            for f in (cutoff / 4, cutoff, 2 * cutoff)}
    assert gain[cutoff / 4] > 0.98
    assert gain[cutoff] == pytest.approx(0.5, abs=0.02)
    assert gain[2 * cutoff] < 0.01


def test_lowpass_does_not_move_a_peak():
    t = np.arange(4000) * DT
    pulse = np.exp(-(((t - 0.02) / 0.001) ** 2))
    assert np.argmax(lowpass(pulse, DT, 2000)) == np.argmax(pulse)


@pytest.fixture(scope="module")
def demo(tmp_path_factory):
    root = tmp_path_factory.mktemp("demo")
    make_demo(root)
    return root


def test_contact_is_found_within_a_tenth_of_a_millisecond(demo):
    for path in (demo / "force").glob("*.csv"):
        rec = load(path)
        assert abs(rec.t[find_contact(rec.v)] - CONTACT) < 1e-4, path.name


def test_peaks_of_the_synthetic_data(demo):
    table, errors = summarise(demo / "force")
    assert not errors and len(table) == 45
    # the generator puts F1* = 0.82 at t1 = 0.30 tau_rho and F2 at t2 = 0.42 tau_gamma
    assert table["t2/τγ"].dropna().between(0.40, 0.44).all()
    slow = table[table["We"] < 30]
    assert slow["F1*"].between(0.75, 0.88).all() and slow["t1/τρ"].between(0.26, 0.34).all()
    f2 = table[table["We"] > 20].groupby("fluid")["F2*"].mean()
    assert f2["water"] > f2["2000ppm"] > f2["6000ppm"]


def test_flat_response_has_no_second_peak():
    t = np.arange(4000) * DT
    x = np.clip(t - 0.01, 0, None) / 0.001
    rec = Record(None, t, x * np.exp(1 - x), "water", Impact(FLUIDS["water"], 2.4e-3, 1.0))
    first, second = find_impact_peaks(calibrate(rec, contact=0.01))
    assert first.t == pytest.approx(0.001, abs=1e-4)
    assert second is None


def test_silent_record_is_an_error():
    with pytest.raises(ValueError):
        find_contact(np.random.default_rng(0).normal(0, 1e-3, 4000))


def test_bad_files_are_reported(tmp_path):
    (tmp_path / "notes.csv").write_text("x\n")
    table, errors = summarise(tmp_path)
    assert table.empty and "notes.csv" in errors[0]


def test_rescale_equals_scaling_with_the_right_values_from_the_start(demo):
    rec = load(next((demo / "force").glob("2000ppm*2.4_*.csv")))
    peaks = find_impact_peaks(calibrate(rec))
    new, d_new = Fluid(1010.0, 0.068), 2.5e-3
    corrected = Record(rec.path, rec.t, rec.v, rec.fluid, Impact(new, d_new, rec.impact.u))
    want = pd.DataFrame([summary_row(corrected, *peaks)])
    got = rescale(pd.DataFrame([summary_row(rec, *peaks)]), rec.impact.fluid, rec.impact.d, new, d_new)
    pd.testing.assert_frame_equal(got, want)


def test_statistics_and_origin_layout():
    df = pd.DataFrame({"We": [10, 10, 10, 20], "F1*": [1.0, 2.0, 3.0, 4.0]})
    g = group_stats(df, "We", "F1*")
    assert g["F1*"].tolist() == [2.0, 4.0] and g["error"].tolist() == [1.0, 0.0] and g["n"].tolist() == [3, 1]
    assert group_stats(df, "We", "F1*", "sem")["error"][0] == pytest.approx(1 / np.sqrt(3))
    o = origin_table([("a", g), ("b", g)], "We", "F1*")
    assert list(o) == ["We", "a", "a error", "b", "b error"] and len(o) == 5


@pytest.mark.parametrize("k", [0, 6, 15])
def test_axes_of_the_drop_to_half_a_percent(demo, k):
    with Image.open(demo / "images" / "water_0.6" / f"image{k:03d}.png") as im:
        (a, b), (c, d) = axes(im)
        (e, _), (f, _) = needle(im)
    assert (f - e) / PX_PER_MM == pytest.approx(0.41, rel=0.01)
    assert (b[0] - a[0]) / PX_PER_MM == pytest.approx(DIAMETER["water"] * stretch(k), rel=0.005)
    assert (d[1] - c[1]) / PX_PER_MM == pytest.approx(DIAMETER["water"] / stretch(k) ** 2, rel=0.005)


@pytest.mark.parametrize("fluid", DIAMETER)
def test_outline_through_the_whole_impact(demo, fluid):
    """The drop keeps its volume, so the silhouette, turned about its axis, must give it back in every image."""
    for path in sorted((demo / "images" / f"{fluid}_0.6").iterdir())[::3]:
        grey = np.asarray(Image.open(path), float)
        assert plate(grey) == PLATE
        volume = np.pi / 4 * (silhouette(grey).sum(1) ** 2).sum() / PX_PER_MM**3
        assert (6 * volume / np.pi) ** (1 / 3) == pytest.approx(DIAMETER[fluid], rel=0.03), path.name


def test_cutout_keeps_the_window_and_drops_the_needle(demo):
    with Image.open(demo / "images" / "water_0.6" / "image006.png") as im:
        alpha = np.asarray(cut(im).getchannel("A"))
    assert (alpha[:83] == 0).all()  # the needle
    rows, cols = np.nonzero(alpha)
    assert alpha[int(rows.mean()), int(cols.mean())] == 255  # the bright window


def test_window_open_to_the_plate():
    y, x = np.mgrid[:200, :300]
    grey = np.full((200, 300), 220.0)
    body = (x - 150) ** 2 + (y - 180) ** 2 < 60**2
    grey[body] = 40
    grey[(abs(x - 150) < 40) & (y > 150)] = 215
    grey[180:] = 30  # the plate
    mask = silhouette(grey, ground=180)
    assert mask[170, 150] and not mask[180:].any()
    assert mask.sum() == pytest.approx((body & (y < 180)).sum(), rel=0.03)


def test_folder_and_strip(tmp_path, demo):
    for k in (2, 8):
        (tmp_path / f"{k}.png").write_bytes((demo / "images" / "water_0.6" / f"image{k:03d}.png").read_bytes())
    Image.new("L", (100, 100), 200).save(tmp_path / "blank.png")
    done, skipped = cut_folder(tmp_path)
    assert [p.name for p in sorted((tmp_path / "cutout").iterdir())] == ["2.png", "8.png"]
    assert len(skipped) == 1 and "blank" in skipped[0]
    assert strip(done).width > 2 * 140


def test_log_axis_has_round_ticks():
    assert log_ticks([12, 200]) == [20, 50, 100, 200]
    assert log_ticks([0.031, 0.081]) == pytest.approx([0.03, 0.04, 0.05, 0.06, 0.07, 0.08])
    assert len(log_ticks([0.80, 0.83])) >= 2
