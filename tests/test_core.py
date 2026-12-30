import numpy as np
import pandas as pd
import pytest
from PIL import Image

from droplet.cutout import axes, cut, cut_folder, needle, plate, silhouette, strip
from droplet.physics import FLUIDS, Fluid, Impact, equivalent_diameter
from droplet.project import Project
from droplet.signal import Record, calibrate, find_contact, find_impact_peaks, find_impacts, load, lowpass, parse_name
from droplet.table import group_stats, log_ticks, origin_table, rescale, summarise, summary_row

DT = 1e-5


# ---- scaling and filter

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


@pytest.mark.parametrize("dt", [1e-5, 8e-6, 4e-6])
def test_lowpass_cuts_at_the_requested_frequency_at_any_sampling_rate(dt):
    t = np.arange(40000) * dt
    gain = {f: np.ptp(lowpass(np.sin(2 * np.pi * f * t), dt, 2000)[1000:-1000]) / 2 for f in (500, 2000, 4000)}
    assert gain[500] > 0.98
    assert gain[2000] == pytest.approx(0.5, abs=0.02)
    assert gain[4000] < 0.01


def test_lowpass_does_not_move_a_peak():
    t = np.arange(4000) * DT
    pulse = np.exp(-(((t - 0.02) / 0.001) ** 2))
    assert np.argmax(lowpass(pulse, DT, 2000)) == np.argmax(pulse)


# ---- impacts in a recording, against signals with a known answer

def pulses(at, seconds=3.0, height=0.06):
    """Drifting signal with noise; two pulses and a small rebound follow every impact."""
    rng = np.random.default_rng(1)
    t = np.arange(0, seconds, DT)
    v = 0.4 * np.sin(1.3 * t) - 0.2 * t + rng.normal(0, 0.0012, t.size)
    for t0 in at:
        x = np.clip(t - t0, 0, None) / 0.0008
        v += height * (x * np.exp(1 - x) + 0.5 * np.exp(-(((t - t0 - 0.0057) / 0.0004) ** 2)) * (t > t0))
        v += 0.02 * np.exp(-(((t - t0 - 0.05) / 0.002) ** 2))
    return t, v


def test_every_drop_in_a_drifting_recording():
    at = [0.4123, 1.2, 2.3307]
    t, v = pulses(at)
    assert t[find_impacts(t, v)] == pytest.approx(at, abs=1e-4)


def test_a_knock_is_no_impact():
    t, v = pulses([1.0])
    v += 0.3 * np.exp(-np.clip(t - 2, 0, None) / 0.002) * np.sin(2 * np.pi * 400 * (t - 2)) * (t > 2)
    assert t[find_impacts(t, v)] == pytest.approx([1.0], abs=1e-4)


def test_peaks_of_a_known_signal():
    t, v = pulses([1.0])
    first, second = find_impact_peaks(calibrate(Record(None, t, v, "water", Impact(FLUIDS["water"], 2.4e-3, 0.8))))
    assert (first.t, second.t) == pytest.approx((0.0008, 0.0057), abs=1.5e-4)
    assert first.f == pytest.approx(0.05 * 0.06, rel=0.04) and second.f == pytest.approx(0.05 * 0.03, rel=0.12)


def test_flat_response_has_no_second_peak():
    t = np.arange(4000) * DT
    x = np.clip(t - 0.01, 0, None) / 0.001
    first, second = find_impact_peaks(calibrate(Record(None, t, x * np.exp(1 - x), "water", Impact(FLUIDS["water"], 2.4e-3, 1.0)), contact=0.01))
    assert first.t == pytest.approx(0.001, abs=1e-4)
    assert second is None


def test_silent_record_is_an_error():
    with pytest.raises(ValueError):
        find_contact(np.arange(4000) * DT, np.random.default_rng(0).normal(0, 1e-3, 4000))


def test_bad_files_are_reported(tmp_path):
    (tmp_path / "notes.csv").write_text("x\n")
    (tmp_path / "water_2.4_1.csv").write_text("time,volts\n")
    table, errors = summarise(tmp_path)
    assert table.empty and len(errors) == 2 and "notes.csv" in errors[0]


# ---- the measured water drops

def test_measured_peaks_follow_the_known_scaling(water):
    table, errors = summarise(water / "force")
    assert not errors and len(table) == 27
    assert table["F1*"].between(0.6, 1.05).all()
    assert table[table["We"] > 30]["F1*"].mean() == pytest.approx(0.78, abs=0.05)
    clear = table[table["We"] < 60]
    assert clear["t2/τγ"].between(0.37, 0.45).all()
    mean = table.groupby("We")["F2*"].mean()
    assert (mean.diff().dropna() < 0).all()


def test_measured_drop_against_its_needle(water):
    film = next(f for f in Project(water).films if f.name == "water_0.537")
    for i in range(len(film.images)):
        film.measure(i)
    sizes = film.sizes()
    assert set(sizes["unit"]) == {"mm"} and len(sizes) == 16
    assert sizes["D0"].mean() == pytest.approx(2.45, abs=0.06) and sizes["D0"].std() < 0.04


def test_measured_film_is_cut_out_from_the_fall_to_the_rebound(water):
    film = next(f for f in Project(water).films if f.name == "water_0.782")
    assert film.touch == 10
    width = {}
    for i in range(0, 80, 5):
        with Image.open(film.images[i]) as im:
            box = cut(im, film.ground).getchannel("A").getbbox()
        assert box[3] <= film.ground
        width[i] = box[2] - box[0]
    assert max(width, key=width.get) in (25, 30)  # the flattest drop


# ---- drawn images with a known answer

def drawn(a=60.0, b=66.0, size=(320, 400), at=(200, 150), light=True):
    """An ellipse with a bright window, a needle, a plate, and the dark corners of a round back light."""
    y, x = np.mgrid[: size[0] * 4, : size[1] * 4] / 4 + 0.125
    r = np.hypot((x - at[0]) / a, (y - at[1]) / b)
    grey = np.where(r < 1, 15.0, 235.0)
    grey[(abs(x - at[0]) < 0.6 * a) & (abs(y - at[1]) < 0.2 * b)] = 230
    grey[(abs(x - at[0]) < 6) & (y < 50)] = 10
    grey[y > 260] = 10
    if light:
        grey *= np.clip((230 - np.hypot(x - 200, y - 160)) / 30, 0, 1)
    return Image.fromarray(grey.reshape(size[0], 4, size[1], 4).mean((1, 3)).round().astype("uint8"))


@pytest.mark.parametrize("light", [False, True])
def test_axes_needle_and_plate_of_a_drawing(light):
    im = drawn(light=light)
    (a, b), (c, d) = axes(im)
    (e, _), (f, _) = needle(im)
    assert b[0] - a[0] == pytest.approx(120, rel=0.005) and d[1] - c[1] == pytest.approx(132, rel=0.005)
    assert f - e == pytest.approx(12, rel=0.03)
    assert plate(np.asarray(im, float)) == pytest.approx(260, abs=2)


def test_cutout_keeps_the_window_and_drops_the_needle():
    alpha = np.asarray(cut(drawn()).getchannel("A"))
    assert (alpha[:80] == 0).all() and (alpha[258:] == 0).all()
    assert alpha[150, 200] == 255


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


def test_folder_and_strip(tmp_path):
    drawn().save(tmp_path / "1.png")
    drawn(a=70, b=50).save(tmp_path / "2.png")
    Image.new("L", (400, 320), 200).save(tmp_path / "blank.png")
    done, skipped = cut_folder(tmp_path)
    assert [p.name for p in sorted((tmp_path / "cutout").iterdir())] == ["1.png", "2.png"]
    assert len(skipped) == 1 and "blank" in skipped[0]
    assert strip(done).width > 2 * 140


# ---- tables

def test_rescale_equals_scaling_with_the_right_values_from_the_start(water):
    rec = load(water / "force" / "water_2.42_0.782_run1.csv")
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


def test_log_axis_has_a_few_round_ticks():
    assert log_ticks([12, 200]) == [20, 50, 100, 200]
    assert log_ticks([13, 93]) == [20, 50, 100]
    assert 3 <= len(log_ticks([0.031, 0.081])) <= 5
    assert len(log_ticks([0.80, 0.83])) >= 2
