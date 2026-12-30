import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pandas as pd
import pytest

pytest.importorskip("PySide6.QtWidgets")
from PySide6.QtWidgets import QApplication, QFileDialog

from droplet.app.look import style
from droplet.app.window import Window
from examples.make_demo import CONTACT, DIAMETER, TOUCH
from examples.make_demo import main as make_demo


@pytest.fixture(scope="module")
def window(tmp_path_factory):
    root = tmp_path_factory.mktemp("demo")
    make_demo(root, films=("water",))
    app = QApplication.instance() or QApplication([])
    style(app)
    w = Window()
    w.show()
    w.open(root)
    w.films.setCurrentText("water_0.6")
    return w


def test_contact_is_found_in_the_film(window):
    assert [f.touch for f in window.project.films] == [TOUCH]


def test_measure_until_contact(window, tmp_path, monkeypatch):
    window.go(0)
    window.size_.measure_all()
    sizes = window.size_.film.sizes()
    assert len(sizes) == 16
    assert sizes["D0 (mm)"].mean() == pytest.approx(DIAMETER["water"], rel=0.005)
    out = tmp_path / "d.xlsx"
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a: (str(out), ""))
    window.size_.export()
    assert len(pd.read_excel(out, "images")) == 16


def test_lines_by_hand(window):
    page = window.size_
    page.strip.go(20)
    page.begin("dh")
    page.pick(300, 200)
    page.pick(100, 260)  # held level, order does not matter
    assert page.film.lines[20]["dh"] == ((100, 200), (300, 200))
    page.begin("dv")
    page.pick(200, 100)
    page.cancel()
    assert "dv" not in page.film.lines[20]


def test_film_and_force_run_together(window):
    window.go(2)
    page = window.force
    page.runs.setCurrentText("water_2.45_0.6_run1")
    page.strip.go(16)
    assert page.now == 0
    peak = page.run.peaks[1]
    page.strip.go(page.film.index(peak.t * 1000))
    assert page.now == pytest.approx(peak.t * 1000, abs=0.13)


def test_corrections_by_hand(window):
    page = window.force
    before = page.run.peaks[0].t
    page.aim("peak 1")
    page.nudge(3)
    assert page.run.peaks[0].t == pytest.approx(before + 3e-5)
    page.run.set("contact", CONTACT + 1e-3)
    assert page.run.contact == pytest.approx(CONTACT + 1e-3)
    page.reset()
    assert page.run.peaks[0].t == pytest.approx(before) and not page.run.picks


def test_compare_and_export(window, tmp_path, monkeypatch):
    window.force.check()
    out = tmp_path / "s.xlsx"
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a: (str(out), ""))
    window.force.export()
    book = pd.read_excel(out, None)
    assert len(book["summary"]) == 45 and book["summary"]["checked"].sum() == 1 and len(book) == 2

    window.go(3)
    page = window.compare
    assert [name for name, _ in page.chosen()[3]] == ["water", "2000ppm", "6000ppm"]
    before = page.chosen()[0].query("fluid == 'water'")["We"].max()
    page.table.item(0, 2).setText("0.0354")  # half the surface tension
    assert page.chosen()[0].query("fluid == 'water'")["We"].max() == pytest.approx(before * 0.0707 / 0.0354)
    page.table.item(0, 2).setText("nonsense")
    assert page.table.item(0, 2).text() == "0.0707"
    page.save_origin()
    assert list(pd.read_excel(out, "origin"))[:2] == ["We", "water"]
