import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pandas as pd
import pytest

pytest.importorskip("PySide6.QtWidgets")
from PySide6.QtWidgets import QApplication, QFileDialog

from droplet.app.look import style
from droplet.app.window import Window


@pytest.fixture(scope="module")
def window(water):
    app = QApplication.instance() or QApplication([])
    style(app)
    w = Window()
    w.show()
    w.open(water)
    return w


def test_measure_with_the_needle_in_view(window, tmp_path, monkeypatch):
    window.go(0)
    window.films.setCurrentText("water_0.537")
    window.size_.measure_all()
    assert window.size_.film.sizes()["D0"].mean() == pytest.approx(2.45, abs=0.06)
    assert "mm" in window.size_.result.text()
    out = tmp_path / "d.xlsx"
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a: (str(out), ""))
    window.size_.export()
    assert len(pd.read_excel(out, "images")) == 16


def test_pixels_as_long_as_there_is_no_scale(window):
    window.films.setCurrentText("water_0.782")
    page = window.size_
    page.measure_all()
    assert len(page.film.sizes()) == 10 and page.film.unit == "px"
    page.begin("needle")
    page.pick(100, 50)
    page.pick(141, 52)  # held level
    assert page.film.unit == "mm" and page.film.mm_per_px == pytest.approx(0.01)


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
    assert page.run.name == "water_2.42_0.782_run1"  # the first record with a film
    page.strip.go(10)
    assert page.now == 0
    page.strip.toggle()
    assert page.strip.running
    page.strip.toggle()


def test_corrections_by_hand(window):
    page = window.force
    before, contact = page.run.peaks[0].t, page.run.contact
    page.aim("peak 1")
    page.nudge(3)
    assert page.run.peaks[0].t == pytest.approx(before + 3 * 8e-6, abs=1e-6)
    page.run.set("contact", contact + 1e-3)
    assert page.run.contact == pytest.approx(contact + 1e-3)
    page.reset()
    assert page.run.peaks[0].t == pytest.approx(before) and not page.run.picks


def test_compare_and_export(window, tmp_path, monkeypatch):
    window.force.done.click()
    out = tmp_path / "s.xlsx"
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a: (str(out), ""))
    window.force.export()
    book = pd.read_excel(out, None)
    assert len(book["summary"]) == 27 and book["summary"]["checked"].sum() == 1 and len(book) == 2

    window.go(3)
    page = window.compare
    before = page.chosen()[0]["We"].max()
    page.table.item(0, 2).setText("0.03535")  # half the surface tension
    assert page.chosen()[0]["We"].max() == pytest.approx(before * 2)
    page.table.item(0, 2).setText("nonsense")
    assert page.table.item(0, 2).text() == "0.0707"
    page.curve.setCurrentIndex(3)
    page.save_origin()
    assert list(pd.read_excel(out, "origin"))[:2] == ["We", "water"]
