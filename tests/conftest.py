import zipfile
from pathlib import Path

import pytest


@pytest.fixture(scope="session")
def water(tmp_path_factory):
    """The measured drops in examples/water.zip, unpacked."""
    root = tmp_path_factory.mktemp("examples")
    with zipfile.ZipFile(Path(__file__).parents[1] / "examples" / "water.zip") as z:
        z.extractall(root)
    return root / "water"
