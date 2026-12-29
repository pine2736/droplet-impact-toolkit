"""python -m droplet cutout IMAGES | diameter | force | peaks DATA | plot TABLE"""

import argparse
from pathlib import Path


def main():
    p = argparse.ArgumentParser(prog="droplet", description="Tools for droplet-impact experiments.")
    sub = p.add_subparsers(dest="tool", required=True)
    s = sub.add_parser("cutout", help="cut the drop out of backlit images, as transparent PNGs")
    s.add_argument("folder", type=Path, help="images of one condition; results go to FOLDER/cutout")
    s.add_argument("--ground", type=int, help="pixel row of the plate, once the drop touches it")
    s.add_argument("--strip", type=Path, help="also save the cut-outs side by side in this image")
    s.add_argument("--every", type=int, default=1, help="use every n-th image in the strip")
    s = sub.add_parser("peaks", help="process a folder of force recordings into one table")
    s.add_argument("folder", type=Path)
    s.add_argument("-o", "--output", type=Path, default=Path("summary.xlsx"))
    s.add_argument("--cutoff", type=float, default=2000.0, help="low-pass cut-off in Hz (default 2000)")
    s.add_argument("--sigma", type=float, default=0.0, help="extra Gaussian smoothing in samples (default off)")
    s = sub.add_parser("diameter", help="measure the drop on high-speed images")
    s.add_argument("folder", type=Path, nargs="?")
    s = sub.add_parser("force", help="inspect recordings one by one and correct the picks")
    s.add_argument("folder", type=Path, nargs="?")
    s = sub.add_parser("plot", help="log-log plots of the summary table in the browser")
    s.add_argument("table", type=Path)
    s.add_argument("--port", type=int, default=8050)
    a = p.parse_args()

    if a.tool == "cutout":
        from .cutout import cut_folder, strip
        done, skipped = cut_folder(a.folder, a.ground)
        for e in skipped:
            print("skipped", e)
        if not done:
            raise SystemExit(f"no drop found in {a.folder}")
        print(f"{len(done)} images -> {a.folder / 'cutout'}")
        if a.strip:
            strip(done[:: a.every]).save(a.strip)
    elif a.tool == "peaks":
        from .table import summarise
        table, errors = summarise(a.folder, cutoff=a.cutoff, sigma=a.sigma)
        for e in errors:
            print("skipped", e)
        if table.empty:
            raise SystemExit(f"no usable recordings in {a.folder}")
        table.to_excel(a.output, index=False)
        print(f"{len(table)} runs -> {a.output}")
    elif a.tool == "plot":
        from .apps.scaling import build
        build(a.table).run(port=a.port)
    else:
        from .apps import launch
        if a.tool == "diameter":
            from .apps.diameter import DiameterWindow as Window
        else:
            from .apps.force import ForceWindow as Window
        launch(Window, a.folder)


if __name__ == "__main__":
    main()
