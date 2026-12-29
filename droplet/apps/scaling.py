"""Log-log plots of the summary table, with corrected fluid properties and an Origin export."""

from __future__ import annotations

from io import BytesIO
from math import ceil, floor, log10

import numpy as np
import pandas as pd
import plotly.graph_objects as go
from dash import Dash, Input, Output, State, dash_table, dcc, html

from ..physics import FLUIDS, Fluid
from ..table import group_stats, origin_table, rescale

COLOURS = ["#4c72b0", "#dd8452", "#55a868", "#c44e52", "#8172b3", "#0d57a1"]
SYMBOLS = ["circle", "square", "triangle-up", "diamond", "pentagon", "hexagon"]
PROPERTIES = ["fluid", "rho", "sigma", "D0 (mm)"]


def properties(df: pd.DataFrame) -> list[dict]:
    """The values the table was made with, one row per fluid; edit them in the page to correct it."""
    rows = []
    for name, g in df.groupby("fluid", sort=False):
        f = FLUIDS.get(name, FLUIDS["water"])
        rows.append({"fluid": name, "rho": f.rho, "sigma": f.sigma, "D0 (mm)": round(g["D0 (mm)"].iloc[0], 4)})
    return rows


def corrected(df: pd.DataFrame, old: list[dict], new: list[dict]) -> pd.DataFrame:
    parts = []
    for a, b in zip(old, new):
        part = df[df["fluid"] == a["fluid"]]
        if any(float(a[k]) != float(b[k]) for k in PROPERTIES[1:]):
            part = rescale(part, Fluid(a["rho"], a["sigma"]), a["D0 (mm)"] / 1000,
                           Fluid(float(b["rho"]), float(b["sigma"])), float(b["D0 (mm)"]) / 1000)
        parts.append(part)
    return pd.concat(parts)


def series(df, x, y, mode, error):
    out = []
    for name, g in df.groupby("fluid", sort=False):
        d = group_stats(g, x, y, error) if mode == "mean" else g[[x, y]].dropna().sort_values(x)
        out.append((name, d[(d[x] > 0) & (d[y] > 0)]))
    return out


def ticks(values) -> list[float]:
    """Round numbers for a log axis: 1, 2, 5 over a decade or more, every digit below that."""
    lo, hi = min(values) * 0.9, max(values) * 1.1
    digits = (1, 2, 5) if hi / lo > 10 else range(1, 10) if hi / lo > 1.6 else np.arange(1, 10, 0.2)
    return [float(m * 10.0**k) for k in range(floor(log10(lo)), ceil(log10(hi)) + 1) for m in digits if lo <= m * 10.0**k <= hi]


def figure(groups, x, y):
    fig = go.Figure()
    for k, (name, d) in enumerate(groups):
        bars = dict(type="data", array=d["error"], thickness=1.2, width=3) if "error" in d else None
        fig.add_scatter(x=d[x], y=d[y], error_y=bars, name=name, mode="markers",
                        marker=dict(size=9, color=COLOURS[k % 6], symbol=SYMBOLS[k % 6] + "-open", line_width=1.8))
    axis = dict(type="log", showline=True, mirror=True, ticks="inside", linecolor="black", showgrid=False,
                tickformat=".3~g")

    def along(name):
        values = [v for _, d in groups for v in d[name]]
        return axis | dict(title=name) | (dict(tickvals=ticks(values)) if values else {})

    fig.update_layout(template="plotly_white", font=dict(family="Times New Roman, serif", size=17, color="black"),
                      xaxis=along(x), yaxis=along(y), margin=dict(l=70, r=20, t=20, b=60),
                      legend=dict(bgcolor="rgba(0,0,0,0)", x=0.98, y=0.98, xanchor="right"), height=560)
    return fig


def build(path, x="We", y="F1*") -> Dash:
    df = pd.read_excel(path)
    numbers = [c for c in df.columns if pd.api.types.is_numeric_dtype(df[c])]
    old = properties(df)
    app = Dash(__name__, title="Droplet scaling")

    def pick(label, id_, options, value):
        return html.Div([html.Label(label), dcc.Dropdown(options, value, id=id_, clearable=False)],
                        style={"marginBottom": 12})

    app.layout = html.Div(style={"display": "flex", "gap": 28, "padding": 20, "fontFamily": "sans-serif", "fontSize": 14}, children=[
        html.Div(style={"width": 330, "flexShrink": 0}, children=[
            pick("x axis", "x", numbers, x),
            pick("y axis", "y", numbers, y),
            pick("Points", "mode", [{"label": "every run", "value": "raw"}, {"label": "mean of repeats", "value": "mean"}], "mean"),
            pick("Error bar", "error", [{"label": "standard deviation", "value": "std"}, {"label": "standard error", "value": "sem"},
                                        {"label": "95% interval", "value": "ci95"}], "std"),
            html.Label("Fluid properties (edit to correct)"),
            dash_table.DataTable(old, [{"name": c, "id": c, "editable": c != "fluid", "type": "text" if c == "fluid" else "numeric"}
                                       for c in PROPERTIES], id="props", style_cell={"fontSize": 13, "padding": 5}),
            html.Button("Download for Origin", id="save", style={
                "marginTop": 16, "padding": "9px 16px", "border": "none", "borderRadius": 5, "background": COLOURS[0],
                "color": "white", "fontWeight": 600, "cursor": "pointer"}),
            dcc.Download(id="file"),
        ]),
        dcc.Graph(id="plot", style={"flex": 1}, config={"displayModeBar": False}),
    ])
    controls = [("x", "value"), ("y", "value"), ("mode", "value"), ("error", "value"), ("props", "data")]

    @app.callback(Output("plot", "figure"), [Input(*c) for c in controls])
    def show(x, y, mode, error, new):
        return figure(series(corrected(df, old, new), x, y, mode, error), x, y)

    @app.callback(Output("file", "data"), Input("save", "n_clicks"), [State(*c) for c in controls], prevent_initial_call=True)
    def save(_, x, y, mode, error, new):
        table = corrected(df, old, new)
        book = BytesIO()
        with pd.ExcelWriter(book) as w:
            origin_table(series(table, x, y, mode, error), x, y).to_excel(w, sheet_name="origin", index=False)
            table.to_excel(w, sheet_name="corrected", index=False)
        return dcc.send_bytes(book.getvalue(), "scaling.xlsx")

    return app
