"""Exports the notebook figures used in the slides, at presentation resolution.

The frozen notebook renders figures at 100 dpi, which looks soft on a 1080p screen. This script runs a
temporary copy of it with `figure.dpi` = 200 (nothing else changes), checks that every text and table
output of that run is identical to the frozen notebook, and saves the selected figures to
`slides/img/`. The frozen notebook is never modified.

Run from the project root (about 7 minutes):

    python scripts/export_figures.py
"""
import base64
import io
import os
import re
import subprocess
import sys
import tempfile

import nbformat
import numpy as np
from PIL import Image

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
NOTEBOOK = os.path.join(ROOT, "prediccion_cancelaciones_hoteleras.ipynb")
OUT_DIR = os.path.join(ROOT, "slides", "img")
DPI = 200
BACKGROUND = (250, 250, 250)   # figure.facecolor of the notebook: the brand canvas (#FAFAFA)

# file name -> (unique text of the code cell, index of the image among that cell's outputs, crop)
FIGURES = {
    "roc_pr_test.png": ("# Curva ROC y curva precisión-recall", 0, None),
    "roc_test.png": ("# Curva ROC y curva precisión-recall", 0, "left"),
    "shap_summary.png": ("shap.summary_plot", 0, None),
    "shap_importancia_variables.png": ("def original_variable", 0, None),
    "shap_waterfall_reserva_a.png": ("def plot_waterfall", 0, None),
    "shap_waterfall_reserva_b.png": ("def plot_waterfall", 1, None),
    "shap_waterfall_reserva_c.png": ("loyal_arrived =", 0, None),
    "shap_waterfall_reserva_d.png": ("booking_d = high_tier.index", 0, None),
    "ganancia_acumulada.png": ("def cumulative_gain", 0, None),
    "tramos_riesgo.png": ("TIER_ACTIONS =", 0, None),
    "ablacion.png": ("ablation_data = train.assign", 0, None),
    "calibracion.png": ("isotonic = IsotonicRegression", 0, None),
}


def text_outputs(cell):
    """Text and table outputs of a code cell, without images and random ids."""
    out = []
    for o in cell.get("outputs", []):
        if o.output_type == "stream":
            out.append(o.text)
        elif o.output_type in ("execute_result", "display_data"):
            d = o.get("data", {})
            html = re.sub(r"T_[0-9a-f]{5}", "", d.get("text/html", ""))
            plain = re.sub(r"0x[0-9a-f]+", "", d.get("text/plain", ""))
            if "image/png" not in d:
                out.append(html + plain + d.get("text/markdown", ""))
        elif o.output_type == "error":
            out.append("ERROR " + o.ename)
    return "".join(out)


def images(cell):
    return [Image.open(io.BytesIO(base64.b64decode(o.data["image/png"])))
            for o in cell.get("outputs", []) if "image/png" in o.get("data", {})]


def crop_left_panel(img):
    """Left subplot of a two-panel figure: cut at the widest blank column band in the middle of the image."""
    arr = np.asarray(img.convert("RGB")).astype(int)
    blank = (np.abs(arr - np.array(BACKGROUND)).sum(axis=2) <= 6).all(axis=0)
    w = arr.shape[1]
    best, run_start, best_span = None, None, 0
    for x in range(int(w * 0.35), int(w * 0.65)):
        if blank[x]:
            run_start = x if run_start is None else run_start
            if x - run_start + 1 > best_span:
                best_span, best = x - run_start + 1, (run_start, x)
        else:
            run_start = None
    if best is None:
        raise RuntimeError("No blank band between the two panels")
    return img.crop((0, 0, (best[0] + best[1]) // 2, img.height))


def main():
    frozen = nbformat.read(NOTEBOOK, 4)
    copy = nbformat.read(NOTEBOOK, 4)
    style_cells = [c for c in copy.cells if c.cell_type == "code" and '"figure.dpi": 100' in c.source]
    assert len(style_cells) == 1, "style cell not found"
    style_cells[0].source = style_cells[0].source.replace('"figure.dpi": 100', f'"figure.dpi": {DPI}')
    for c in copy.cells:
        if c.cell_type == "code":
            c.outputs, c.execution_count = [], None

    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "hires.ipynb")
        nbformat.write(copy, src)
        os.symlink(os.path.join(ROOT, "data", "reservas_hoteleras.csv"), os.path.join(tmp, "reservas_hoteleras.csv"))
        print(f"Ejecutando una copia del notebook a {DPI} dpi…", flush=True)
        subprocess.run([sys.executable, "-m", "jupyter", "nbconvert", "--to", "notebook", "--execute",
                        "--inplace", src, "--ExecutePreprocessor.timeout=1800"], check=True, cwd=tmp)
        hires = nbformat.read(src, 4)

    # Same code, same results: every text and table output must match the frozen notebook
    assert len(hires.cells) == len(frozen.cells)
    mismatches = [i for i, (a, b) in enumerate(zip(frozen.cells, hires.cells))
                  if a.cell_type == "code" and text_outputs(a) != text_outputs(b)]
    if mismatches:
        sys.exit(f"Las salidas de texto difieren del notebook congelado en las celdas {mismatches}: no se exporta nada")
    print("Salidas de texto idénticas a las del notebook congelado.")

    os.makedirs(OUT_DIR, exist_ok=True)
    for name, (key, k, crop) in FIGURES.items():
        cells = [c for c in hires.cells if c.cell_type == "code" and key in c.source]
        assert len(cells) == 1, f"{name}: {len(cells)} cells match {key!r}"
        img = images(cells[0])[k]
        if crop == "left":
            img = crop_left_panel(img)
        img.save(os.path.join(OUT_DIR, name), dpi=(DPI, DPI))
        print(f"  {name}: {img.width} × {img.height} px")


if __name__ == "__main__":
    main()
