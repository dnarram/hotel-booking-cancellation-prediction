"""Quality checks for slides/prediccion_cancelaciones_hoteleras.pptx.

1. Text fit: wraps every text box with the real Inter metrics and flags text that would overflow its box
   (or titles that would not fit on one line). Needs Inter installed; skipped with a notice otherwise.
2. Figures: every number in the slides (and in the speaker notes, when the deck has them, and in any text file
   given on the command line) is looked up in the outputs of the executed notebook; the ones not found are listed for a manual check
   (rounded figures in spoken text, or values computed by subtraction, are expected there).
3. Renders: with --render DIR, writes one PNG per slide with macOS Quick Look (same Office engine as
   Keynote), for visual review.

    python scripts/check_deck.py [--deck FILE.pptx] [--render DIR] [text_file ...]
"""
import os
import re
import subprocess
import sys
import tempfile

from PIL import ImageFont
from pptx import Presentation
from pptx.util import Emu

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from number_lookup import found, NUM, all_outputs_text   # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DECK = os.path.join(ROOT, "slides", "prediccion_cancelaciones_hoteleras.pptx")
NOTEBOOK = os.path.join(ROOT, "prediccion_cancelaciones_hoteleras.ipynb")
import brand   # noqa: E402

RENDER_DIR = sys.argv[sys.argv.index("--render") + 1] if "--render" in sys.argv else None
if "--deck" in sys.argv:
    DECK = os.path.abspath(sys.argv[sys.argv.index("--deck") + 1])
EXTRA_TEXTS = [a for a in sys.argv[1:] if not a.startswith("--") and os.path.isfile(a)
               and os.path.abspath(a) != DECK and a != RENDER_DIR]

FONTS = {bold: brand.font_file(brand.FONT, bold) for bold in (False, True)}   # the brand font: local copy or installed
_font_cache = {}
LINE = brand.LINE_HEIGHT  # single line spacing of Inter, in ems


def font(bold):
    if bold not in _font_cache:
        _font_cache[bold] = ImageFont.truetype(FONTS[bold], 1000)
    return _font_cache[bold]


def width_pt(text, size, bold):
    return font(bold).getlength(text) * size / 1000


def wrapped_lines(runs, avail):
    """Number of lines a paragraph needs; runs = [(text, size, bold)]. Words never break (as in PowerPoint)."""
    tokens = []
    for t, size, bold in runs:
        for part in re.split(r"(\s+)", t):
            if part:
                tokens.append((part, size, bold))
    lines, cur, too_wide = 1, 0.0, []
    for t, size, bold in tokens:
        w = width_pt(t, size, bold)
        if t.isspace():
            cur += w
            continue
        if cur + w > avail and cur > 0:
            lines += 1
            cur = w
        else:
            cur += w
        if w > avail:
            too_wide.append(t)
    return lines, too_wide


def check_fit(prs):
    problems = []
    for n, slide in enumerate(prs.slides, 1):
        for shape in slide.shapes:
            if not shape.has_text_frame or not shape.text_frame.text.strip():
                continue
            tf = shape.text_frame
            ins = lambda v, d: (v if v is not None else d) / 12700   # EMU -> pt
            avail_w = Emu(shape.width).pt - ins(tf.margin_left, 91440) - ins(tf.margin_right, 91440)
            avail_h = Emu(shape.height).pt - ins(tf.margin_top, 45720) - ins(tf.margin_bottom, 45720)
            used, wide = 0.0, []
            for p in tf.paragraphs:
                runs = [(r.text, r.font.size.pt if r.font.size else 18, bool(r.font.bold)) for r in p.runs]
                if not runs or not "".join(r[0] for r in runs).strip():
                    continue
                marl = int(p._p.pPr.get("marL", 0)) / 12700 if p._p.pPr is not None else 0
                lines, too_wide = wrapped_lines(runs, avail_w - marl)
                wide += too_wide
                size = max(r[1] for r in runs)
                after = p.space_after.pt if p.space_after is not None else 0
                used += lines * size * LINE + after
            last_after = tf.paragraphs[-1].space_after.pt if tf.paragraphs[-1].space_after is not None else 0
            used -= last_after
            label = f"diapositiva {n} · {shape.name} · «{tf.text.strip()[:50]}»"
            if wide:
                problems.append(f"{label}: palabra más ancha que la caja {wide}")
            if used > avail_h * 1.0:
                problems.append(f"{label}: ocupa {used:.0f} pt de {avail_h:.0f} pt de alto")
            if shape.is_placeholder and used > Emu(shape.height).pt * 0.95 and n > 1:
                problems.append(f"{label}: el título no cabe en una línea")
    return problems


def check_numbers(prs):
    hay = all_outputs_text(NOTEBOOK)
    sources = []
    for n, slide in enumerate(prs.slides, 1):
        texts = [sh.text_frame.text for sh in slide.shapes if sh.has_text_frame]
        for sh in slide.shapes:
            if sh.has_table:
                texts += [c.text for row in sh.table.rows for c in row.cells]
            if sh.has_chart:
                for plot in sh.chart.plots:
                    for ser in plot.series:
                        for i in range(len(list(ser.values))):
                            dl = ser.points[i].data_label
                            if dl.has_text_frame:
                                texts.append(dl.text_frame.text)
        sources.append((f"diapositiva {n}", " · ".join(texts)))
        if slide.has_notes_slide:
            sources.append((f"notas {n}", slide.notes_slide.notes_text_frame.text))
    for path in EXTRA_TEXTS:                                  # a headed file is read from its first numbered section
        sources.append((os.path.basename(path), open(path, encoding="utf-8").read().split("## 1 ·", 1)[-1]))
    report = []
    for name, txt in sources:
        clean = re.sub(r"§\s?\d+(\.\d+)?|P\d|\d+ / \d+|\d+:\d\d|## \d+|\(\d\)|\b(19|20)\d\d\b|1920 × 1080", " ", txt)
        toks = []
        for m in NUM.finditer(clean):
            tok = m.group(0).strip().rstrip(".,")
            if re.fullmatch(r"[+−-]?\d", tok) or tok in toks:
                continue
            toks.append(tok)
        missing = [t for t in toks if not found(t, hay)]
        report.append(f"{name}: {len(toks)} cifras · no encontradas: {missing}")
    return report


def render(deck_path, out_dir):
    """One PNG per slide via Quick Look, which only renders the first slide of a file."""
    os.makedirs(out_dir, exist_ok=True)
    n = len(Presentation(deck_path).slides)
    with tempfile.TemporaryDirectory() as tmp:
        for k in range(n):
            prs = Presentation(deck_path)
            lst = prs.slides._sldIdLst
            for i, sid in enumerate(list(lst)):
                if i != k:
                    lst.remove(sid)
            single = os.path.join(tmp, f"slide-{k + 1:02d}.pptx")
            prs.save(single)
            subprocess.run(["qlmanage", "-t", "-s", "1920", "-o", out_dir, single], check=True,
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            png = os.path.join(out_dir, f"slide-{k + 1:02d}.pptx.png")
            os.replace(png, os.path.join(out_dir, f"slide-{k + 1:02d}.png"))
            print(os.path.join(out_dir, f"slide-{k + 1:02d}.png"))


def main():
    prs = Presentation(DECK)
    print("== Ajuste del texto")
    if all(FONTS.values()):
        problems = check_fit(prs)
        print("\n".join(problems) if problems else "Ningún texto desborda su caja.")
    else:
        print(f"Omitido: la tipografía {brand.FONT} no está instalada y sin sus métricas no se puede medir el texto.")
    print("\n== Cifras frente a las salidas del notebook")
    print("\n".join(check_numbers(prs)))
    if RENDER_DIR:
        print("\n== Renderizado")
        render(DECK, RENDER_DIR)


if __name__ == "__main__":
    main()
