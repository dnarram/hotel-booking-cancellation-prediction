"""Builds slides/prediccion_cancelaciones_hoteleras.pptx (9 slides, Spanish).

- Chart data is read from the output tables of the frozen notebook, never typed by hand. The charts are
  drawn with matplotlib at the exact size of their slot (slides/img/diapositiva_*.png), because
  Apple's Office engine (Keynote, Quick Look) drops the labels and colours of native PowerPoint charts.
- Notebook figures (ROC, SHAP) come from slides/img/ (written by scripts/export_figures.py).
- Speaker notes are optional: --notes takes a Markdown file with one `## N · title` section per slide.
- Figures quoted in slide text are checked against the notebook outputs by scripts/check_deck.py.
- Colours, typography and logo follow the DNR brand manual: the tokens live in scripts/brand.py and
  scripts/check_brand.py verifies the result.

Run from the project root:

    python scripts/build_deck.py [--notes notes.md] [--out deck.pptx]
"""
import datetime
import io
import os
import re
import sys
import warnings

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt   # noqa: E402
import nbformat   # noqa: E402
import pandas as pd   # noqa: E402
from lxml import etree   # noqa: E402
from PIL import Image   # noqa: E402
from pptx import Presentation   # noqa: E402
from pptx.dml.color import RGBColor   # noqa: E402
from pptx.enum.shapes import MSO_SHAPE   # noqa: E402
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN   # noqa: E402
from pptx.opc.constants import RELATIONSHIP_TYPE as RT   # noqa: E402
from pptx.oxml.ns import qn   # noqa: E402
from pptx.util import Inches, Pt   # noqa: E402

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import brand   # noqa: E402

warnings.filterwarnings("ignore")

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
NOTEBOOK = os.path.join(ROOT, "prediccion_cancelaciones_hoteleras.ipynb")
FIG_DIR = os.path.join(ROOT, "slides", "img")
OUT = os.path.join(ROOT, "slides", "prediccion_cancelaciones_hoteleras.pptx")

# ---------------------------------------------------------------- style: DNR brand, light mode (same roles as the notebook)
FONT = brand.FONT                     # Inter
INK, INK_2, MUTED = brand.MIDNIGHT, brand.ANTHRACITE, brand.SLATE    # headings · body text · secondary text
BG, CARD, BORDER, GRID = brand.CANVAS, brand.CANVAS, brand.PLATINUM, brand.PLATINUM
BAR = brand.MIDNIGHT                  # header bars of the course template, in the brand's structure colour
ACCENT = brand.COPPER                 # key figures and accents (4.66:1 on the canvas)
ON_FILL = brand.WHITE                 # text on copper, midnight or slate fills (≥ 4.76:1)
MAIN, SECOND, COMPARE = brand.COPPER, brand.MIDNIGHT, brand.SLATE    # main series · second series · comparison
CITY, RESORT = brand.MIDNIGHT, brand.SLATE
CONTEXT = brand.ALUMINIUM
TIER = {"Alto": brand.COPPER, "Medio": brand.COPPER_LIGHT, "Bajo": brand.PLATINUM}
TINT = brand.PLATINUM                 # light panel (secondary background); body text on it is never MUTED (3.86:1)
NBSP = " "

W, H = 13.333, 7.5
M = 0.5                               # outer margin
CONTENT_TOP = 1.5
CONTENT_BOTTOM = 6.85
N_SLIDES = 9
AUTHOR = "David Naranjo Ramírez"
DPI = 200


def rgb(hex_):
    return RGBColor.from_string(hex_)


def hx(hex_):
    return "#" + hex_


# ---------------------------------------------------------------- notebook outputs
NB = nbformat.read(NOTEBOOK, 4)


def _cell(key):
    cells = [c for c in NB.cells if c.cell_type == "code" and key in c.source]
    assert len(cells) == 1, f"{len(cells)} code cells contain {key!r}"
    return cells[0]


def nb_table(key, k=0):
    """k-th HTML table printed by the code cell that contains `key`, indexed by its first column."""
    html = [o.data["text/html"] for o in _cell(key).outputs if "text/html" in o.get("data", {})][k]
    df = pd.read_html(io.StringIO(html))[0]
    if isinstance(df.columns, pd.MultiIndex):
        df.columns = [b if str(a).startswith("Unnamed") else a for a, b in df.columns]
    return df.set_index(df.columns[0])


def nb_text(key):
    return "".join(o.text for o in _cell(key).outputs if o.output_type == "stream")


def nb_search(key, pattern):
    """First group of a regex in the printed text of a cell (raises if absent)."""
    m = re.search(pattern, nb_text(key))
    assert m, f"{pattern!r} not found in the output of {key!r}"
    return m.group(1)


def num(v):
    """'41.7%' -> 41.7 · '1,748,333 €' -> 1748333.0 · 0.824 -> 0.824"""
    return float(re.sub(r"[%€\s,]", "", str(v)))


def es(x, d=1, unit=" %"):
    """Spanish number: 41.7 -> '41,7 %'"""
    return f"{x:,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".") + unit


# ---------------------------------------------------------------- speaker notes
def read_notes(path):
    """Speaker notes from a Markdown file with one `## N · title` section per slide."""
    sections = re.split(r"^## (\d+) · .*$", open(path, encoding="utf-8").read(), flags=re.M)
    notes = {}
    for n, body in zip(sections[1::2], sections[2::2]):
        body = body.split("\n---")[0]
        lines = [l for l in body.strip().split("\n") if not l.startswith(("*Mensaje:*", "*En pantalla:*"))]
        notes[int(n)] = "\n".join(lines).strip()
    return notes


def set_notes(slide, notes, n):
    if notes:
        slide.notes_slide.notes_text_frame.text = notes[n]


# ---------------------------------------------------------------- text and shapes
def _keep_units(t):
    """Non-breaking space between a number and its unit, so «34,2 %» never splits across lines."""
    return re.sub(r"(\d) (%|€|M€|días\b|semanas\b|puntos\b|×)", lambda m: m.group(1) + NBSP + m.group(2), t)


def _runs(paragraph, text, size, color, bold=False, bold_color=None):
    """Adds runs to a paragraph; **text** is bold (optionally in bold_color)."""
    for i, part in enumerate(re.split(r"\*\*(.+?)\*\*", text)):
        if not part:
            continue
        run = paragraph.add_run()
        run.text = _keep_units(part)
        f = run.font
        f.name, f.size = FONT, Pt(size)
        f.bold = bold or i % 2 == 1
        f.color.rgb = rgb(bold_color if (i % 2 == 1 and bold_color) else color)


def _bullet(paragraph, size):
    pPr = paragraph._p.get_or_add_pPr()
    indent = int(Pt(size) * 1.1)
    pPr.set("marL", str(indent))
    pPr.set("indent", str(-indent))
    buClr = etree.SubElement(pPr, qn("a:buClr"))
    etree.SubElement(buClr, qn("a:srgbClr")).set("val", ACCENT)
    etree.SubElement(pPr, qn("a:buFont")).set("typeface", FONT)
    etree.SubElement(pPr, qn("a:buChar")).set("char", "•")


def text(slide, x, y, w, h, paras, size=14, color=INK, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
         space_after=6, bullets=False, bold_color=None, name=None):
    """Text box with no inner margins (Apple's engine ignores them for bullets): padding is applied by
    placing the box. `paras` is a string or a list of strings (one paragraph each); **...** marks bold."""
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        box.name = name
    tf = box.text_frame
    tf.word_wrap, tf.auto_size, tf.vertical_anchor = True, MSO_AUTO_SIZE.NONE, anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, para in enumerate([paras] if isinstance(paras, str) else paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space_after if i < (1 if isinstance(paras, str) else len(paras)) - 1 else 0)
        if bullets:
            _bullet(p, size)
        _runs(p, para, size, color, bold, bold_color)
    return box


def rect(slide, x, y, w, h, fill=None, line=None, line_w=0.75, shape=MSO_SHAPE.RECTANGLE, name=None):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        s.name = name
    s.shadow.inherit = False
    if fill:
        s.fill.solid()
        s.fill.fore_color.rgb = rgb(fill)
    else:
        s.fill.background()
    if line:
        s.line.color.rgb = rgb(line)
        s.line.width = Pt(line_w)
    else:
        s.line.fill.background()
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = 0.08
    return s


def panel(slide, x, y, w, h, paras, pad=(0.2, 0.14), fill=CARD, line=BORDER, name="Recuadro", **kw):
    """Bordered box with padded text inside (the template's «observaciones» box)."""
    rect(slide, x, y, w, h, fill=fill, line=line, name=name)
    return text(slide, x + pad[0], y + pad[1], w - 2 * pad[0], h - 2 * pad[1], paras, **kw)


def label_bar(slide, x, y, w, label, h=0.42, size=15):
    """Title bar over a chart, as in the course template."""
    rect(slide, x, y, w, h, fill=BAR, name=f"Barra: {label}")
    text(slide, x + 0.1, y, w - 0.2, h, label, size=size, color=ON_FILL, bold=True, align=PP_ALIGN.CENTER,
         anchor=MSO_ANCHOR.MIDDLE)


def label_block(slide, x, y, w, h, label, size=18):
    """Label box on the left, as in the template's «Objetivos / Asunciones» slide."""
    rect(slide, x, y, w, h, fill=BAR, name=f"Etiqueta: {label}")
    text(slide, x + 0.1, y, w - 0.2, h, label, size=size, color=ON_FILL, bold=True, align=PP_ALIGN.CENTER,
         anchor=MSO_ANCHOR.MIDDLE)


def picture(slide, path, x, y, w, h, alt):
    """Image fitted inside the box (aspect ratio kept), centred horizontally, top-aligned."""
    with Image.open(path) as im:
        iw, ih = im.size
    scale = min(w / iw, h / ih)
    pw, ph = iw * scale, ih * scale
    pic = slide.shapes.add_picture(path, Inches(x + (w - pw) / 2), Inches(y), Inches(pw), Inches(ph))
    pic._element.nvPicPr.cNvPr.set("descr", alt)
    pic.name = alt[:60]
    return pic


def logo(slide, name, x, y, width):
    """Brand logo with its visible drawing at (x, y) and `width` inches wide. The picture file already carries the
    clear space of the manual around the drawing, so nothing may overlap the returned picture."""
    visible, ratio = brand.logo_ratio(name)
    full = width / visible
    margin = (full - width) / 2
    pic = slide.shapes.add_picture(brand.logo_asset(name), Inches(x - margin), Inches(y - margin), Inches(full),
                                   Inches(full * ratio))
    pic._element.nvPicPr.cNvPr.set("descr", "Logotipo DNR · David Naranjo Ramírez")
    pic.name = f"Logotipo DNR ({name})"
    return pic


def numbered_circle(slide, x, y, d, label, fill=ACCENT, color=ON_FILL, size=14):
    rect(slide, x, y, d, d, fill=fill, shape=MSO_SHAPE.OVAL, name=f"Círculo {label}")
    text(slide, x, y, d, d, label, size=size, color=color, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def hline(slide, x, y, w, color=GRID):
    rect(slide, x, y, w, 0.012, fill=color, name="Separador")


def vline(slide, x, y, h, color=GRID):
    rect(slide, x, y, 0.012, h, fill=color, name="Separador")


# ---------------------------------------------------------------- charts (matplotlib, sized to the slot)
plt.rcParams.update({
    "font.family": FONT, "font.size": 12, "axes.edgecolor": hx(MUTED), "axes.labelcolor": hx(MUTED),
    "xtick.color": hx(INK_2), "ytick.color": hx(MUTED), "axes.spines.top": False, "axes.spines.right": False,
    "axes.facecolor": hx(BG), "figure.facecolor": hx(BG), "savefig.facecolor": hx(BG), "legend.frameon": False,
    "text.color": hx(INK_2), "legend.labelcolor": hx(INK_2),
})


def chart(slide, x, y, w, h, name, draw, alt):
    """Draws a matplotlib chart of exactly w × h inches and places it in the slot."""
    fig, ax = plt.subplots(figsize=(w, h), dpi=DPI, layout="constrained")
    draw(ax)
    path = os.path.join(FIG_DIR, name)
    fig.savefig(path, dpi=DPI)
    plt.close(fig)
    return picture(slide, path, x, y, w, h, alt)


def bars(ax, labels, values, colors, texts, max_y, horizontal=False, size=13, mean=None, mean_label=None):
    pos = range(len(values))
    if horizontal:
        ax.barh(list(pos), values, color=[hx(c) for c in colors], height=0.62)
        ax.invert_yaxis()
        for i, (v, t) in enumerate(zip(values, texts)):
            ax.text(v + max_y * 0.015, i, t, va="center", fontsize=size, fontweight="bold", color=hx(INK))
        ax.set_yticks(list(pos), labels)
        ax.set_xlim(0, max_y)
        ax.xaxis.set_visible(False)
        ax.spines["bottom"].set_visible(False)
    else:
        ax.bar(list(pos), values, color=[hx(c) for c in colors], width=0.62)
        for i, (v, t) in enumerate(zip(values, texts)):
            ax.text(i, v + max_y * 0.02, t, ha="center", va="bottom", fontsize=size, fontweight="bold", color=hx(INK))
        ax.set_xticks(list(pos), labels)
        ax.set_ylim(0, max_y)
        ax.yaxis.set_visible(False)
        ax.spines["left"].set_visible(False)
        if mean is not None:
            ax.axhline(mean, color=hx(MUTED), linestyle="--", linewidth=1)
            ax.text(len(values) - 0.5, mean + max_y * 0.015, mean_label, ha="right", va="bottom", fontsize=10,
                    color=hx(MUTED))
    ax.tick_params(length=0)


def pct_axis(ax, top, step):
    ax.set_ylim(0, top)
    ax.set_yticks(range(0, top + 1, step), [f"{v}{NBSP}%" for v in range(0, top + 1, step)])
    ax.grid(axis="y", color=hx(GRID), linewidth=0.8)
    ax.set_axisbelow(True)
    ax.spines["left"].set_visible(False)
    ax.tick_params(length=0)


# ---------------------------------------------------------------- slide frame
def new_slide(prs):
    """Every slide uses the light canvas: the logo files are the light-background finish, which the manual forbids on dark."""
    slide = prs.slides.add_slide(prs.slide_layouts[5])   # «Title Only»: keeps a real title for the outline
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = rgb(BG)
    return slide


def _title(slide, x, y, w, h, title, size, color):
    t = slide.shapes.title
    t.left, t.top, t.width, t.height = Inches(x), Inches(y), Inches(w), Inches(h)
    tf = t.text_frame
    tf.word_wrap, tf.auto_size, tf.vertical_anchor = True, MSO_AUTO_SIZE.NONE, MSO_ANCHOR.TOP
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.text = ""
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    _runs(p, title, size, color, bold=True)


LOGO_W = 1.15                         # visible width of the logo on content slides: 110 px on a 1280 px screen (min 64)
TITLE_W = W - 2 * M - LOGO_W - 0.25   # the title never reaches the logo or its clear space


def header(slide, kicker, title, size=24):
    text(slide, M, 0.38, TITLE_W, 0.32, kicker.upper(), size=12, color=ACCENT, bold=True, name="Sección")
    _title(slide, M, 0.72, TITLE_W, 0.62, title, size, INK)
    logo(slide, "simple", W - M - LOGO_W, 0.36, LOGO_W)   # working version, top right, same place on every slide


def footer(slide, n, source):
    text(slide, M, 7.02, 11.2, 0.3, source, size=10, color=MUTED, name="Fuente")
    text(slide, W - M - 0.8, 7.02, 0.8, 0.3, f"{n} / {N_SLIDES}", size=10, color=MUTED, align=PP_ALIGN.RIGHT,
         name="Número")


def _fix_package(prs):
    """Two python-pptx omissions that Apple's Office engine (Keynote, Quick Look) does not tolerate:
    when the deck has speaker notes, the notes master is linked but not registered in <p:notesMasterIdLst>
    (opening hangs), and the slide size keeps the 4:3 type of the default template."""
    pres = prs.part._element
    rid = next((r.rId for r in prs.part.rels.values() if r.reltype == RT.NOTES_MASTER), None)
    if rid and pres.find(qn("p:notesMasterIdLst")) is None:
        lst = etree.Element(qn("p:notesMasterIdLst"))
        etree.SubElement(lst, qn("p:notesMasterId")).set(qn("r:id"), rid)
        pres.find(qn("p:sldMasterIdLst")).addnext(lst)
    sld_sz = pres.find(qn("p:sldSz"))
    if "type" in sld_sz.attrib:
        del sld_sz.attrib["type"]


FLAT_FORMAT = (   # theme format scheme without gradients or shadows: the manual only allows solid, matt colours
    '<a:fmtScheme name="DNR">'
    '<a:fillStyleLst>' + '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' * 3 + '</a:fillStyleLst>'
    '<a:lnStyleLst>' + "".join(f'<a:ln w="{w}" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/>'
                               '</a:solidFill><a:prstDash val="solid"/></a:ln>' for w in (9525, 12700, 19050)) + '</a:lnStyleLst>'
    '<a:effectStyleLst>' + '<a:effectStyle><a:effectLst/></a:effectStyle>' * 3 + '</a:effectStyleLst>'
    '<a:bgFillStyleLst>' + '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' * 3 + '</a:bgFillStyleLst>'
    '</a:fmtScheme>')


def _brand_theme(prs):
    """Themes of the file (slides and notes) -> DNR: Inter as heading and body font, the brand colours as theme colours
    (in the order of the brand's data palette) and a flat format scheme, so anything added later by hand in PowerPoint
    or Keynote starts on brand. The bullet font of the master follows."""
    scheme = {"dk1": brand.MIDNIGHT, "lt1": brand.CANVAS, "dk2": brand.ANTHRACITE, "lt2": brand.PLATINUM,
              "accent1": brand.COPPER, "accent2": brand.SLATE, "accent3": brand.COPPER_DARK,
              "accent4": brand.COPPER_LIGHT, "accent5": brand.TITANIUM, "accent6": brand.ALUMINIUM,
              "hlink": brand.COPPER, "folHlink": brand.COPPER_DARK}
    themes = [p for p in prs.part.package.iter_parts() if str(p.partname).startswith("/ppt/theme/")]
    assert themes, "no theme part"
    for theme in themes:
        blob = theme.blob.decode("utf-8")
        blob = re.sub(r'(<a:(?:major|minor)Font>\s*<a:latin typeface=")[^"]*(")', rf"\g<1>{FONT}\2", blob)
        blob = re.sub(r'<a:font script="[^"]*" typeface="[^"]*"/>', "", blob)      # per-script fallbacks of the Office theme
        for tag, colour in scheme.items():
            blob, k = re.subn(rf"(<a:{tag}>).*?(</a:{tag}>)", rf'\g<1><a:srgbClr val="{colour}"/>\2', blob, flags=re.S)
            assert k == 1, tag
        blob, k = re.subn(r"<a:fmtScheme .*?</a:fmtScheme>", FLAT_FORMAT, blob, flags=re.S)
        assert k == 1, "fmtScheme"
        blob = re.sub(r'(<a:theme [^>]*name=")[^"]*(")', r"\g<1>DNR Claro\2", blob, count=1)
        blob = re.sub(r'(<a:clrScheme name=")[^"]*(")', r"\g<1>DNR Claro\2", blob, count=1)
        blob = re.sub(r'(<a:fontScheme name=")[^"]*(")', r"\g<1>DNR\2", blob, count=1)
        if hasattr(theme, "_element"):      # the notes theme is created as an XML part: its tree is what gets saved
            theme._element = etree.fromstring(blob.encode("utf-8"))
        else:
            theme._blob = blob.encode("utf-8")
    for part in prs.part.package.iter_parts():
        if re.match(r"/ppt/(slideMasters|slideLayouts|notesMasters)/", str(part.partname)) and hasattr(part, "_element"):
            for el in part._element.iter(qn("a:buFont"), qn("a:latin")):
                if not el.get("typeface", "").startswith("+"):
                    el.set("typeface", FONT)


# ---------------------------------------------------------------- figures shared by several slides
HOTEL = nb_table("by_hotel = cancel_summary")
COMP = nb_table("comparador = pd.DataFrame")
DETAIL = nb_table("detail_rows = [")
VAL = nb_table("validation_summary = summarize_cv")
TIERS = nb_table("TIER_ACTIONS =")
SOFT = float(nb_search("THRESHOLD_GRID =", r"Escenario suave 2:1 → umbral ([\d.]+)"))
FIRM = float(nb_search("THRESHOLD_GRID =", r"Escenario firme 1:2 → umbral ([\d.]+)"))
WINNER = "LightGBM (Optuna)"
BASELINE = "Regresión Logística (baseline)"
COVERED = float(nb_search("per_1000 = ", r"cubren el ([\d.]+)% del ingreso"))                 # % of revenue at risk reached
CONTACTED = float(nb_search("per_1000 = ", r"actuando sobre el ([\d.]+)% de las reservas"))   # medium + high tiers
REACHED = num(TIERS.loc["Alto", "pct_cancelaciones"]) + num(TIERS.loc["Medio", "pct_cancelaciones"])
PILOT_KEY = "pilot_pool = no_deposit_scored"
PILOT = nb_table(PILOT_KEY).loc["Alto y medio juntos"]
REACHED_MILLIONS = float(nb_search(PILOT_KEY, r"\(unos ([\d.]+) millones\)"))                 # revenue at risk reached, M€
PER_10_POINTS = num(nb_search(PILOT_KEY, r"\(unos ([\d,]+) €\)"))
PILOT_WEEKS = 12
PILOT_MDE = num(PILOT[f"reduccion_minima_{PILOT_WEEKS}_semanas_pp"])
UPPER_BOUND = "Cota superior, no ingreso recuperado"


# ---------------------------------------------------------------- slides (each one receives its number n)
COVER_LOGO_W = 4.2                    # institutional logo on the cover: 302 px wide on Keynote's 959 px canvas (min 300)


def slide_title(prs, notes, n):
    s = new_slide(prs)
    logo(s, "complex", W - 0.8 - COVER_LOGO_W, 0.75, COVER_LOGO_W)
    left_w = W - 2 * 0.8 - COVER_LOGO_W - 0.55    # text column beside the logo, clear of its clear space
    text(s, 0.8, 0.75, left_w, 0.55, ["Caso práctico de Machine Learning", "Máster en Data Science & IA · Evolve Academy"],
         size=13, color=ACCENT, bold=True, space_after=2, name="Curso")
    _title(s, 0.8, 1.42, left_w, 1.4, "Modelo de cancelaciones hoteleras", 38, INK)
    text(s, 0.8, 2.95, left_w, 0.4, AUTHOR, size=16, color=INK, bold=True, name="Autor")
    text(s, 0.8, 3.55, 11.73, 0.5, "Actuar sobre 2 de cada 5 reservas alcanza 2 de cada 3 cancelaciones", size=21,
         color=INK_2, name="Subtítulo")
    stats = [(es(CONTACTED), "de las reservas sin depósito recibirían una acción: las de riesgo medio y alto"),
             (es(REACHED), "de sus cancelaciones, alcanzadas por esas acciones"),
             (es(REACHED_MILLIONS, 1, " M€"), "de ingreso en riesgo alcanzado por las acciones en cuatro meses. "
                                               f"**{UPPER_BOUND}.**")]
    for i, (big, small) in enumerate(stats):
        x = 0.8 + i * 3.9
        if i:
            vline(s, x - 0.3, 4.45, 1.75, color=GRID)
        text(s, x, 4.35, 3.5, 0.75, big, size=40, color=ACCENT, bold=True)
        text(s, x, 5.15, 3.3, 1.05, small, size=14, color=INK_2, bold_color=INK)
    text(s, 0.8, 6.38, 11.73, 0.4,
         f"Petición a dirección: un piloto de {PILOT_WEEKS} semanas en el City Hotel, con grupo de control", size=16,
         color=ACCENT, bold=True, name="Petición")
    text(s, 0.8, 6.88, 11.73, 0.45,
         "Datos: Hotel Booking Demand (Antonio, de Almeida y Nunes, 2019) · 119.390 reservas de dos hoteles en Portugal "
         "con llegada entre julio de 2015 y agosto de 2017 · cifras de test (mayo–agosto de 2017)", size=11,
         color=MUTED, name="Datos")
    set_notes(s, notes, n)


def slide_problem(prs, notes, n):
    s = new_slide(prs)
    header(s, "El problema de negocio", "Más de una de cada tres reservas se cancela")
    total_res, total_canc = HOTEL["reservas"].map(num).sum(), HOTEL["canceladas"].map(num).sum()

    lw = 4.1
    rect(s, M, CONTENT_TOP, lw, CONTENT_BOTTOM - CONTENT_TOP, fill=CARD, line=BORDER, name="Tamaño del problema")
    text(s, M + 0.3, CONTENT_TOP + 0.3, lw - 0.6, 1.15, es(total_canc / total_res * 100), size=66, color=ACCENT,
         bold=True)
    text(s, M + 0.3, CONTENT_TOP + 1.5, lw - 0.6, 0.8,
         f"de las reservas se cancela: {es(total_canc, 0, '')} de {es(total_res, 0, '')}", size=16)
    hline(s, M + 0.3, CONTENT_TOP + 2.5, lw - 0.6)
    for i, (hotel, label, color) in enumerate([("City Hotel", "City Hotel (Lisboa)", CITY),
                                                ("Resort Hotel", "Resort Hotel (Algarve)", RESORT)]):
        yy = CONTENT_TOP + 2.75 + i * 1.2
        text(s, M + 0.3, yy, lw - 0.6, 0.6, es(num(HOTEL.loc[hotel, "tasa"])), size=34, color=color, bold=True)
        text(s, M + 0.3, yy + 0.62, lw - 0.6, 0.35, label, size=14, color=INK_2)

    x0 = M + lw + 0.35
    wr = W - M - x0
    text(s, x0, CONTENT_TOP, wr, 0.4, "Dos errores con costes distintos", size=18, bold=True)
    cards = [("FN", MAIN, "Cancelación no detectada", "La habitación se queda vacía: **ingreso perdido**."),
             ("FP", COMPARE, "Alerta innecesaria",
              "Se molesta a un cliente que sí iba a venir: **se arriesga la relación**.")]
    cw = (wr - 0.3) / 2
    for i, (tag, color, title, body) in enumerate(cards):
        xx = x0 + i * (cw + 0.3)
        rect(s, xx, CONTENT_TOP + 0.55, cw, 2.35, fill=CARD, line=BORDER, name=f"Error {tag}")
        numbered_circle(s, xx + 0.25, CONTENT_TOP + 0.8, 0.62, tag, fill=color, size=15)
        text(s, xx + 1.02, CONTENT_TOP + 0.8, cw - 1.2, 0.62, title, size=17, bold=True, anchor=MSO_ANCHOR.MIDDLE)
        text(s, xx + 0.25, CONTENT_TOP + 1.62, cw - 0.5, 1.2, body, size=16, color=INK_2)

    rect(s, x0, CONTENT_TOP + 3.2, wr, CONTENT_BOTTOM - CONTENT_TOP - 3.2, fill=TINT, name="Decisión")
    text(s, x0 + 0.3, CONTENT_TOP + 3.45, wr - 0.6, 0.4, "Qué decisión habilita el modelo", size=17, bold=True,
         color=ACCENT)
    text(s, x0 + 0.3, CONTENT_TOP + 3.95, wr - 0.6, 1.2,
         "Puntuar cada reserva por su probabilidad de cancelación para decidir **sobre cuáles actuar**, "
         "**qué hacer con cada una** y **cuántas habitaciones sobrevender** cada noche, equilibrando los dos errores.",
         size=16)
    footer(s, n, "Fuente: notebook §1–§2 · el enunciado define los dos errores: habitación vacía frente a cliente fiel molestado")
    set_notes(s, notes, n)


def _label_rows(s, rows, size=15, gap=0.22):
    """Template layout: black label on the left, bordered box with bullets on the right."""
    lw, sep = 2.6, 0.2
    xr, wr = M + lw + sep, W - 2 * M - lw - sep
    y = CONTENT_TOP
    for label, h, paras in rows:
        label_block(s, M, y, lw, h, label)
        panel(s, xr, y, wr, h, paras, pad=(0.4, 0.15), name=label, size=size, bullets=True, space_after=7,
              anchor=MSO_ANCHOR.MIDDLE)
        y += h + gap


def slide_assumptions(prs, notes, n):
    s = new_slide(prs)
    header(s, "Objetivos y asunciones", "Hipótesis de trabajo prudentes: 7 de las 32 columnas quedan fuera")
    add_back = nb_table("add_back_rows = {}")["dif_con_oficial"].map(num)
    worth = lambda var: es(add_back[var], 4, "").replace("-", "−") if add_back[var] < 0 else "+" + es(add_back[var], 4, "")
    _label_rows(s, [
        ("Objetivos", 0.94, [
            "**Estimar la probabilidad** de que cada reserva se cancele.",
            "**Convertirla en una acción distinta según el riesgo**, equilibrando los dos errores."]),
        ("Hipótesis de trabajo", 2.56, [
            "**Leakage: en caso de duda, fuera.** Quedan fuera 7 de las 32 columnas: estado final y su fecha, "
            "habitación asignada, cambios, lista de espera, parking y país. El depósito, solo como variable de control.",
            "**Se evalúa con el futuro.** Entrenamiento: llegadas hasta abril de 2017. Test: mayo–agosto de 2017. "
            "Todo se elige con validación temporal.",
            "**Duplicados: se conservan.** Sin identificador de reserva, parecen reservas en bloque.",
            "**Límite de los datos.** Cada fila es una foto del día anterior a la llegada, no del momento de reservar."]),
        ("A confirmar con negocio", 1.41, [
            f"**Lo que vale cada duda** (ROC-AUC si el dato se conociera al reservar): país "
            f"**{worth('country')}**, parking **{worth('required_car_parking_spaces')}**, lista de espera "
            f"{worth('days_in_waiting_list')}.",
            "**Lo más raro del dataset:** qué son las reservas no reembolsables que se cancelan en bloque."]),
    ], size=14)
    footer(s, n, "Fuente: notebook §2 (auditoría de leakage), §2.5 (limpieza), §4 (partición temporal) y §9 (lo que vale cada variable)")
    set_notes(s, notes, n)


COLS = [(M + i * (3.95 + 0.24), 3.95) for i in range(3)]
CHART_Y, CHART_H = CONTENT_TOP + 0.52, 2.85
OBS_Y = CHART_Y + CHART_H + 0.13
OBS_H = CONTENT_BOTTOM - OBS_Y


def slide_insights(prs, notes, n):
    s = new_slide(prs)
    header(s, "Insights de negocio", "El riesgo gestionable: agencias online con meses de antelación")

    # 1 · lead time
    lt = nb_table("LT_BINS = ")
    lt_rates = [num(v) for v in lt["tasa"]]
    over90_canc = float(nb_search("LT_BINS = ", r"reservas y ([\d.]+)% de las cancelaciones"))
    lt_labels = ["0", "1-7", "8-30", "31-90", "91-\n180", "181-\n365", "> 365"]
    assert len(lt_labels) == len(lt_rates)
    x, w = COLS[0]
    label_bar(s, x, CONTENT_TOP, w, "La antelación, la señal más visible")

    def draw_lead(ax):
        bars(ax, lt_labels, lt_rates, [MAIN] * len(lt_rates), [es(v) for v in lt_rates], 80, size=9.5)
        ax.set_xlabel("días entre la reserva y la llegada", fontsize=10, color=hx(MUTED))
        ax.tick_params(axis="x", labelsize=10)

    chart(s, x, CHART_Y, w, CHART_H, "diapositiva_04_antelacion.png", draw_lead,
          f"Tasa de cancelación según la antelación: del {es(lt_rates[0])} (mismo día) al {es(lt_rates[-1])} (más de un año)")
    panel(s, x, OBS_Y, w, OBS_H, [
        f"Del **{es(lt_rates[0])}** (mismo día) al **{es(lt_rates[-1])}** (más de un año). Con más de 90 días: "
        f"**{es(over90_canc)}** de las cancelaciones.",
        "→ **Reconfirmar desde unos 90 días; no tocar la última semana.**"], size=13, name="Observaciones")

    # 2 · the anomaly, investigated
    key = 'display(fmt_summary(cancel_summary(df, "deposit_type")))'
    dep, profile = nb_table(key), nb_table(key, 1)
    blocks = nb_table("def cancellation_blocks")
    d_rates = [num(dep.loc[d, "tasa"]) for d in ("No Deposit", "Non Refund")]
    identical = num(profile.loc["% en grupos de filas idénticas", "Non Refund"])
    one_day = num(blocks.loc["% de los bloques cancelados en un solo día", "Non Refund"])
    x, w = COLS[1]
    label_bar(s, x, CONTENT_TOP, w, "Lo raro, investigado: Non Refund")
    chart(s, x, CHART_Y, w, CHART_H, "diapositiva_04_deposito.png",
          lambda ax: bars(ax, ["Sin depósito", "Non Refund"], d_rates, [CONTEXT, ACCENT], [es(v) for v in d_rates],
                          115, size=15),
          f"Tasa de cancelación según el depósito: sin depósito {es(d_rates[0])}, Non Refund {es(d_rates[1])}")
    panel(s, x, OBS_Y, w, OBS_H, [
        f"Ya pagadas, y cancelan el **{es(d_rates[1])}**. El **{es(identical)}** está en bloques de filas idénticas, "
        f"y el **{es(one_day)}** de los bloques se cancela entero en un solo día.",
        "→ **Parecen cupos, no clientes: pregunta para negocio.**"], size=13, name="Observaciones")

    # 3 · the consequence: segments without that block
    seg = nb_table("by_channel = cancel_summary", 1)
    order = ["Groups", "Online TA", "Offline TA/TO", "Corporate", "Direct"]
    allr = [num(seg.loc[o, "tasa"]) for o in order]
    nonr = [num(seg.loc[o, "tasa_sin_NonRefund"]) for o in order]

    def draw_segment(ax):
        pos = range(len(order))
        ax.barh([p - 0.19 for p in pos], allr, height=0.36, color=hx(CONTEXT), label="Todas las reservas")
        ax.barh([p + 0.19 for p in pos], nonr, height=0.36, color=hx(MAIN), label="Sin el bloque Non Refund")
        for p, a, b in zip(pos, allr, nonr):
            ax.text(a + 1, p - 0.19, es(a), va="center", fontsize=10, color=hx(INK_2))
            ax.text(b + 1, p + 0.19, es(b), va="center", fontsize=10, fontweight="bold", color=hx(INK))
        ax.set_yticks(list(pos), order, fontsize=11)
        ax.invert_yaxis()
        ax.set_xlim(0, 80)
        ax.xaxis.set_visible(False)
        ax.spines["bottom"].set_visible(False)
        ax.tick_params(length=0)
        ax.legend(loc="lower center", bbox_to_anchor=(0.42, 1.0), ncol=2, fontsize=9.5, handlelength=1,
                  columnspacing=1)

    x, w = COLS[2]
    label_bar(s, x, CONTENT_TOP, w, "Por segmento, sin ese bloque")
    chart(s, x, CHART_Y, w, CHART_H, "diapositiva_04_segmento.png", draw_segment,
          "Tasa de cancelación por segmento de mercado, con y sin el bloque Non Refund")
    panel(s, x, OBS_Y, w, OBS_H, [
        f"Sin ese bloque, Groups baja del **{es(allr[0])}** al **{es(nonr[0])}**; Online TA sigue en el "
        f"**{es(nonr[1])}**.",
        "→ **El riesgo gestionable está en las agencias online.**"], size=13, name="Observaciones")
    footer(s, n, "Fuente: notebook §2, EDA de negocio (P3, P4 y P6) · 119.390 reservas, julio de 2015 – agosto de 2017")
    set_notes(s, notes, n)


def slide_model(prs, notes, n):
    s = new_slide(prs)
    header(s, "Modelo ganador", "Detecta 3 de cada 4 cancelaciones; 2 de cada 3 donde se decide")
    abl = nb_table("ablation_data = train.assign")
    w_, nd = COMP.loc[WINNER], DETAIL.loc["Sin depósito · umbral operativo"]

    lw = 5.75
    label_bar(s, M, CONTENT_TOP, lw, "Curva ROC en test (mayo–agosto de 2017)")
    picture(s, os.path.join(FIG_DIR, "roc_test.png"), M, CONTENT_TOP + 0.52, lw, 3.85,
            "Curva ROC en test del modelo ganador frente al baseline de Regresión Logística")
    text(s, M, CONTENT_TOP + 4.5, lw, 0.85,
         f"Elegido antes de mirar el test, por la regla fijada: mayor ROC-AUC en validación temporal (LightGBM con "
         f"Optuna **{es(num(VAL.loc[WINNER, 'roc_auc_mean']), 4, '')}**; Random Forest "
         f"{es(num(VAL.loc['Random Forest (RandomSearch)', 'roc_auc_mean']), 4, '')}; baseline sin optimizar "
         f"{es(num(VAL.loc[BASELINE, 'roc_auc_mean']), 4, '')}).", size=12, color=INK_2)

    x0 = M + lw + 0.4
    wr = W - M - x0
    label_bar(s, x0, CONTENT_TOP, wr, f"Métricas en test · umbral {es(num(w_['umbral']), 2, '')}")
    stats = [(es(num(w_["AUC"]), 3, ""), "ROC-AUC", f"baseline {es(num(COMP.loc[BASELINE, 'AUC']), 3, '')}"),
             (es(num(w_["recall"]) * 100), "Recall", "cancelaciones detectadas"),
             (es(num(w_["precision"]) * 100), "Precisión", "alertas acertadas"),
             (es(num(w_["f1-score"]), 3, ""), "F1", "equilibrio de ambas")]
    sw = (wr - 0.45) / 4
    for i, (big, name, small) in enumerate(stats):
        xx = x0 + i * (sw + 0.15)
        rect(s, xx, CONTENT_TOP + 0.56, sw, 1.42, fill=CARD, line=BORDER, name=f"Métrica {name}")
        text(s, xx + 0.05, CONTENT_TOP + 0.64, sw - 0.1, 0.5, big, size=26, color=ACCENT, bold=True,
             align=PP_ALIGN.CENTER)
        text(s, xx + 0.06, CONTENT_TOP + 1.18, sw - 0.12, 0.75, [f"**{name}**", small], size=12, color=INK_2,
             align=PP_ALIGN.CENTER, space_after=0)
    text(s, x0, CONTENT_TOP + 2.08, wr, 0.46,
         f"**Donde se decide** (sin depósito): ROC-AUC **{es(num(nd['AUC']), 3, '')}** · recall "
         f"**{es(num(nd['recall']) * 100)}** · precisión {es(num(nd['precision']) * 100)}", size=13)

    ty = CONTENT_TOP + 2.64
    label_bar(s, x0, ty, wr, "La misma métrica, sin cautelas y con ellas")
    rows = [("Sin cautelas: partición aleatoria y todo menos el resultado",
             num(abl.loc["N · Partición aleatoria + S0 (referencia ingenua)", "roc_auc"]), INK_2, False),
            ("Partición aleatoria, variables oficiales",
             num(abl.loc["N2 · Partición aleatoria + conjunto oficial", "roc_auc"]), INK_2, False),
            ("Validación temporal, variables oficiales", num(abl.loc["S2 · S1 sin country", "roc_auc"]), SECOND, False),
            ("Modelo ganador (optimizado), en test", num(w_["AUC"]), ACCENT, True)]
    ry, rh = ty + 0.5, 0.4
    text(s, x0, ry, wr - 1.0, 0.3, "Enfoque", size=12, color=MUTED, bold=True)
    text(s, W - M - 1.0, ry, 1.0, 0.3, "ROC-AUC", size=12, color=MUTED, bold=True, align=PP_ALIGN.RIGHT)
    ry += 0.32
    for label, value, color, strong in rows:
        hline(s, x0, ry, wr)
        text(s, x0, ry + 0.06, wr - 1.0, rh - 0.06, label, size=13, bold=strong, anchor=MSO_ANCHOR.MIDDLE)
        text(s, W - M - 1.0, ry + 0.06, 1.0, rh - 0.06, es(value, 3, ""), size=16, color=color, bold=True,
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
        ry += rh
    hline(s, x0, ry, wr)
    text(s, x0, ry + 0.08, wr, 0.3, "Tres primeras filas: mismo LightGBM estándar, en validación.", size=12,
         color=MUTED)
    footer(s, n, "Fuente: notebook §9 (selección y ablación) y §10 (test: 22.177 reservas; sin depósito, 20.129)")
    set_notes(s, notes, n)


def slide_variables(prs, notes, n):
    s = new_slide(prs)
    header(s, "Variables más importantes", "Canal, antelación y compromiso del cliente explican el riesgo")
    prof = nb_table("risk_cut = ")
    hi, rest = prof["10 % de más riesgo"], prof["Resto de reservas sin depósito"]
    sample = nb_search("explainer = shap.TreeExplainer", r"Reservas explicadas: ([\d,]+)")
    d_key = "booking_d = high_tier.index"
    d_proba = float(nb_search(d_key, r"probabilidad mediana ([\d.]+)%"))
    d_card = nb_table(d_key).iloc[:, 0]
    assert d_card["probabilidad"] == f"{d_proba}%" and str(d_card["is_canceled"]) == "0"   # the text below says «llegó»

    lw, img_h = 6.05, 2.95
    label_bar(s, M, CONTENT_TOP, lw, f"SHAP summary plot ({es(num(sample), 0, '')} reservas de test)")
    picture(s, os.path.join(FIG_DIR, "shap_summary.png"), M, CONTENT_TOP + 0.5, lw, img_h,
            "SHAP summary plot del modelo ganador sobre una muestra de reservas de test")
    x0 = M + lw + 0.23
    wr = W - M - x0
    label_bar(s, x0, CONTENT_TOP, wr, "Waterfall de una reserva típica del tramo alto")
    picture(s, os.path.join(FIG_DIR, "shap_waterfall_reserva_d.png"), x0, CONTENT_TOP + 0.5, wr, img_h,
            "Waterfall SHAP de la reserva D, la de probabilidad mediana del tramo alto: suman riesgo no tener "
            "peticiones especiales, la agencia online y la antelación")

    oy = CONTENT_TOP + 0.5 + img_h + 0.1
    panel(s, M, oy, W - 2 * M, 0.62,
          f"**Lo que más pesa**, aparte del depósito (variable de control): peticiones especiales, antelación, segmento "
          f"y agencia. En la reserva de la derecha ({es(d_proba)} de probabilidad; llegó) ninguna señal manda: se suman.",
          pad=(0.2, 0.08), name="Observaciones", size=13, anchor=MSO_ANCHOR.MIDDLE)

    py = oy + 0.62 + 0.12
    ph = CONTENT_BOTTOM - py
    label_block(s, M, py, 2.6, ph, "Perfil de mayor riesgo", size=15)
    rect(s, M + 2.8, py, W - 2 * M - 2.8, ph, fill=CARD, line=BORDER, name="Perfil")
    traits = [(es(num(hi["% agencia online (Online TA)"])), "agencia online"),
              (es(num(hi["% sin peticiones especiales"])), "sin peticiones especiales"),
              (f"{num(hi['Antelación mediana (días)']):.0f} días",
               f"de antelación mediana ({num(rest['Antelación mediana (días)']):.0f} el resto)"),
              (es(num(hi["% City Hotel"])), "en el City Hotel")]
    tw = 1.78
    for i, (big, small) in enumerate(traits):
        xx = M + 3.05 + i * (tw + 0.1)
        text(s, xx, py + 0.1, tw, 0.42, big, size=20, bold=True)
        text(s, xx, py + 0.54, tw, 0.42, small, size=12, color=INK_2)
    xs = M + 3.05 + 4 * (tw + 0.1) + 0.15
    vline(s, xs - 0.2, py + 0.15, ph - 0.3)
    text(s, xs, py + 0.06, W - M - xs - 0.15, 0.5, es(num(hi["Cancelación real"])), size=28, color=ACCENT, bold=True)
    text(s, xs, py + 0.56, W - M - xs - 0.15, 0.42, ["se cancela", f"resto: {es(num(rest['Cancelación real']))}"],
         size=12, color=INK_2, space_after=0)
    footer(s, n, "Fuente: notebook §11 · reserva elegida por regla (probabilidad mediana del tramo alto) · perfil = 10 % de reservas sin depósito con más riesgo en test")
    set_notes(s, notes, n)


def slide_action(prs, notes, n):
    s = new_slide(prs)
    header(s, "Propuesta de negocio · Acción", "Una acción distinta por tramo: qué se le dice a cada cliente")
    gain = nb_table("def cumulative_gain")
    impact = nb_table("per_1000 = ")["por cada 1.000 reservas sin depósito"].map(num)
    times = float(nb_search("per_1000 = ", r"alcanza ([\d.]+) veces"))

    lw = 6.55
    text(s, M, CONTENT_TOP, lw, 0.4, "Tres tramos de riesgo (reservas sin depósito)", size=16, bold=True)
    specs = [("Alto", f"probabilidad ≥ {es(FIRM, 2, '')}",
              "«Pague ahora y le mejoramos la habitación o el precio.» Voluntaria: solo cuesta si el cliente acepta."),
             ("Medio", f"entre {es(SOFT, 2, '')} y {es(FIRM, 2, '')}",
              "«Confirme su llegada con un clic, o cambie la fecha.» Casi sin coste; si cancela, la habitación se "
              "revende antes."),
             ("Bajo", f"probabilidad < {es(SOFT, 2, '')}", "No se molesta a quien lo más probable es que venga.")]
    ty, th, tg = CONTENT_TOP + 0.47, 1.4, 0.12
    for i, (tier, rng, message) in enumerate(specs):
        yy = ty + i * (th + tg)
        fg, fg2 = (ON_FILL, ON_FILL) if tier == "Alto" else (INK, INK_2)
        rect(s, M, yy, lw, th, fill=TIER[tier], shape=MSO_SHAPE.ROUNDED_RECTANGLE, name=f"Tramo {tier}")
        text(s, M + 0.22, yy + 0.1, 4.3, 0.34, f"**Tramo {tier.lower()}** · {rng}", size=13, color=fg)
        text(s, M + 0.22, yy + 0.42, 4.3, 0.32, TIERS.loc[tier, "accion"], size=15, color=fg, bold=True)
        text(s, M + 0.22, yy + 0.76, 4.3, 0.62, message, size=12, color=fg)
        text(s, M + 4.6, yy + 0.16, lw - 4.82, 0.5, es(num(TIERS.loc[tier, "tasa_cancelacion"])), size=26, color=fg,
             bold=True, align=PP_ALIGN.RIGHT)
        text(s, M + 4.6, yy + 0.7, lw - 4.82, 0.5,
             ["se cancela", f"{es(num(TIERS.loc[tier, 'pct_reservas']))} de las reservas"], size=11, color=fg2,
             align=PP_ALIGN.RIGHT, space_after=0)
    text(s, M, ty + 3 * th + 2 * tg + 0.08, lw, 0.42,
         "**Nunca un depósito exigido después de reservar.** Exentos de la oferta: clientes repetidores y reservas con "
         "empresa.", size=12, color=INK_2)

    x0 = M + lw + 0.35
    wr = W - M - x0
    label_bar(s, x0, CONTENT_TOP, wr, "Curva de ganancia en test (reservas sin depósito)")
    xs = [0] + [10 * k for k in range(1, 11)]
    canc = [0] + [num(v) for v in gain["pct_acum_cancelaciones"]]
    rev = [0] + [num(v) for v in gain["pct_acum_ingreso_en_riesgo"]]

    def draw_gain(ax):
        ax.plot(xs, rev, color=hx(SECOND), linewidth=2.4, label="Ingreso en riesgo alcanzado")
        ax.plot(xs, canc, color=hx(MAIN), linewidth=2.4, label="Cancelaciones alcanzadas")
        ax.plot([0, 100], [0, 100], color=hx(MUTED), linewidth=1, linestyle="--", label="Eligiendo al azar")
        # the two tiers that receive an action: CONTACTED % of the bookings
        ax.plot([CONTACTED, CONTACTED], [0, COVERED], color=hx(MUTED), linewidth=1, linestyle=":")
        ax.plot(CONTACTED, COVERED, "o", color=hx(SECOND), markersize=7)
        ax.plot(CONTACTED, REACHED, "o", color=hx(MAIN), markersize=7)
        ax.text(CONTACTED - 2, COVERED + 3, es(COVERED), ha="right", fontsize=11, fontweight="bold", color=hx(SECOND))
        ax.text(CONTACTED + 2, REACHED - 8, es(REACHED), ha="left", fontsize=11, fontweight="bold", color=hx(ACCENT))
        ax.set_xlim(0, 100)
        ax.set_xticks(range(0, 101, 20), [f"{v}{NBSP}%" for v in range(0, 101, 20)], fontsize=10)
        ax.set_xlabel(f"% de reservas sobre las que se actúa (tramos alto y medio: {es(CONTACTED)})", fontsize=10,
                      color=hx(INK_2))
        pct_axis(ax, 100, 25)
        ax.set_yticks(range(25, 101, 25), [f"{v}{NBSP}%" for v in range(25, 101, 25)])
        ax.tick_params(axis="y", labelsize=10)
        ax.legend(loc="lower right", fontsize=10, handlelength=1.5)

    chart(s, x0, CONTENT_TOP + 0.5, wr, 2.75, "diapositiva_07_ganancia.png", draw_gain,
          f"Curva de ganancia en test: actuando sobre el {es(CONTACTED)} de las reservas sin depósito se alcanza el "
          f"{es(REACHED)} de sus cancelaciones y el {es(COVERED)} de su ingreso en riesgo")
    ky = CONTENT_TOP + 3.35
    text(s, x0, ky, wr, 0.5,
         f"Por cada 1.000 reservas sin depósito: **{es(impact['Reservas sobre las que se actúa (tramos medio y alto)'], 0, '')}** "
         f"acciones alcanzan **{es(impact['· cancelaciones detectadas'], 0, '')}** cancelaciones, "
         f"**{es(times, 2, '')} veces** más que eligiendo al azar.", size=13)
    sy = ky + 0.62
    panel(s, x0, sy, wr, CONTENT_BOTTOM - sy,
          f"**Hipótesis, no resultados.** Los umbrales salen de dos supuestos de coste: {es(SOFT, 2, '')} es el óptimo si "
          f"una cancelación no detectada cuesta el doble que una alerta innecesaria; {es(FIRM, 2, '')}, si es al "
          "revés. El coste de cada acción lo fija Revenue Management; cuántas cancelaciones evita solo lo dirá el piloto.",
          pad=(0.15, 0.08), fill=TINT, line=None, name="Hipótesis", size=12, anchor=MSO_ANCHOR.MIDDLE)
    footer(s, n, "Fuente: notebook §9–§10 · umbrales fijados con predicciones out-of-fold; cifras de test (20.129 reservas sin depósito)")
    set_notes(s, notes, n)


def slide_usage(prs, notes, n):
    s = new_slide(prs)
    header(s, "Propuesta de negocio · Cómo usar el modelo", "Puntuar al reservar, avisar si cambia de tramo y sumar cada noche")
    timing = "status_date = pd.to_datetime"
    first_week = float(nb_search(timing, r"el ([\d.]+)% se cancela en la primera semana"))
    no_margin = float(nb_search(timing, r"; ([\d.]+)% sin el bloque Non Refund\)"))
    cal = nb_table("isotonic = IsotonicRegression")
    gap = num(cal.loc[WINNER, "desviacion"])
    resort_gap = float(nb_search("isotonic = IsotonicRegression", r"'Resort Hotel': '(-?[\d.]+)%'"))

    text(s, M, CONTENT_TOP, 6, 0.35, "Cada reserva", size=16, bold=True)
    steps = [("Entra la reserva", f"Se puntúa al crearse: el {es(first_week)} de las cancelaciones se produce en la "
                                  "primera semana tras reservar."),
             ("Cambia la reserva", "Se vuelve a puntuar. La alerta salta cuando la reserva cambia de tramo."),
             ("Alerta con su motivo", "Cada alerta lleva su explicación SHAP: el equipo de reservas ve por qué salta."),
             ("Acción del tramo", "Oferta de prepago con ventaja, reconfirmación o nada. Exentos: repetidores y empresas.")]
    k, ag = len(steps), 0.32
    sw = (W - 2 * M - (k - 1) * ag) / k
    sy, sh = CONTENT_TOP + 0.42, 1.92
    for i, (title, body) in enumerate(steps):
        xx = M + i * (sw + ag)
        rect(s, xx, sy, sw, sh, fill=CARD, line=BORDER, name=f"Paso {i + 1}")
        numbered_circle(s, xx + 0.2, sy + 0.16, 0.5, str(i + 1))
        text(s, xx + 0.82, sy + 0.16, sw - 0.97, 0.5, title, size=14, bold=True, anchor=MSO_ANCHOR.MIDDLE)
        text(s, xx + 0.2, sy + 0.76, sw - 0.4, sh - 0.82, body, size=12.5, color=INK_2)
        if i < k - 1:
            a = s.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(xx + sw + 0.07), Inches(sy + sh / 2 - 0.15),
                                   Inches(0.18), Inches(0.3))
            a.fill.solid()
            a.fill.fore_color.rgb = rgb(CONTEXT)
            a.line.fill.background()
            a.shadow.inherit = False
            a.name = "Flecha"

    oy = sy + sh + 0.2
    text(s, M, oy, 6, 0.35, "Cada noche", size=16, bold=True)
    ob_y, ob_h = oy + 0.42, 1.14
    rect(s, M, ob_y, W - 2 * M, ob_h, fill=TINT, name="Overbooking")
    numbered_circle(s, M + 0.2, ob_y + (ob_h - 0.5) / 2, 0.5, "Σ", fill=SECOND, size=16)
    text(s, M + 0.88, ob_y + 0.08, 6.25, ob_h - 0.16,
         "**Overbooking y reventa:** la suma de las probabilidades de la noche da las cancelaciones esperadas. Saberlo "
         f"antes permite volver a vender: solo el **{es(no_margin)}** llega en la última semana o no se presenta "
         "(sin el bloque Non Refund).", size=13, anchor=MSO_ANCHOR.MIDDLE)
    text(s, M + 7.45, ob_y + 0.08, W - 2 * M - 7.65, ob_h - 0.16,
         f"**Antes, recalibrar por hotel:** en test el modelo esperaba un {es(-gap)} menos de cancelaciones de las "
         f"reales ({es(-resort_gap)} menos en el Resort).", size=13, color=INK_2, bold_color=brand.COPPER_DARK,
         anchor=MSO_ANCHOR.MIDDLE)   # on the platinum panel copper would stay at 3.95:1; the dark copper reaches 5.5:1

    gy = ob_y + ob_h + 0.2
    gw = (W - 2 * M - 0.3) / 2
    for i, (title, body) in enumerate([
            ("Quién decide", "Revenue Management fija los costes de cada error y los umbrales; el equipo de reservas "
                             "ejecuta las acciones."),
            ("La acción cambia los datos", "Quien acepta el prepago deja de parecerse a las reservas que el modelo "
                                           "conoce: grupo de control permanente, y reentrenar y recalibrar cada "
                                           "temporada.")]):
        panel(s, M + i * (gw + 0.3), gy, gw, CONTENT_BOTTOM - gy, f"**{title}.** {body}", pad=(0.2, 0.1), name=title,
              size=13, anchor=MSO_ANCHOR.MIDDLE)
    footer(s, n, "Fuente: notebook §2 (P8, momento de la cancelación), §10 (calibración) y §11 (explicaciones SHAP)")
    set_notes(s, notes, n)


def slide_request(prs, notes, n):
    s = new_slide(prs)
    header(s, "Conclusiones, próximos pasos y otros análisis",
           f"Petición: aprobar un piloto de {PILOT_WEEKS} semanas en el City Hotel")
    weekly = num(PILOT["reservas_por_semana"])
    _label_rows(s, [
        ("Conclusión y petición", 1.65, [
            "**Conclusión:** el modelo ordena bien el riesgo, pero predecir no es prevenir. Falta saber cuántas "
            "cancelaciones evita cada acción, y eso solo lo mide un experimento.",
            f"**Petición:** un piloto de {PILOT_WEEKS} semanas en el City Hotel. Las reservas sin depósito de riesgo "
            f"medio y alto (unas **{weekly:.0f} por semana**) se reparten al azar entre la acción de su tramo y un "
            "grupo de control."]),
        ("Métrica de éxito", 1.88, [
            f"Que la tasa de cancelación del grupo con acción baje **al menos {es(PILOT_MDE, 1, '')} puntos** frente al "
            f"control (lo mínimo detectable en {PILOT_WEEKS} semanas, como cota optimista) y que el ingreso retenido "
            "supere el coste de las acciones.",
            f"**En juego: {es(REACHED_MILLIONS, 1, ' M€')}** de ingreso en riesgo alcanzado por las acciones en cuatro "
            f"meses, en los dos hoteles. **{UPPER_BOUND}:** cada 10 puntos de eficacia serían unos "
            f"{es(PER_10_POINTS, 0, ' €')}."]),
        ("Próximos pasos y otros análisis", 1.42, [
            "**Datos:** pedir al sistema de reservas un identificador y una foto de cada reserva al crearse; llevar "
            "al equipo comercial las preguntas pendientes.",
            "**Otros análisis:** condiciones de la tarifa según el riesgo en el momento de reservar, canal directo "
            "frente a agencias online, modelos por hotel y predicción de cuándo se cancela."]),
    ], size=14, gap=0.2)
    footer(s, n, "Fuente: notebook §10 (dimensionamiento del piloto) y §12 (conclusiones) · cifras de test, mayo–agosto de 2017")
    set_notes(s, notes, n)


SLIDES = (slide_title, slide_problem, slide_assumptions, slide_insights, slide_model, slide_variables, slide_action,
          slide_usage, slide_request)


def main():
    option = lambda flag, default=None: sys.argv[sys.argv.index(flag) + 1] if flag in sys.argv else default
    notes = read_notes(option("--notes")) if option("--notes") else None
    assert notes is None or sorted(notes) == list(range(1, N_SLIDES + 1)), f"notas: secciones {sorted(notes)}"
    out = option("--out", OUT)
    os.makedirs(FIG_DIR, exist_ok=True)
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(W), Inches(H)
    prs.core_properties.title = "Modelo de cancelaciones hoteleras"
    prs.core_properties.subject = "Caso práctico de Machine Learning · Evolve Academy"
    prs.core_properties.language = "es-ES"
    prs.core_properties.author = AUTHOR
    prs.core_properties.comments = "Predicción de cancelación de reservas hoteleras: presentación de 9 diapositivas."
    # python-pptx's blank template carries its own author and 2013 dates in the file properties: replace them
    prs.core_properties.last_modified_by = AUTHOR
    prs.core_properties.created = prs.core_properties.modified = datetime.datetime.now(
        datetime.timezone.utc).replace(tzinfo=None, microsecond=0)
    assert len(SLIDES) == N_SLIDES
    for n, build in enumerate(SLIDES, 1):   # the slide number drives the page counter: order can change safely
        build(prs, notes, n)
    _brand_theme(prs)     # at the end: with speaker notes, their master and theme only exist once they are written
    _fix_package(prs)
    prs.save(out)
    print(f"Presentación escrita: {out} ({len(prs.slides)} diapositivas)")


if __name__ == "__main__":
    main()
