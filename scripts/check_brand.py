"""Brand compliance checks: everything the project publishes against the DNR brand manual (tokens in brand.py).

1. Brand files: the logo files with clear space are faithful crops of assets/brand/ (never recoloured or stretched).
2. Notebook: its palette is the brand's, no other colour is written in the code, and every figure is opaque, sits on
   the brand canvas and only shows brand colours (or blends of two of them).
3. Exported figures (slides/img, plus any folder given on the command line): same pixel checks.
4. Deck: colours and fonts of every slide, theme, backgrounds, one logo per slide (right version, minimum size, aspect
   ratio, nothing inside its clear space, light surface underneath) and WCAG AA contrast of every text.
5. Word documents given on the command line: colours, fonts (used and embedded), page colour, logos and contrast
   of text on fills.

    python scripts/check_brand.py [document.docx ...] [figure_folder ...]

Exits with an error if any check fails.
"""
import base64
import glob
import hashlib
import io
import itertools
import json
import os
import re
import sys
import zipfile

import nbformat
import numpy as np
from PIL import Image
from pptx import Presentation
from pptx.util import Emu

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import brand   # noqa: E402

ROOT = brand.ROOT
NOTEBOOK = os.path.join(ROOT, "prediccion_cancelaciones_hoteleras.ipynb")
DECK = os.path.join(ROOT, "slides", "prediccion_cancelaciones_hoteleras.pptx")
DOCS = [os.path.abspath(a) for a in sys.argv[1:] if a.lower().endswith(".docx")]
FIGURE_DIRS = [os.path.join(ROOT, "slides", "img")] + [os.path.abspath(a) for a in sys.argv[1:] if os.path.isdir(a)]
PALETTE = set(brand.PALETTE.values())
PALETTE_RGB = np.array([[int(c[i:i + 2], 16) for i in (0, 2, 4)] for c in sorted(PALETTE)], dtype=float)
FONTS = {brand.FONT, brand.MONO}
TOLERANCE = 10                      # RGB distance (0–255) to the nearest blend of two brand colours
MAX_OFF_SHARE = 0.01                # share of pixels of a figure allowed beyond that tolerance (text over colour scales)
CANVAS_PX = 959                     # Keynote's canvas for a 16:9 deck: the strictest width to measure «px on screen»

failures = []


def check(ok, message):
    print(("  ✓ " if ok else "  ✗ ") + message)
    if not ok:
        failures.append(message)


def sha(path):
    return hashlib.sha256(open(path, "rb").read()).hexdigest()


# ---------------------------------------------------------------- pixels
SEGMENTS = np.array([(a, b) for a, b in itertools.combinations(PALETTE_RGB, 2)])


def off_palette(image):
    """(share of pixels farther than TOLERANCE from any blend of two brand colours, the three most frequent of them)."""
    arr = np.asarray(image.convert("RGB")).reshape(-1, 3)
    colours, counts = np.unique(arr, axis=0, return_counts=True)
    p = colours.astype(float)
    a, b = SEGMENTS[:, 0], SEGMENTS[:, 1]
    ab = b - a
    t = np.clip(((p[:, None, :] - a[None]) * ab[None]).sum(-1) / (ab * ab).sum(-1)[None], 0, 1)
    dist = np.linalg.norm(p[:, None, :] - (a[None] + t[..., None] * ab[None]), axis=-1).min(axis=1)
    bad = dist > TOLERANCE
    worst = sorted(zip(counts[bad], colours[bad].tolist()), reverse=True)[:3]
    return counts[bad].sum() / counts.sum(), ["#%02X%02X%02X ×%d" % (*c, n) for n, c in worst]


def check_image(name, image, canvas=True, palette=True):
    problems = []
    if image.mode in ("RGBA", "LA") and image.getchannel("A").getextrema()[0] < 255:
        problems.append("tiene transparencia")
    rgb = image.convert("RGB")
    w, h = rgb.size
    if canvas and {rgb.getpixel(xy) for xy in ((0, 0), (w - 1, 0), (0, h - 1), (w - 1, h - 1))} != {(250, 250, 250)}:
        problems.append("el fondo no es el lienzo #FAFAFA")
    if palette:
        share, worst = off_palette(rgb)
        if share > MAX_OFF_SHARE:
            problems.append(f"{share:.1%} de píxeles fuera de la paleta: {worst}")
    return problems


# ---------------------------------------------------------------- 1. brand files
def check_brand_files():
    print("\n== Archivos de marca")
    meta = brand.logo_meta()
    for name, (fname, _, _) in brand.LOGOS.items():
        m = meta[name]
        g = brand.logo_geometry(name)
        check(tuple(g["box"]) == tuple(m["box"]) and g["clear"] == m["clear_space_px"],
              f"{fname}: caja del dibujo {g['box']} y área de respeto {g['clear']} px, como al generar los derivados")
        x0, y0, x1, y1 = g["box"]
        src = Image.open(os.path.join(brand.BRAND_DIR, fname)).convert("RGBA")
        full = Image.new("RGBA", (x1 - x0 + 2 * g["clear"], y1 - y0 + 2 * g["clear"]), (0, 0, 0, 0))
        full.paste(src.crop((x0, y0, x1, y1)), (g["clear"], g["clear"]))
        asset = Image.open(brand.logo_asset(name)).convert("RGBA")
        same_ratio = abs(asset.width / asset.height - full.width / full.height) < 0.002
        ref = np.asarray(full.resize(asset.size, Image.LANCZOS)).astype(int)
        diff = np.abs(ref - np.asarray(asset).astype(int)).max()
        check(same_ratio and diff <= 2, f"{os.path.basename(brand.logo_asset(name))}: mismo dibujo que {fname}, sin estirar ni "
              f"recolorear (diferencia máxima de píxel {diff})")
        border = np.asarray(asset)[..., 3]
        c = round(g["clear"] * asset.width / full.width) - 2
        clear = max(border[:c].max(), border[-c:].max(), border[:, :c].max(), border[:, -c:].max())
        check(clear <= brand.ALPHA_INK, f"{os.path.basename(brand.logo_asset(name))}: área de respeto de {c + 2} px vacía en los cuatro lados")
    missing = [family for family in (brand.FONT, brand.MONO) if not brand.font_file(family)]
    if missing:
        print(f"  · aviso: {' y '.join(missing)} no está(n) instalada(s) en este equipo; los ficheros se verán con otra tipografía")
    else:
        check(True, f"tipografías disponibles en este equipo: {brand.FONT} y {brand.MONO}")


# ---------------------------------------------------------------- 2. notebook
def check_notebook():
    print("\n== Notebook")
    nb = nbformat.read(NOTEBOOK, 4)
    code = "\n".join(c.source for c in nb.cells if c.cell_type == "code")
    hexes = {h.upper() for h in re.findall(r"#([0-9A-Fa-f]{6})\b", code)}
    check(hexes <= PALETTE, f"colores escritos en el código: {len(hexes)}, todos de la paleta" +
          ("" if hexes <= PALETTE else f" · ajenos: {sorted(hexes - PALETTE)}"))
    for name in ("COPPER", "COPPER_DARK", "COPPER_LIGHT", "MIDNIGHT", "ANTHRACITE", "SLATE", "ALUMINIUM", "PLATINUM", "CANVAS"):
        m = re.search(r"^(.*\b%s\b[^=\n]*)=\s*(.+)$" % name, code, flags=re.M)
        names = [n.strip() for n in m.group(1).split(",")]
        values = re.findall(r"#([0-9A-Fa-f]{6})", m.group(2))
        if len(values) != len(names) or values[names.index(name)].upper() != brand.PALETTE[name]:
            check(False, f"la constante {name} del notebook no coincide con brand.py")
    check(True, "las nueve constantes de color del notebook coinciden con brand.py")
    named = set(re.findall(r"\b(?:color|c|edgecolor|facecolor)=[\"']([a-z]+)[\"']", code)) - {"white"}
    cmaps = set(re.findall(r"cmap=[\"']([A-Za-z_]+)[\"']", code))
    check(not named and not cmaps, "ningún color con nombre ni escala de color ajena a la marca en el código" +
          (f" · {sorted(named | cmaps)}" if named or cmaps else ""))
    check('"font.family"] = "Inter"' in code, "los gráficos usan Inter cuando está instalada")
    images, bad = 0, []
    for i, cell in enumerate(nb.cells):
        if cell.cell_type != "code":
            continue
        for out in cell.get("outputs", []):
            if "image/png" in out.get("data", {}):
                images += 1
                im = Image.open(io.BytesIO(base64.b64decode(out.data["image/png"])))
                is_logo = "LOGO_PATH" in cell.source
                problems = check_image(f"celda {i}", im, palette=not is_logo)
                if problems:
                    bad.append(f"celda {i}: {'; '.join(problems)}")
    check(not bad, f"{images} figuras: opacas, sobre el lienzo de marca y con colores de la paleta" + "".join("\n      " + b for b in bad))
    logo_cells = [c for c in nb.cells if c.cell_type == "code" and "LOGO_PATH" in c.source]
    has_logo = len(logo_cells) == 1 and any("image/png" in o.get("data", {}) for o in logo_cells[0].get("outputs", []))
    check(has_logo, "el sello del autor (logotipo sobre lienzo claro) está en la salida de la celda de entorno")
    if has_logo:
        png = next(o.data["image/png"] for o in logo_cells[0].outputs if "image/png" in o.get("data", {}))
        im = Image.open(io.BytesIO(base64.b64decode(png))).convert("RGB")
        arr = np.asarray(im).astype(int)
        ink = np.abs(arr - 250).max(axis=-1) > 12
        ys, xs = np.where(ink)
        width, margin = xs.max() - xs.min() + 1, min(xs.min(), im.width - 1 - xs.max(), ys.min(), im.height - 1 - ys.max())
        need = brand.logo_geometry("simple")["clear"] / (brand.logo_geometry("simple")["box"][2] - brand.logo_geometry("simple")["box"][0]) * width
        check(width >= brand.LOGOS["simple"][1] and margin >= need - 1,
              f"sello: logotipo de {width} px de ancho (mínimo {brand.LOGOS['simple'][1]}) con {margin} px libres alrededor (mínimo {need:.0f})")


# ---------------------------------------------------------------- 3. exported figures
def check_figures():
    print("\n== Figuras exportadas")
    for d in FIGURE_DIRS:
        bad, files = [], sorted(glob.glob(os.path.join(d, "*.png")))
        for f in files:
            problems = check_image(os.path.basename(f), Image.open(f))
            if problems:
                bad.append(f"{os.path.basename(f)}: {'; '.join(problems)}")
        check(not bad, f"{os.path.relpath(d, ROOT)}: {len(files)} figuras opacas, sobre el lienzo y en la paleta" + "".join("\n      " + b for b in bad))


# ---------------------------------------------------------------- 4. deck
def _rect(shape):
    return shape.left, shape.top, shape.left + shape.width, shape.top + shape.height


def _overlap(a, b):
    return min(a[2], b[2]) - max(a[0], b[0]) > 0 and min(a[3], b[3]) - max(a[1], b[1]) > 0


def _fill(shape):
    try:
        if shape.shape_type != 13 and shape.fill.type == 1:
            return str(shape.fill.fore_color.rgb)
    except (AttributeError, TypeError):
        pass
    return None


def check_deck():
    print("\n== Presentación")
    z = zipfile.ZipFile(DECK)
    parts = {n: z.read(n).decode("utf-8") for n in z.namelist() if n.endswith(".xml")}
    used = {}
    for name, xml in parts.items():
        if re.match(r"ppt/(slides|theme|slideMasters|slideLayouts|notesMasters|notesSlides)/", name):
            for c in re.findall(r'<a:srgbClr val="([0-9A-Fa-f]{6})"', xml):
                used.setdefault(c.upper(), set()).add(name.split("/")[1])
    effects = sorted({name.split("/")[1] for name, xml in parts.items() if name.startswith("ppt/")
                      and re.search(r"<a:(gradFill|outerShdw|innerShdw|glow|softEdge|reflection)\b", xml)})
    check(not effects, "sin degradados, sombras ni resplandores en ninguna parte del fichero" + (f" · en: {effects}" if effects else ""))
    alien = {c: sorted(w) for c, w in used.items() if c not in PALETTE}
    check(not alien, f"colores del fichero (diapositivas, tema, patrones): {len(used)}, todos de la paleta" + (f" · ajenos: {alien}" if alien else ""))
    fonts = set()
    for name, xml in parts.items():
        if name.startswith("ppt/"):
            fonts |= set(re.findall(r'<a:(?:latin|ea|cs|buFont) typeface="([^"]*)"', xml))
    fonts = {f for f in fonts if f and not f.startswith("+")}
    check(fonts <= FONTS, f"tipografías del fichero: {sorted(fonts)}")
    theme = next(xml for n, xml in parts.items() if n.startswith("ppt/theme/theme1"))
    check('name="DNR Claro"' in theme and f'<a:latin typeface="{brand.FONT}"' in theme, "tema del fichero: «DNR Claro», con Inter y los colores de la marca")

    prs = Presentation(DECK)
    px_per_emu = CANVAS_PX / prs.slide_width
    problems, contrast_min = [], (99, "")
    for n, slide in enumerate(prs.slides, 1):
        bg = str(slide.background.fill.fore_color.rgb) if slide.background.fill.type == 1 else None
        if bg != brand.CANVAS:
            problems.append(f"diapositiva {n}: fondo {bg}")
        shapes = list(slide.shapes)
        logos = [s for s in shapes if s.shape_type == 13 and s.name.startswith("Logotipo DNR")]
        want = "complex" if n == 1 else "simple"
        if len(logos) != 1 or want not in logos[0].name:
            problems.append(f"diapositiva {n}: se esperaba un logotipo «{want}» y hay {[s.name for s in logos]}")
            continue
        lg = logos[0]
        if hashlib.sha256(lg.image.blob).hexdigest() != sha(brand.logo_asset(want)):
            problems.append(f"diapositiva {n}: el logotipo no es el fichero de marca")
        visible, ratio = brand.logo_ratio(want)
        if abs(lg.height / lg.width - ratio) > 0.003:
            problems.append(f"diapositiva {n}: logotipo deformado")
        px, mm = lg.width * visible * px_per_emu, Emu(int(lg.width * visible)).mm
        if px < brand.LOGOS[want][1] or mm < brand.LOGOS[want][2]:
            problems.append(f"diapositiva {n}: logotipo de {px:.0f} px / {mm:.0f} mm, bajo el mínimo")
        if lg.left < 0 or lg.top < 0 or lg.left + lg.width > prs.slide_width or lg.top + lg.height > prs.slide_height:
            problems.append(f"diapositiva {n}: el área de respeto del logotipo se sale de la diapositiva")
        inside = [s.name for s in shapes if s is not lg and _overlap(_rect(lg), _rect(s))]
        if inside:
            problems.append(f"diapositiva {n}: {inside} invade el área de respeto del logotipo")
        # contrast of every text run against the fill underneath
        fills = [(s, _fill(s)) for s in shapes]
        for k, s in enumerate(shapes):
            if not s.has_text_frame or not s.text_frame.text.strip():
                continue
            cx, cy = s.left + s.width // 2, s.top + s.height // 2
            under = [f for t, f in fills[:k + 1] if f and t.left <= cx <= t.left + t.width and t.top <= cy <= t.top + t.height]
            back = under[-1] if under else bg
            for p in s.text_frame.paragraphs:
                for r in p.runs:
                    if not r.text.strip():
                        continue
                    colour = str(r.font.color.rgb)
                    size, bold = r.font.size.pt, bool(r.font.bold)
                    ratio_c = brand.contrast(colour, back)
                    need = 3.0 if (size >= 18 or (bold and size >= 14)) else 4.5      # WCAG 2.1 AA, sizes in points
                    if ratio_c < contrast_min[0]:
                        contrast_min = (ratio_c, f"diapositiva {n}, «{r.text.strip()[:30]}» #{colour} sobre #{back}")
                    if ratio_c < need:
                        problems.append(f"diapositiva {n}: «{r.text.strip()[:30]}» #{colour} sobre #{back} = {ratio_c:.2f}:1 (mínimo {need})")
    check(not problems, f"{len(prs.slides)} diapositivas: lienzo claro, un logotipo correcto por diapositiva con su área de respeto "
          "libre, y contraste AA en todos los textos" + "".join("\n      " + p for p in problems))
    print(f"      contraste más bajo: {contrast_min[0]:.2f}:1 ({contrast_min[1]})")
    first, other = prs.slides[0], prs.slides[1]
    for label, slide, want in (("portada", first, "complex"), ("resto", other, "simple")):
        lg = next(s for s in slide.shapes if s.shape_type == 13 and s.name.startswith("Logotipo DNR"))
        visible, _ = brand.logo_ratio(want)
        print(f"      logotipo {label}: {lg.width * visible * px_per_emu:.0f} px en un lienzo de {CANVAS_PX} px · {Emu(int(lg.width * visible)).mm:.0f} mm")


# ---------------------------------------------------------------- 5. Word documents
def check_docx(path):
    rel = os.path.relpath(path, ROOT)
    z = zipfile.ZipFile(path)
    xml = {n: z.read(n).decode("utf-8") for n in z.namelist() if n.endswith(".xml") or n.endswith(".rels")}
    body = "".join(v for n, v in xml.items() if re.match(r"word/(document|styles|numbering|header\d*|footer\d*)\.xml", n))
    colours = {c.upper() for c in re.findall(r'w:(?:color|fill)="([0-9A-Fa-f]{6})"', body)}
    colours |= {c.upper() for c in re.findall(r'<w:color w:val="([0-9A-Fa-f]{6})"', body)}
    check(colours <= PALETTE, f"{rel}: {len(colours)} colores, todos de la paleta" + ("" if colours <= PALETTE else f" · ajenos: {sorted(colours - PALETTE)}"))
    fonts = set(re.findall(r'w:(?:ascii|hAnsi|cs|eastAsia)="([^"]+)"', body))
    check(fonts <= FONTS, f"{rel}: tipografías usadas {sorted(fonts)}")
    table = xml.get("word/fontTable.xml", "")
    faces = {f: set(re.findall(r"<w:(embed\w+)", m)) for f, m in re.findall(r'<w:font w:name="([^"]+)">(.*?)</w:font>', table, flags=re.S)}
    ok = faces.get(brand.FONT, set()) >= {"embedRegular", "embedBold", "embedItalic", "embedBoldItalic"} and "embedRegular" in faces.get(brand.MONO, set())
    odttf = [n for n in z.namelist() if n.endswith(".odttf")]
    check(ok and len(odttf) >= 7 and "w:embedTrueTypeFonts" in xml.get("word/settings.xml", ""),
          f"{rel}: Inter (4 estilos) y JetBrains Mono incrustadas ({len(odttf)} ficheros de fuente)")
    check(re.search(r'<w:background w:color="%s"' % brand.CANVAS, xml["word/document.xml"]) is not None, f"{rel}: color de página #{brand.CANVAS}")
    # logos: every picture whose bytes are a brand logo file
    media = {n: hashlib.sha256(z.read(n)).hexdigest() for n in z.namelist() if n.startswith("word/media/")}
    by_hash = {sha(brand.logo_asset(k)): k for k in brand.LOGOS}
    found, problems = [], []
    for part in [n for n in xml if re.match(r"word/(document|header\d*)\.xml", n)]:
        rels = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"', xml.get(f"word/_rels/{os.path.basename(part)}.rels", "")))
        rels.update({k: v for v, k in re.findall(r'Target="([^"]+)"[^>]*Id="([^"]+)"', xml.get(f"word/_rels/{os.path.basename(part)}.rels", ""))})
        for cx, cy, rid in re.findall(r'<wp:extent cx="(\d+)" cy="(\d+)"/>.*?r:embed="([^"]+)"', xml[part], flags=re.S):
            target = "word/" + rels.get(rid, "").lstrip("/").replace("word/", "")
            kind = by_hash.get(media.get(target))
            if not kind:
                continue
            visible, ratio = brand.logo_ratio(kind)
            mm = Emu(int(int(cx) * visible)).mm
            found.append(f"{kind} {mm:.0f} mm en {os.path.basename(part)}")
            if abs(int(cy) / int(cx) - ratio) > 0.01:
                problems.append(f"logotipo {kind} deformado en {part}")
            if mm < brand.LOGOS[kind][2]:
                problems.append(f"logotipo {kind} de {mm:.0f} mm en {part}: bajo el mínimo de {brand.LOGOS[kind][2]} mm")
    check(found and not problems, f"{rel}: logotipos {found}, sin deformar y sobre el tamaño mínimo" + "".join("\n      " + p for p in problems))
    # text on fills: table headers (white on midnight) and boxes (body text on platinum)
    pairs = set()
    for cell in re.findall(r"<w:tc>.*?</w:tc>", xml["word/document.xml"], flags=re.S):
        fill = re.search(r'<w:shd [^>]*w:fill="([0-9A-Fa-f]{6})"', cell)
        if fill:
            pairs |= {(c.upper(), fill.group(1).upper()) for c in re.findall(r'<w:color w:val="([0-9A-Fa-f]{6})"', cell)}
    for para in re.findall(r"<w:p>.*?</w:p>|<w:p .*?</w:p>", xml["word/document.xml"], flags=re.S):
        fill = re.search(r'<w:pPr>.*?<w:shd [^>]*w:fill="([0-9A-Fa-f]{6})".*?</w:pPr>', para, flags=re.S)
        if fill and "<w:tc>" not in para:
            pairs |= {(c.upper(), fill.group(1).upper()) for c in re.findall(r'<w:color w:val="([0-9A-Fa-f]{6})"', para)}
    low = [(fg, bg, brand.contrast(fg, bg)) for fg, bg in pairs if brand.contrast(fg, bg) < 4.5]
    check(not low, f"{rel}: texto sobre rellenos con contraste AA ({len(pairs)} combinaciones)" + "".join(f"\n      #{a} sobre #{b}: {c:.2f}:1" for a, b, c in low))


def main():
    print(f"Manual de identidad DNR v2.0 · paleta de {len(PALETTE)} colores · {brand.FONT} y {brand.MONO}")
    check_brand_files()
    check_notebook()
    check_figures()
    check_deck()
    if DOCS:
        print("\n== Documentos Word")
    for d in DOCS:
        check_docx(d)
    print(f"\n{'TODO CONFORME' if not failures else str(len(failures)) + ' INCUMPLIMIENTOS'}")
    sys.exit(1 if failures else 0)


if __name__ == "__main__":
    main()
