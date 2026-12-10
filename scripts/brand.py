"""DNR brand tokens, shared by the slide deck and the brand checks.

Source of truth: the DNR brand identity manual, v2.0, light mode (colours, typography, logo rules).
The notebook cannot import this file (it must run on its own), so its style cell repeats the same values;
scripts/check_brand.py verifies that both agree.

The logo files in assets/brand/ are used as they are. The versions that carry their clear space are derived
from them into .cache/brand/ the first time they are needed, or by running this file:

    python scripts/brand.py
"""
import json
import os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BRAND_DIR = os.path.join(ROOT, "assets", "brand")      # the logo files, never edited
ASSET_DIR = os.path.join(ROOT, ".cache", "brand")      # derived files (not versioned)
FONT_DIR = os.path.join(ROOT, "assets", "fonts")       # optional local copy of the font files (not versioned)

# ---------------------------------------------------------------- colours (manual §3, light mode)
COPPER = "B95319"         # Naranja Cobre Tecnológico: accent, the N, main series
MIDNIGHT = "162B43"       # Azul Medianoche Corporativo: structure, headings
TITANIUM = "4A525D"       # Gris Titanio: flat equivalent of the brushed steel
ANTHRACITE = "2C3E50"     # Antracita Puro: body text
SLATE = "64748B"          # Gris Slate: secondary text, axes
CANVAS = "FAFAFA"         # Blanco Nieve: background
# colours of the brand's own data theme and of the manual's tables
PLATINUM = "E2E8F0"       # secondary background, borders, grid lines
ALUMINIUM = "94A3B8"      # neutral / context series
COPPER_DARK = "8C4516"    # maximum of the copper scale
COPPER_LIGHT = "E29A5C"   # minimum of the copper scale
WHITE = "FFFFFF"          # text on copper or midnight fills only (manual §9)

PALETTE = {"COPPER": COPPER, "MIDNIGHT": MIDNIGHT, "TITANIUM": TITANIUM, "ANTHRACITE": ANTHRACITE, "SLATE": SLATE,
           "CANVAS": CANVAS, "PLATINUM": PLATINUM, "ALUMINIUM": ALUMINIUM, "COPPER_DARK": COPPER_DARK,
           "COPPER_LIGHT": COPPER_LIGHT, "WHITE": WHITE}

# ---------------------------------------------------------------- typography (manual §7)
FONT = "Inter"                    # prose and UI; headings in Bold, colour MIDNIGHT; body Regular, colour ANTHRACITE
MONO = "JetBrains Mono"           # code
FONT_FILES = {
    ("Inter", False, False): os.path.join(FONT_DIR, "Inter", "Inter-Regular.ttf"),
    ("Inter", True, False): os.path.join(FONT_DIR, "Inter", "Inter-Bold.ttf"),
    ("Inter", False, True): os.path.join(FONT_DIR, "Inter", "Inter-Italic.ttf"),
    ("Inter", True, True): os.path.join(FONT_DIR, "Inter", "Inter-BoldItalic.ttf"),
    ("JetBrains Mono", False, False): os.path.join(FONT_DIR, "JetBrainsMono", "JetBrainsMono-Regular.ttf"),
    ("JetBrains Mono", True, False): os.path.join(FONT_DIR, "JetBrainsMono", "JetBrainsMono-Bold.ttf"),
    ("JetBrains Mono", False, True): os.path.join(FONT_DIR, "JetBrainsMono", "JetBrainsMono-Italic.ttf"),
}
LINE_HEIGHT = 1.21                # Inter: (ascender − descender) / em


def font_file(family, bold=False, italic=False):
    """Path of a brand font file: the local copy in assets/fonts/ if present, otherwise the font installed in the
    system. Returns None when the font is not available (the fonts are not distributed with the repository)."""
    path = FONT_FILES.get((family, bold, italic))
    if path and os.path.exists(path):
        return path
    try:
        from matplotlib import font_manager
        props = font_manager.FontProperties(family=family, weight="bold" if bold else "normal",
                                            style="italic" if italic else "normal")
        return font_manager.findfont(props, fallback_to_default=False)
    except Exception:
        return None

# ---------------------------------------------------------------- logo (manual §2 and §11)
# Only the light-background finish of the logo is used: every surface that carries it is light (FAFAFA to E2E8F0).
LOGOS = {
    # name: (source file, minimum width on screen in px, minimum printed width in mm)
    "simple": ("dnr-logo.png", 64, 20),             # working version: documents, headers, small and medium sizes
    "complex": ("dnr-logo-complex.png", 300, 60),   # institutional version: covers and large formats only
}
ALPHA_INK = 40                    # alpha above which a pixel belongs to the drawing


def hx(colour):
    return "#" + colour


def luminance(colour):
    rgb = [int(colour.lstrip("#")[i:i + 2], 16) / 255 for i in (0, 2, 4)]
    lin = [c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4 for c in rgb]
    return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2]


def contrast(a, b):
    """WCAG 2.1 contrast ratio between two colours."""
    la, lb = sorted((luminance(a), luminance(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


def logo_geometry(name):
    """Drawing box of a logo file and its clear space X (diameter of the largest node of the N), in source pixels."""
    import numpy as np
    from PIL import Image
    arr = np.asarray(Image.open(os.path.join(BRAND_DIR, LOGOS[name][0])).convert("RGBA")).astype(int)
    ys, xs = np.where(arr[..., 3] > ALPHA_INK)
    x0, x1, y0, y1 = xs.min(), xs.max(), ys.min(), ys.max()
    copper = (arr[..., 3] > 200) & (arr[..., 0] - arr[..., 2] > 60) & (arr[..., 0] > arr[..., 1])
    node = 0
    for row in copper[y0:y0 + 260]:                     # the largest node is the top-right one: widest copper run
        cols = np.where(row)[0]
        if len(cols):
            runs = np.split(cols, np.where(np.diff(cols) > 1)[0] + 1)
            node = max(node, max(len(r) for r in runs))
    return {"box": (int(x0), int(y0), int(x1) + 1, int(y1) + 1), "clear": int(node)}


def logo_asset(name):
    """Path of the logo cropped to its drawing plus the clear space X on the four sides (transparent, never recoloured
    or stretched). Whatever stays outside this file's rectangle respects the clear space of the manual."""
    path = os.path.join(ASSET_DIR, f"{LOGOS[name][0][:-4]}-clear-space.png")
    if not os.path.exists(path):
        build_assets(verbose=False)
    return path


def logo_meta():
    """Geometry of the derived logo files, as written when they were generated (derives them on first use)."""
    for name in LOGOS:
        logo_asset(name)
    return json.load(open(os.path.join(ASSET_DIR, "logos.json"), encoding="utf-8"))


def logo_ratio(name):
    """(visible logo width / file width, file height / file width) of logo_asset(name)."""
    meta = logo_meta()[name]
    return meta["logo_width"] / meta["width"], meta["height"] / meta["width"]


def build_assets(width=1600, verbose=True):
    from PIL import Image
    os.makedirs(ASSET_DIR, exist_ok=True)
    meta = {}
    for name, (fname, min_px, min_mm) in LOGOS.items():
        g = logo_geometry(name)
        x0, y0, x1, y1 = g["box"]
        c = g["clear"]
        src = Image.open(os.path.join(BRAND_DIR, fname)).convert("RGBA")
        canvas = Image.new("RGBA", (x1 - x0 + 2 * c, y1 - y0 + 2 * c), (0, 0, 0, 0))
        canvas.paste(src.crop((x0, y0, x1, y1)), (c, c))
        height = round(width * canvas.height / canvas.width)
        target = os.path.join(ASSET_DIR, f"{fname[:-4]}-clear-space.png")
        canvas.resize((width, height), Image.LANCZOS).save(target, optimize=True)
        meta[name] = {"source": fname, "box": g["box"], "clear_space_px": c, "width": width, "height": height,
                      "logo_width": round(width * (x1 - x0) / canvas.width), "min_px": min_px, "min_mm": min_mm}
        if verbose:
            print(f"{name}: dibujo {x1 - x0}×{y1 - y0} px, área de respeto {c} px → {os.path.relpath(target, ROOT)} "
                  f"({width}×{height})")
    json.dump(meta, open(os.path.join(ASSET_DIR, "logos.json"), "w", encoding="utf-8"), indent=2)
    # the same tokens as JSON, for tools that are not written in Python
    tokens = {"palette": PALETTE, "font": FONT, "mono": MONO, "line_height": LINE_HEIGHT,
              "fonts": {f"{family}|{'bold' if bold else ''}{'italic' if italic else ''}": os.path.relpath(path, ROOT)
                        for (family, bold, italic), path in FONT_FILES.items()},
              "logos": {name: dict(meta[name], file=os.path.relpath(
                  os.path.join(ASSET_DIR, f"{meta[name]['source'][:-4]}-clear-space.png"), ROOT)) for name in meta}}
    json.dump(tokens, open(os.path.join(ASSET_DIR, "brand.json"), "w", encoding="utf-8"), indent=2, ensure_ascii=False)


if __name__ == "__main__":
    build_assets()
