"""Looks a quoted figure up in the outputs of the executed notebook.

Texts are written in Spanish format (0,824 · 14.587 · 66,8 %) and the notebook prints numbers in code format
(0.8243 · 14,587 · 66.8%), so each quoted figure is expanded into the spellings it can take in an output, including
the unrounded value it may have been rounded from. Used by check_deck.py.
"""
import re

import nbformat


def cell_text(c):
    out = []
    for o in c.get("outputs", []):
        if o.output_type == "stream":
            out.append(o.text)
        elif o.output_type in ("execute_result", "display_data"):
            d = o.get("data", {})
            if "text/html" in d:
                out.append(re.sub(r"<.*?>", " ", d["text/html"]))
            if "text/markdown" in d:
                out.append(d["text/markdown"])
            out.append(d.get("text/plain", ""))
    return "\n".join(out)

def all_outputs_text(path):
    """Text of every code-cell output of an executed notebook (also used by check_deck.py)."""
    return "\n".join(cell_text(c) for c in nbformat.read(path, 4).cells if c.cell_type == "code")

def variants(tok):
    """Spanish-formatted number -> candidate spellings in code outputs."""
    t = tok.replace("−", "-").replace(" ", "").replace(" ", "")
    is_pct = t.endswith("%")
    t = t.rstrip("%")
    sign = ""
    if t[0] in "+-":
        sign, t = t[0], t[1:]
    if re.fullmatch(r"\d{1,3}(\.\d{3})+", t):                 # 14.587 -> thousands
        plain = t.replace(".", "")
        return {f"{int(plain):,}", plain}
    if "," in t:
        num = t.replace(".", "").replace(",", ".")            # 0,824 -> 0.824
    else:
        num = t
    v = {num}
    if not is_pct and re.fullmatch(r"\d+", num):
        v.add(num + ".0")                                     # medians are printed as 169.0
    if is_pct:
        v |= {num + "%", num + " %"}
        if "." not in num:
            v |= {num + ".0%"}
    return {x for x in v}

def found(tok, hay):
    is_pct = tok.replace(" ", "").replace(" ", "").endswith("%")
    for v in variants(tok):
        if is_pct and not v.endswith("%"):
            continue
        pat = r"(?<![\d.,])" + re.escape(v)
        if not v.endswith("%"):
            pat += r"\d{0,2}(?![\d])" if "." in v else r"(?![\d.,]\d)"
        if re.search(pat, hay):
            return True
    if not is_pct and "," in tok:
        # rounded display: 0,824 may come from 0.8243 (accept truncated 4-decimal values that round to it)
        num = tok.replace("−", "-").replace(" ", "").lstrip("+-").replace(".", "").replace(",", ".")
        d = len(num.split(".")[1])
        for m in re.finditer(r"(?<![\d.])\d+\.\d{%d,}" % (d + 1), hay):
            if f"{float(m.group(0)):.{d}f}" == num:
                return True
    if is_pct:
        num = tok.replace("−", "-").replace(" ", "").replace(" ", "").rstrip("%").lstrip("+-").replace(",", ".")
        d = len(num.split(".")[1]) if "." in num else 0
        for m in re.finditer(r"(?<![\d.])(\d+\.\d+)%", hay):
            if f"{float(m.group(1)):.{d}f}" == num:
                return True
        for m in re.finditer(r"(?<![\d.])0\.\d{3,}", hay):       # fraction printed as 0.3686
            if f"{float(m.group(0)) * 100:.{d}f}" == num:
                return True
    return False

NUM = re.compile(r"[+−-]?\d[\d.]*(?:,\d+)?(?:\s?%)?")
