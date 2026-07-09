#!/usr/bin/env python3
"""Insert figure slides (licensed photos + original diagrams) into a deck, cloning
its own content template so figures match the design. Reusable across all decks."""
import copy, sys, json, html as _html
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from PIL import Image
sys.path.insert(0, "scripts")
from build_deck import auto_config, _capture, _clone_captured, _shape, _set_text

NAVY = "0E3A5F"; BODY = "33444F"; MUTED = "9AA8B4"; PANEL = "FBEAEC"


def _texts(sl):
    return " ".join(sh.text_frame.text for sh in sl.shapes if sh.has_text_frame)


def find_anchor(prs, keyword, fallback):
    kw = keyword.lower()
    for i, sl in enumerate(prs.slides):
        if kw in _texts(sl).lower():
            return i
    return fallback


def _blank_figure(prs, Ctpl, after_idx, prefix, eyebrow, title):
    s = _clone_captured(prs, Ctpl, after_idx=after_idx)
    _set_text(s, 'Text 0', f"{prefix}   ·   {eyebrow}")
    _set_text(s, 'Text 1', title)
    for nm in ['Shape 2', 'Text 3', 'Text 4', 'Shape 5', 'Text 6', 'Text 7']:
        try:
            sh = _shape(s, nm); sh._element.getparent().remove(sh._element)
        except Exception:
            pass
    return s


def _caption(s, caption, credit):
    tb = s.shapes.add_textbox(Inches(0.7), Inches(6.5), Inches(11.9), Inches(0.75))
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = caption; r.font.size = Pt(12.5); r.font.color.rgb = RGBColor.from_string(BODY)
    p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.CENTER
    r2 = p2.add_run(); r2.text = credit; r2.font.size = Pt(9); r2.font.color.rgb = RGBColor.from_string(MUTED)


def add_photo(prs, Ctpl, after_idx, prefix, eyebrow, title, img, caption, credit):
    s = _blank_figure(prs, Ctpl, after_idx, prefix, eyebrow, title)
    iw, ih = Image.open(img).size
    ar = iw / ih
    H = Inches(4.55); W = Emu(int(H * ar))
    if W > Inches(11.4):
        W = Inches(11.4); H = Emu(int(W / ar))
    left = int((prs.slide_width - W) / 2); top = Inches(1.7)
    s.shapes.add_picture(img, left, top, width=W, height=H)
    _caption(s, caption, credit)
    return s


def box(s, l, t, w, h, text, fill, fg="FFFFFF", size=11, bold=True):
    sp = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, l, t, w, h)
    sp.fill.solid(); sp.fill.fore_color.rgb = RGBColor.from_string(fill); sp.line.fill.background()
    sp.adjustments[0] = 0.08
    tf = sp.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_top = Pt(2); tf.margin_bottom = Pt(2)
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = _html.unescape(text or ""); r.font.size = Pt(size); r.font.bold = bold
    r.font.color.rgb = RGBColor.from_string(fg)
    return sp


def _cols(columns):
    """Accept columns as list of (header, items) tuples OR list of {header, items} dicts."""
    out = []
    for c in columns:
        if isinstance(c, dict):
            out.append((c.get("header", ""), c.get("items", [])))
        else:
            out.append((c[0], c[1]))
    return out

def add_columns_diagram(prs, Ctpl, after_idx, prefix, color, eyebrow, title, top_box, columns,
                        caption="Original schematic · Makassed CP Curriculum"):
    """top_box: str ('' = none; long strings render as a full-width bar). columns: (header,items) or {header,items}."""
    s = _blank_figure(prs, Ctpl, after_idx, prefix, eyebrow, title)
    cols = _cols(columns)
    tb_txt = (top_box or "").strip()
    if tb_txt:
        if len(tb_txt) > 26:  # long root → full-width navy bar
            box(s, Inches(0.55), Inches(1.62), Inches(12.23), Inches(0.5), tb_txt, NAVY, size=11)
        else:
            box(s, Inches(5.15), Inches(1.62), Inches(3.0), Inches(0.5), tb_txt, NAVY, size=14)
        ctop = int(Inches(2.42))
    else:
        ctop = int(Inches(1.72))
    n = len(cols)
    x0 = int(Inches(0.55)); total = int(Inches(12.23)); gap = int(Inches(0.18))
    colw = int((total - (n - 1) * gap) / n)
    hh = int(Inches(0.5))
    avail = int(Inches(6.82)) - ctop - hh - int(Inches(0.1))   # bottom ~6.82" leaves room for caption
    maxit = max((len(items) for _, items in cols), default=1)
    ihg = int(Inches(0.1))
    ih = min(int(Inches(0.68)), int((avail - (maxit - 1) * ihg) / max(maxit, 1)))
    isz = 10 if n >= 4 else (10.5 if n == 3 else 11)
    hsz = 11.5 if n >= 4 else 12.5
    for ci, (hdr, items) in enumerate(cols):
        x = x0 + ci * (colw + gap)
        box(s, Emu(x), Emu(ctop), Emu(colw), Emu(hh), hdr, color, size=hsz)
        y = ctop + hh + ihg
        for it in items:
            box(s, Emu(x), Emu(y), Emu(colw), Emu(ih), it, PANEL, fg=BODY, size=isz, bold=False)
            y += ih + ihg
    tb = s.shapes.add_textbox(Inches(0.7), Inches(6.98), Inches(11.9), Inches(0.35))
    p = tb.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = caption; r.font.size = Pt(9); r.font.color.rgb = RGBColor.from_string(MUTED)
    return s
