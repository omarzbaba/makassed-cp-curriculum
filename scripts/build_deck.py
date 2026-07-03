#!/usr/bin/env python3
"""Assemble enriched slides (deep content + comprehensive Q&A) onto a deck by cloning
its own template slides, so new slides match the design exactly.

Config per deck describes which slide indices are the templates and the shape names
that carry each role. Content JSON (authored + fact-checked) supplies the text.
"""
import copy, html, json, sys
from pptx import Presentation
from pptx.dml.color import RGBColor

def _clean(s): return html.unescape(s) if isinstance(s, str) else s

def _shape(slide, name):
    for sh in slide.shapes:
        if sh.name == name:
            return sh
    raise RuntimeError(f"shape {name!r} not found on slide")

def _set_text(slide, name, text):
    p = _shape(slide, name).text_frame.paragraphs[0]
    if not p.runs:
        p.add_run()
    p.runs[0].text = _clean(text)
    for r in p.runs[1:]:
        r._r.getparent().remove(r._r)

def _set_bullets(slide, name, bullets, uniform=False):
    """Rebuild a shape's paragraphs from `bullets`. Default preserves the template's
    per-position formatting (paragraph[0] for the first/lead bullet, paragraph[1] for
    the rest). uniform=True uses paragraph[0] for ALL bullets — used for answer options
    so a highlighted template option doesn't leak its style onto the others."""
    tf = _shape(slide, name).text_frame
    txBody = tf._txBody
    paras = tf.paragraphs
    tmpl_first = copy.deepcopy(paras[0]._p)
    tmpl_rest = tmpl_first if uniform else (copy.deepcopy(paras[1]._p) if len(paras) > 1 else copy.deepcopy(paras[0]._p))
    for p in list(txBody.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}p')):
        txBody.remove(p)
    from pptx.text.text import _Paragraph
    for i, b in enumerate(bullets):
        newp = copy.deepcopy(tmpl_first if i == 0 else tmpl_rest)
        txBody.append(newp)
        para = _Paragraph(newp, tf)
        if not para.runs:
            para.add_run()
        para.runs[0].text = _clean(b)
        for r in para.runs[1:]:
            r._r.getparent().remove(r._r)

def _set_options(slide, name, options, neutral_hex):
    """Rebuild an options shape uniformly and force every option to neutral styling
    (so a highlighted template option can't bleed onto the rest)."""
    _set_bullets(slide, name, options, uniform=True)
    for p in _shape(slide, name).text_frame.paragraphs:
        for r in p.runs:
            r.font.bold = False
            r.font.color.rgb = RGBColor.from_string(neutral_hex)

def _highlight_option(slide, name, idx, hexcolor):
    """Bold + color the idx-th paragraph (0=A) of an options shape."""
    paras = _shape(slide, name).text_frame.paragraphs
    if idx < 0 or idx >= len(paras):
        return
    for r in paras[idx].runs:
        r.font.bold = True
        r.font.color.rgb = RGBColor.from_string(hexcolor)

def _capture(prs, idx):
    """Snapshot a template slide's layout + shape XML before any mutation."""
    sl = prs.slides[idx]
    return (sl.slide_layout, [copy.deepcopy(sh._element) for sh in sl.shapes])

def _clone_captured(prs, tpl, after_idx):
    layout, shape_els = tpl
    dest = prs.slides.add_slide(layout)
    for shp in list(dest.shapes):
        shp._element.getparent().remove(shp._element)
    for el in shape_els:
        dest.shapes._spTree.append(copy.deepcopy(el))
    lst = prs.slides._sldIdLst
    node = list(lst)[-1]
    lst.remove(node)
    lst.insert(after_idx + 1, node)
    return dest

def _remove(prs, idx):
    lst = prs.slides._sldIdLst
    sldId = list(lst)[idx]
    rId = sldId.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
    prs.part.drop_rel(rId)   # drop the rel too, else the orphaned part collides on save
    lst.remove(sldId)

def _has(sl, s):
    return any(sh.has_text_frame and s in sh.text_frame.text for sh in sl.shapes)

def _write_q(slide, cfg, hdr, qa):
    _set_text(slide, cfg['q_header'], hdr)
    _set_text(slide, cfg['q_stem'], qa['stem'])
    _set_options(slide, cfg['q_options'], qa['options'], cfg['body'])

def _write_a(slide, cfg, hdr, qa, color):
    _set_text(slide, cfg['a_header'], hdr)
    _set_text(slide, cfg['a_stem'], qa['stem'])
    _set_options(slide, cfg['a_options'], qa['options'], cfg['body'])
    _highlight_option(slide, cfg['a_options'], ord(qa['answer_letter']) - 65, color)
    _set_text(slide, cfg['a_answer'], f"ANSWER  {qa['answer_short']}")
    _set_text(slide, cfg['a_expl'], qa['explanation'])

def build(deck_path, out_path, content, cfg):
    """ADD-ONLY assembly (no slide removal — removal churns pptx part names and corrupts
    the package). Deeper content is inserted; existing board pairs are REWRITTEN in place;
    extra Q&A pairs are appended after the last board slide."""
    prs = Presentation(deck_path)
    PREFIX, COLOR = cfg['prefix'], cfg['color']
    Qtpl = _capture(prs, cfg['q_tpl'] - 1)
    Atpl = _capture(prs, cfg['a_tpl'] - 1)

    # 1. add deeper content slides after their target (add-only; high→low keeps positions valid)
    Ctpl = _capture(prs, cfg['content_tpl'] - 1)
    for ns in sorted(content.get('new_slides', []), key=lambda x: x['after_slide'], reverse=True):
        s = _clone_captured(prs, Ctpl, after_idx=ns['after_slide'] - 1)
        eyebrow = ns['section_eyebrow']
        if '·' in eyebrow:            # agents sometimes include the full prefix — keep only the trailing tag
            eyebrow = eyebrow.split('·')[-1]
        _set_text(s, cfg['c_eyebrow'], f"{PREFIX}   ·   {_clean(eyebrow).strip().upper()}")
        _set_text(s, cfg['c_title'], ns['title'])
        _set_text(s, cfg['c_left_label'], ns['left_label'].upper())
        _set_bullets(s, cfg['c_left_bul'], ns['left_bullets'])
        _set_text(s, cfg['c_right_label'], ns['right_label'].upper())
        _set_bullets(s, cfg['c_right_bul'], ns['right_bullets'])

    # 2. locate existing board Q/A pairs (Q = "Board-Style Review" without ANSWER; A = with ANSWER)
    slides = list(prs.slides)
    q_idx = [i for i, sl in enumerate(slides) if _has(sl, 'Board-Style Review') and not _has(sl, 'ANSWER')]
    a_idx = [i for i, sl in enumerate(slides) if _has(sl, 'Board-Style Review') and _has(sl, 'ANSWER')]
    pairs = list(zip(q_idx, a_idx))
    qa = content.get('qa', [])

    # 3a. rewrite existing pairs in place (no add/remove) for the first len(pairs) questions
    for k, (qi, ai) in enumerate(pairs):
        if k >= len(qa):
            break
        hdr = f"{PREFIX}   ·   BOARD REVIEW  ·  Q{k+1}"
        _write_q(prs.slides[qi], cfg, hdr, qa[k])
        _write_a(prs.slides[ai], cfg, hdr, qa[k], COLOR)

    # 3b. append the remaining Q&A pairs after the last existing board slide (add-only)
    pos = (max(a_idx) if a_idx else len(slides) - 1)
    for k in range(len(pairs), len(qa)):
        hdr = f"{PREFIX}   ·   BOARD REVIEW  ·  Q{k+1}"
        qs = _clone_captured(prs, Qtpl, after_idx=pos); pos += 1
        _write_q(qs, cfg, hdr, qa[k])
        anss = _clone_captured(prs, Atpl, after_idx=pos); pos += 1
        _write_a(anss, cfg, hdr, qa[k], COLOR)

    prs.save(out_path)
    return len(list(prs.slides))

# Shape roles are identical across every deck (shared generator); only template
# positions, the eyebrow prefix, and the block color vary — all auto-detected.
ROLES = {
    'body': '33444F',
    'c_eyebrow': 'Text 0', 'c_title': 'Text 1',
    'c_left_label': 'Text 3', 'c_left_bul': 'Text 4', 'c_right_label': 'Text 6', 'c_right_bul': 'Text 7',
    'q_header': 'Text 0', 'q_stem': 'Text 2', 'q_options': 'Text 3',
    'a_header': 'Text 0', 'a_stem': 'Text 2', 'a_options': 'Text 3', 'a_answer': 'Text 5', 'a_expl': 'Text 6',
}
CONTENT_SIG = {'Text 0', 'Text 1', 'Shape 2', 'Text 3', 'Text 4', 'Shape 5', 'Text 6', 'Text 7', 'Text 8', 'Text 9'}
BLOCK_COLOR = {
    'HEMATOLOGY & COAGULATION': 'C62133', 'TRANSFUSION MEDICINE': 'AD1457', 'CLINICAL CHEMISTRY': '1565C0',
    'MICROBIOLOGY': '2E7D32', 'IMMUNOLOGY & SEROLOGY': '6A1B9A', 'MOLECULAR & CYTOGENETICS': '00838F',
    'LABORATORY MANAGEMENT & QUALITY': '455A64',
}

def auto_config(deck_path):
    prs = Presentation(deck_path)
    content = q = a = None; prefix = None
    for i, sl in enumerate(prs.slides):
        names = set(sh.name for sh in sl.shapes)
        txt = " ".join(sh.text_frame.text for sh in sl.shapes if sh.has_text_frame)
        if content is None and names == CONTENT_SIG and 'Board-Style Review' not in txt:
            content = i + 1
            t0 = next(sh.text_frame.text for sh in sl.shapes if sh.name == 'Text 0')
            prefix = t0.split('·')[0].strip() if '·' in t0 else t0.strip()
        if q is None and 'Board-Style Review' in txt and 'ANSWER' not in txt:
            q = i + 1
        if a is None and 'Board-Style Review' in txt and 'ANSWER' in txt:
            a = i + 1
    if not (content and q and a and prefix):
        raise RuntimeError(f"auto_config failed: content={content} q={q} a={a} prefix={prefix!r}")
    cfg = dict(ROLES)
    cfg.update(prefix=prefix, color=BLOCK_COLOR.get(prefix.upper(), '455A64'),
               content_tpl=content, q_tpl=q, a_tpl=a)
    return cfg

if __name__ == '__main__':
    content = json.load(open(sys.argv[1]))
    deck = sys.argv[2]; out = sys.argv[3]
    cfg = auto_config(deck)
    total = build(deck, out, content, cfg)
    print(f"built {cfg['prefix']} (content@{cfg['content_tpl']} q@{cfg['q_tpl']} a@{cfg['a_tpl']}) -> {total} slides")
