#!/usr/bin/env python3
"""Deterministic, formatting-preserving edit engine for the CP lecture decks.

Driven by a JSON spec: { "<DeckBaseName>": [ <op>, ... ], ... }
Slides are 1-based in specs. Ops fail LOUD (raise) if a target is missing or
ambiguous, so nothing is corrupted silently.

Operations
----------
replace_substring : swap a substring inside every run that contains it (preserves
                    all run formatting). scope: slide N, or 0 = whole deck.
  {op:"replace_substring", slide:0, find:"BCR-ABL1", replace:"BCR::ABL1"}

replace_para      : replace the full text of the paragraph whose text contains
                    `match` (must be unique on the slide), keeping paragraph +
                    first-run formatting.
  {op:"replace_para", slide:12, match:"exact snippet of existing paragraph", new:"new text"}

append_para       : add a new paragraph to the shape that contains `in_shape`,
                    cloning the last paragraph's run formatting.
  {op:"append_para", slide:12, in_shape:"snippet identifying the target shape", new:"bullet text"}

clone_slide       : duplicate `from_slide`, insert it after `after_slide`, then run
                    replace_para ops (via `set`) on the clone to repopulate it.
  {op:"clone_slide", after_slide:12, from_slide:10, set:[{match:"...", new:"..."}, ...]}
"""
import copy, html, json, os, sys, glob
from pptx import Presentation
from pptx.util import Emu


def _clean(s):
    """Unescape stray HTML entities (&gt; &amp; …) so authored text never renders raw."""
    return html.unescape(s) if isinstance(s, str) else s


# ---------- helpers ----------
def _para_text(p):
    return "".join(r.text for r in p.runs)


def _iter_paras(slide):
    for sh in slide.shapes:
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                yield sh, p


def _set_para_text(p, new):
    """Replace a paragraph's text, keeping the first run's formatting; drop the rest."""
    runs = p.runs
    if not runs:
        r = p.add_run(); r.text = new; return
    runs[0].text = new
    for r in runs[1:]:
        r._r.getparent().remove(r._r)


def _clone_last_para(tf, new_text):
    """Append a paragraph to a text frame cloning the last paragraph's XML (formatting)."""
    paras = tf.paragraphs
    src = paras[-1]._p
    new_p = copy.deepcopy(src)
    src.addnext(new_p)
    # wipe text runs in the clone, keep first run's rPr, set new text
    from pptx.text.text import _Paragraph
    para = _Paragraph(new_p, paras[-1]._parent)
    if para.runs:
        para.runs[0].text = new_text
        for r in para.runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        para.add_run().text = new_text
    return para


# ---------- ops ----------
def op_replace_substring(prs, op):
    find, repl = op["find"], _clean(op["replace"])
    slide_no = op.get("slide", 0)
    slides = prs.slides if slide_no == 0 else [prs.slides[slide_no - 1]]
    hits = 0
    for sl in slides:
        for sh in sl.shapes:
            if not sh.has_text_frame:
                continue
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if find in r.text:
                        r.text = r.text.replace(find, repl); hits += 1
    if hits == 0:
        raise RuntimeError(f"replace_substring found no occurrence of {find!r} (slide {slide_no})")
    return hits


def _find_para(slide, match):
    matches = [(sh, p) for sh, p in _iter_paras(slide) if match in _para_text(p)]
    if len(matches) == 0:
        raise RuntimeError(f"replace_para: no paragraph contains {match!r}")
    if len(matches) > 1:
        raise RuntimeError(f"replace_para: {match!r} is ambiguous ({len(matches)} paragraphs)")
    return matches[0]


def op_replace_para(prs, op):
    sl = prs.slides[op["slide"] - 1]
    _, p = _find_para(sl, op["match"])
    _set_para_text(p, _clean(op["new"]))
    return 1


def op_append_para(prs, op):
    sl = prs.slides[op["slide"] - 1]
    target = None
    for sh in sl.shapes:
        if sh.has_text_frame and any(op["in_shape"] in _para_text(p) for p in sh.text_frame.paragraphs):
            target = sh; break
    if target is None:
        raise RuntimeError(f"append_para: no shape contains {op['in_shape']!r} on slide {op['slide']}")
    _clone_last_para(target.text_frame, _clean(op["new"]))
    return 1


def _duplicate_after(prs, from_idx, after_idx):
    src = prs.slides[from_idx]
    dest = prs.slides.add_slide(src.slide_layout)
    for shp in list(dest.shapes):
        shp._element.getparent().remove(shp._element)
    for shp in src.shapes:
        dest.shapes._spTree.append(copy.deepcopy(shp._element))
    sldIdLst = prs.slides._sldIdLst
    ids = list(sldIdLst)
    sldIdLst.remove(ids[-1])
    sldIdLst.insert(after_idx + 1, ids[-1])
    return dest


def op_clone_slide(prs, op):
    dest = _duplicate_after(prs, op["from_slide"] - 1, op["after_slide"] - 1)
    for s in op.get("set", []):
        matches = [p for sh, p in _iter_paras(dest) if s["match"] in _para_text(p)]
        if len(matches) != 1:
            raise RuntimeError(f"clone_slide set: {s['match']!r} matched {len(matches)} paragraphs on cloned slide")
        _set_para_text(matches[0], _clean(s["new"]))
    return 1


OPS = {"replace_substring": op_replace_substring, "replace_para": op_replace_para,
       "append_para": op_append_para, "clone_slide": op_clone_slide}


def apply_spec(deck_path, ops, save=True):
    prs = Presentation(deck_path)
    # Order matters within a deck so ops don't invalidate each other's anchors:
    #  1. append_para  (uses existing paragraphs as anchors; adds new ones)
    #  2. replace_para (rewrites existing paragraphs)
    #  3. replace_substring (token swaps)
    #  4. clone_slide, last-to-first by after_slide so indices don't shift
    order = {"append_para": 0, "replace_para": 1, "replace_substring": 2, "clone_slide": 3}
    seq = sorted(ops, key=lambda o: (order.get(o["op"], 1),
                                     -o.get("after_slide", 0) if o["op"] == "clone_slide" else 0))
    n = 0
    for o in seq:
        n += OPS[o["op"]](prs, o)
    if save:
        prs.save(deck_path)
    return n, len(prs.slides)


def dry_run(deck_path, ops):
    """Apply in-sequence to an in-memory copy; return list of (op_index, error) without saving."""
    import io
    prs = Presentation(deck_path)
    order = {"append_para": 0, "replace_para": 1, "replace_substring": 2, "clone_slide": 3}
    indexed = list(enumerate(ops))
    seq = sorted(indexed, key=lambda io2: (order.get(io2[1]["op"], 1),
                                           -io2[1].get("after_slide", 0) if io2[1]["op"] == "clone_slide" else 0))
    errs = []
    for idx, o in seq:
        try:
            OPS[o["op"]](prs, o)
        except Exception as e:
            errs.append((idx, str(e)))
    return errs


if __name__ == "__main__":
    spec = json.load(open(sys.argv[1]))
    decks_dir = sys.argv[2] if len(sys.argv) > 2 else "decks"
    for base, ops in spec.items():
        path = os.path.join(decks_dir, base + ".pptx")
        if not os.path.exists(path):
            print(f"SKIP (missing): {base}"); continue
        try:
            n, total = apply_spec(path, ops)
            print(f"OK   {base:52} {len(ops):2} ops -> {n} edits, {total} slides")
        except Exception as e:
            print(f"FAIL {base:52} {e}")
            raise
