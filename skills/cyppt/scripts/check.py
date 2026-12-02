"""Static pre-flight for a built deck. Cheap screen before rendering; the render is the final word.

    python check.py out.pptx [--forbid "2025,旧部门名"] [--fonts "微软雅黑,Arial"] [--require-notes 3-20]

Reports, per slide and shape:
  OFF      shape extends past the slide edge
  OVERFLOW estimated text height exceeds its box (estimate: CJK char = 1 em, latin = 0.55 em)
  ORPHAN   last line of a paragraph likely holds a single CJK character (单字孤行)
  FORBID   leftover text from the reference deck / old year / old names
  FONT     a typeface outside the allowed list
  NOTES    content slide without speaker notes
Estimates are deliberately rough: treat OVERFLOW/ORPHAN as "look closely at this shape in the render".
Exit code 1 when anything is reported.
"""
import argparse
import math
import sys
import unicodedata

from pptx import Presentation
from pptx.oxml.ns import qn

EMU = 914400


def char_em(ch):
    if ch.isspace():
        return 0.3
    if unicodedata.east_asian_width(ch) in ("W", "F"):
        return 1.0
    if ch.isupper() or ch.isdigit():
        return 0.62
    return 0.52


def walk(shapes):
    for sh in shapes:
        if sh.shape_type == 6:
            yield from walk(sh.shapes)
        else:
            yield sh


def para_metrics(p, default_size):
    size = None
    em = 0.0
    for r in p.runs:
        s = r.font.size.pt if r.font.size else (size or default_size)
        size = size or s
        em += sum(char_em(c) * s for c in r.text)
    size = size or default_size
    ls = 1.0
    sp = p._p.find(qn("a:pPr") + "/" + qn("a:lnSpc") + "/" + qn("a:spcPct"))
    if sp is not None:
        ls = int(sp.get("val")) / 100000
    spc = 0.0
    for tag in ("a:spcBef", "a:spcAft"):
        e = p._p.find(qn("a:pPr") + "/" + qn(tag) + "/" + qn("a:spcPts"))
        if e is not None:
            spc += int(e.get("val")) / 100
    indent = 0.0
    pPr = p._p.find(qn("a:pPr"))
    if pPr is not None and pPr.get("marL"):
        indent = int(pPr.get("marL")) / EMU * 72
    return em, size, ls, spc, indent


def check_text(sh, W):
    issues = []
    tf = sh.text_frame
    bp = tf._txBody.find(qn("a:bodyPr"))
    if bp is not None and (bp.find(qn("a:normAutofit")) is not None or bp.find(qn("a:spAutoFit")) is not None):
        return issues
    if bp is not None and bp.get("wrap") == "none":
        return issues
    ins = [int(bp.get(k, d)) / EMU * 72 if bp is not None else d / EMU * 72
           for k, d in (("lIns", 91440), ("rIns", 91440), ("tIns", 45720), ("bIns", 45720))]
    avail_w = sh.width / EMU * 72 - ins[0] - ins[1]
    avail_h = sh.height / EMU * 72 - ins[2] - ins[3]
    if avail_w <= 0:
        return issues
    total = 0.0
    for p in tf.paragraphs:
        em, size, ls, spc, indent = para_metrics(p, 18)
        w = max(1.0, avail_w - indent)
        lines = max(1, math.ceil(em / w - 1e-6)) if em else 1
        total += lines * size * 1.2 * ls + spc
        if lines > 1 and em:
            rest = em - (lines - 1) * w
            last = p.text.strip()[-2:]
            if rest < size * 1.5 and all(unicodedata.east_asian_width(c) in ("W", "F") for c in last):
                issues.append(("ORPHAN", f"last line ≈{rest / size:.1f} chars: …{p.text.strip()[-6:]}"))
    if total > avail_h * 1.15 + 2:
        issues.append(("OVERFLOW", f"text ≈{total:.0f}pt tall in {avail_h:.0f}pt box: {tf.text.strip()[:24]}"))
    return issues


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--forbid", default="")
    ap.add_argument("--fonts", default="")
    ap.add_argument("--require-notes", default="", help="slide range like 3-20 that must carry notes")
    a = ap.parse_args()
    prs = Presentation(a.pptx)
    W, H = prs.slide_width, prs.slide_height
    forbid = [x for x in a.forbid.split(",") if x]
    fonts = {x for x in a.fonts.split(",") if x}
    need_notes = set()
    if a.require_notes:
        lo, hi = (int(v) for v in a.require_notes.split("-"))
        need_notes = set(range(lo, hi + 1))
    out = []
    for i, s in enumerate(prs.slides, 1):
        for sh in walk(s.shapes):
            name = sh.name
            if sh.left is not None and sh.width is not None:
                tol = int(0.02 * EMU)
                if sh.left < -tol or sh.top < -tol or sh.left + sh.width > W + tol or sh.top + sh.height > H + tol:
                    out.append((i, name, "OFF", "extends past slide edge"))
            if getattr(sh, "has_text_frame", False) and sh.has_text_frame and sh.text_frame.text.strip():
                for code, msg in check_text(sh, W):
                    out.append((i, name, code, msg))
                for f in forbid:
                    if f in sh.text_frame.text:
                        out.append((i, name, "FORBID", f))
        if fonts:
            used = {el.get("typeface") for el in s._element.iter() if el.tag in (qn("a:latin"), qn("a:ea"))}
            for f in sorted(x for x in used if x and not x.startswith("+") and x not in fonts):
                out.append((i, "-", "FONT", f))
        if i in need_notes and not (s.has_notes_slide and s.notes_slide.notes_text_frame.text.strip()):
            out.append((i, "-", "NOTES", "missing speaker notes"))
    for i, name, code, msg in out:
        print(f"s{i:02d}  {code:8s} {name}: {msg}")
    print(f"{len(out)} issue(s)")
    return 1 if out else 0


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        _s.reconfigure(encoding="utf-8")
    sys.exit(main())
