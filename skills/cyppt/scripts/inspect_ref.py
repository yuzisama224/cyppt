"""Dissect a reference deck so its visual system can be reused.

    python inspect_ref.py ref.pptx [--out ref_report] [--media]

Writes <out>.md (human/agent readable) and <out>.json, and with --media exports every distinct picture
to <out>_media/ (logos, motifs, illustrations) named by slide and shape.

What it surfaces:
  - slide size, layouts in use, theme colours and theme fonts
  - per slide: every shape (name, kind, position in inches, fill, font sizes, first text)
  - recurring elements: pictures / text boxes that repeat at the same spot on several slides
    -> these are the page chrome (logo, title bar, page tab) to rebuild on new content slides
  - colour and font frequency across the deck -> the palette to put into set_theme()
"""
import argparse
import collections
import hashlib
import json
import os
import sys
import zipfile

from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def inch(v):
    return round((v or 0) / 914400, 3)


def walk(shapes, depth=0):
    for sh in shapes:
        yield sh, depth
        if sh.shape_type == 6:
            yield from walk(sh.shapes, depth + 1)


def kind_of(sh):
    if sh.shape_type == 6:
        return "group"
    if sh.shape_type == 13:
        return "picture"
    if getattr(sh, "has_chart", False):
        return "chart"
    if getattr(sh, "has_table", False):
        return "table"
    if sh.is_placeholder:
        return "placeholder"
    el = sh._element
    geom = el.find(f".//{A}prstGeom")
    if geom is not None:
        return geom.get("prst")
    if el.find(f".//{A}custGeom") is not None:
        return "freeform"
    return el.tag.split("}")[1]


def fill_of(sh):
    spPr = sh._element.find(qn("p:spPr"))
    if spPr is None:
        return None
    sf = spPr.find(f"{A}solidFill")
    if sf is not None:
        c = sf.find(f"{A}srgbClr")
        if c is not None:
            return c.get("val")
        c = sf.find(f"{A}schemeClr")
        if c is not None:
            return "scheme:" + c.get("val")
    if spPr.find(f"{A}gradFill") is not None:
        return "gradient"
    if spPr.find(f"{A}blipFill") is not None:
        return "image"
    return None


def text_info(sh):
    if not getattr(sh, "has_text_frame", False) or not sh.has_text_frame:
        return "", []
    txt = sh.text_frame.text.strip().replace("\n", " / ")
    sizes = sorted({r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size})
    return txt, sizes


def theme_info(path):
    out = {"colors": {}, "fonts": {}}
    with zipfile.ZipFile(path) as z:
        names = [n for n in z.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml")]
        if not names:
            return out
        root = etree.fromstring(z.read(sorted(names)[0]))
    cs = root.find(f".//{A}clrScheme")
    if cs is not None:
        for el in cs:
            c = el[0]
            out["colors"][el.tag.replace(A, "")] = c.get("val") or c.get("lastClr")
    for tag in ("majorFont", "minorFont"):
        f = root.find(f".//{A}{tag}")
        if f is not None:
            ea = f.find(f"{A}ea")
            latin = f.find(f"{A}latin")
            cjk = [e.get("typeface") for e in f.findall(f"{A}font") if e.get("script") == "Hans"]
            out["fonts"][tag] = {"latin": latin.get("typeface") if latin is not None else None,
                                 "ea": (ea.get("typeface") if ea is not None else None) or None,
                                 "Hans": cjk[0] if cjk else None}
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--out", default=None)
    ap.add_argument("--media", action="store_true")
    a = ap.parse_args()
    out = a.out or os.path.splitext(os.path.basename(a.pptx))[0] + "_report"
    prs = Presentation(a.pptx)
    W, H = inch(prs.slide_width), inch(prs.slide_height)

    colors = collections.Counter()
    fonts = collections.Counter()
    pics = collections.defaultdict(list)    # sha -> [(slide, name, pos)]
    boxes = collections.defaultdict(list)   # rounded pos -> [(slide, name, text)]
    slides = []
    media_dir = out + "_media"
    if a.media:
        os.makedirs(media_dir, exist_ok=True)

    for i, s in enumerate(prs.slides, 1):
        rec = {"index": i, "part": str(s.part.partname), "layout": s.slide_layout.name, "shapes": [],
               "notes": bool(s.has_notes_slide and s.notes_slide.notes_text_frame.text.strip())}
        for el in s._element.iter():
            if el.tag == f"{A}srgbClr":
                colors[el.get("val").upper()] += 1
            elif el.tag in (f"{A}latin", f"{A}ea") and el.get("typeface") and not el.get("typeface").startswith("+"):
                fonts[el.get("typeface")] += 1
        for sh, depth in walk(s.shapes):
            pos = (inch(sh.left), inch(sh.top), inch(sh.width), inch(sh.height))
            k = kind_of(sh)
            txt, sizes = text_info(sh) if k != "group" else ("", [])
            item = {"name": sh.name, "kind": k, "depth": depth, "pos": pos, "fill": fill_of(sh) if k != "picture" else None,
                    "sizes": sizes, "text": txt[:60]}
            if k == "picture":
                blob = sh.image.blob
                sha = hashlib.sha1(blob).hexdigest()[:10]
                item["sha"] = sha
                pics[sha].append((i, sh.name, pos))
                if a.media and len(pics[sha]) == 1:
                    fn = f"s{i:02d}_{''.join(c if c.isalnum() else '_' for c in sh.name)}.{sh.image.ext}"
                    with open(os.path.join(media_dir, fn), "wb") as f:
                        f.write(blob)
                    item["file"] = fn
            elif txt and depth == 0:
                boxes[tuple(round(v, 1) for v in pos[:2])].append((i, sh.name, txt[:30]))
            rec["shapes"].append(item)
        slides.append(rec)

    n = len(slides)
    chrome_pics = [{"sha": sha, "slides": [x[0] for x in v], "name": v[0][1], "pos": v[0][2]}
                   for sha, v in pics.items() if len({x[0] for x in v}) >= max(2, n // 4)]
    chrome_text = [{"pos": k, "slides": [x[0] for x in v], "examples": [x[2] for x in v[:4]]}
                   for k, v in boxes.items() if len({x[0] for x in v}) >= max(3, n // 4)]
    report = {"file": os.path.basename(a.pptx), "slide_size_in": [W, H], "slides": slides,
              "theme": theme_info(a.pptx), "colors_top": colors.most_common(20), "fonts_top": fonts.most_common(10),
              "recurring_pictures": chrome_pics, "recurring_text_positions": chrome_text}
    with open(out + ".json", "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=1)

    L = [f"# {report['file']}", f"slide size: {W} x {H} in, {n} slides", ""]
    L.append("## theme")
    L.append("colors: " + ", ".join(f"{k}={v}" for k, v in report["theme"]["colors"].items()))
    L.append("fonts: " + json.dumps(report["theme"]["fonts"], ensure_ascii=False))
    L.append("")
    L.append("## colour frequency (srgbClr, all slides)")
    L += [f"- {c}  x{k}" for c, k in report["colors_top"]]
    L.append("")
    L.append("## explicit fonts")
    L += [f"- {f}  x{k}" for f, k in report["fonts_top"]]
    L.append("")
    L.append("## recurring pictures (chrome candidates: logo, motif, background)")
    L += [f"- sha {p['sha']} '{p['name']}' at {p['pos']} on slides {p['slides']}" for p in chrome_pics] or ["- none"]
    L.append("")
    L.append("## recurring text positions (title / page number candidates)")
    L += [f"- at {t['pos']} on slides {t['slides']}: {t['examples']}" for t in chrome_text] or ["- none"]
    L.append("")
    L.append("## slides")
    for r in slides:
        L.append(f"### {r['index']}  {r['part']}  layout='{r['layout']}'  notes={'yes' if r['notes'] else 'no'}")
        for it in r["shapes"]:
            pad = "  " * it["depth"]
            extra = f" fill={it['fill']}" if it.get("fill") else ""
            extra += f" pt={it['sizes']}" if it.get("sizes") else ""
            extra += f" sha={it['sha']}" if it.get("sha") else ""
            extra += f" file={it['file']}" if it.get("file") else ""
            t = f"  \"{it['text']}\"" if it.get("text") else ""
            L.append(f"- {pad}[{it['kind']}] '{it['name']}' @ {it['pos']}{extra}{t}")
        L.append("")
    with open(out + ".md", "w", encoding="utf-8") as f:
        f.write("\n".join(L))
    print(f"wrote {out}.md and {out}.json" + (f" and {media_dir}/" if a.media else ""))


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        _s.reconfigure(encoding="utf-8")
    sys.exit(main())
