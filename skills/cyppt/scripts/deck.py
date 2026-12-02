"""cyppt deck plumbing: slide order, deletion, template text replacement, page chrome and a few
composite components. Pairs with pptlib (drawing primitives).

    from pptlib import *
    from deck import Deck
    d = Deck("reference_or_blank.pptx")
    s = d.new("标题", notes="讲稿原文")      # draws chrome via d.chrome(slide, title, page)
    d.save("out.pptx")
"""
import copy
import re

from pptx import Presentation
from pptx.oxml.ns import qn

from pptlib import I, T, box, line, set_notes, text


def walk(shapes):
    """All shapes, descending into groups."""
    for sh in shapes:
        if sh.shape_type == 6:  # group
            yield from walk(sh.shapes)
        else:
            yield sh


def find(slide, name):
    return next(sh for sh in walk(slide.shapes) if sh.name == name)


def set_para(para, new):
    """Replace a paragraph's text but keep the formatting of its first sized run."""
    runs = para.runs
    if not runs:
        para.text = new
        return
    keep = next((r for r in runs if r.font.size is not None), runs[0])
    keep.text = new
    for r in runs:
        if r is not keep:
            r._r.getparent().remove(r._r)


def clone_para_after(para):
    """Duplicate a paragraph (with formatting) right after itself; returns the new python-pptx paragraph."""
    from pptx.text.text import _Paragraph
    new = copy.deepcopy(para._p)
    para._p.addnext(new)
    return _Paragraph(new, para._parent)


def widen_in_group(shape, new_x_child, new_cx_child, groups):
    """Widen a text shape that sits inside nested groups. groups: [inner, ..., outer] group shapes.
    Values are in the group's child coordinate units (read them from the XML first)."""
    x = shape._element.spPr.find(qn("a:xfrm"))
    x.find(qn("a:off")).set("x", str(new_x_child))
    x.find(qn("a:ext")).set("cx", str(new_cx_child))
    for g in groups:
        gx = g._element.grpSpPr.find(qn("a:xfrm"))
        gx.find(qn("a:chOff")).set("x", str(new_x_child))
        gx.find(qn("a:chExt")).set("cx", str(new_cx_child))


class Deck:
    """Wraps a Presentation. Subclass or assign .chrome to draw the per-slide frame."""

    def __init__(self, path=None, width=13.333, height=7.5):
        self.prs = Presentation(path) if path else Presentation()
        if not path:
            self.prs.slide_width, self.prs.slide_height = I(width), I(height)
        self.W = self.prs.slide_width / 914400
        self.H = self.prs.slide_height / 914400
        self.page = 0
        self.content = []

    # ---------------------------------------------------------- lookup
    def by_part(self):
        """{'/ppt/slides/slide3.xml': slide} – stable names for template slides."""
        return {str(s.part.partname): s for s in self.prs.slides}

    def layout(self, name_or_index=None):
        lays = self.prs.slide_layouts
        if name_or_index is None:
            return next((l for l in lays if "blank" in l.name.lower() or "空白" in l.name), lays[len(lays) - 1])
        if isinstance(name_or_index, int):
            return lays[name_or_index]
        return next(l for l in lays if l.name == name_or_index)

    # ---------------------------------------------------------- structure
    @staticmethod
    def _remap_rids(root, remap):
        attrs = [qn("r:embed"), qn("r:link"), qn("r:id"), qn("r:pict")]
        for el in root.iter():
            for a in attrs:
                v = el.get(a)
                if v in remap:
                    el.set(a, remap[v])

    def _clone_part(self, part):
        """Deep copy a part and everything it points to (chart -> workbook, style, colors).
        PowerPoint refuses to open a deck where two slides share one chart part."""
        from pptx.opc.package import Part, XmlPart
        pkg = part.package
        tmpl = re.sub(r"\d+(\.\w+)$", r"%d\1", str(part.partname))
        name = pkg.next_partname(tmpl)
        if isinstance(part, XmlPart):
            new = type(part)(name, part.content_type, pkg, copy.deepcopy(part._element))
        else:
            new = Part(name, part.content_type, pkg, part.blob)
        remap = {}
        for rId, rel in part.rels.items():
            remap[rId] = (new.relate_to(rel.target_ref, rel.reltype, is_external=True) if rel.is_external
                          else new.relate_to(self._clone_part(rel.target_part), rel.reltype))
        if isinstance(part, XmlPart):
            self._remap_rids(new._element, remap)
        return new

    def duplicate(self, src):
        """Copy a slide (shapes, background, rels) and append it at the end. Pictures and media are
        shared (read-only, safe); charts and embedded objects are deep-cloned so each slide owns its data."""
        new = self.prs.slides.add_slide(src.slide_layout)
        tree = new.shapes._spTree
        for el in list(tree):
            if el.tag not in (qn("p:nvGrpSpPr"), qn("p:grpSpPr")):
                tree.remove(el)
        for el in src.shapes._spTree:
            if el.tag not in (qn("p:nvGrpSpPr"), qn("p:grpSpPr")):
                tree.append(copy.deepcopy(el))
        bg = src._element.cSld.find(qn("p:bg"))
        if bg is not None:
            new._element.cSld.insert(0, copy.deepcopy(bg))
        remap = {}
        owned = ("/chart", "/package", "/oleObject", "/diagramData", "/diagramLayout", "/diagramQuickStyle",
                 "/diagramColors", "/diagramDrawing")
        for rId, rel in src.part.rels.items():
            if rel.reltype.endswith(("/slideLayout", "/notesSlide")):
                continue
            if rel.is_external:
                remap[rId] = new.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
            elif rel.reltype.endswith(owned):
                remap[rId] = new.part.relate_to(self._clone_part(rel.target_part), rel.reltype)
            else:
                remap[rId] = new.part.relate_to(rel.target_part, rel.reltype)
        self._remap_rids(new._element, remap)
        return new

    def order(self, slides):
        """Set final slide order. Slides not listed are deleted (rel dropped, part released)."""
        lst = self.prs.slides._sldIdLst
        els = {int(el.get("id")): el for el in lst}
        keep = [s.slide_id for s in slides]
        for sid, el in els.items():
            if sid not in keep:
                self.prs.part.drop_rel(el.get(qn("r:id")))
            lst.remove(el)
        for sid in keep:
            lst.append(els[sid])

    # ---------------------------------------------------------- content slides
    def chrome(self, slide, title, page):
        """Default frame: title top-left, hairline, page number bottom-right. Override per deck."""
        text(slide, 0.6, 0.32, self.W - 2.4, 0.6, [title], size=26, bold=True, color=T["ink"],
             font=T["font_head"], anchor="m", name="Title")
        line(slide, 0.6, 1.0, self.W - 0.6, 1.0, T["line"], 0.75)
        text(slide, self.W - 1.6, self.H - 0.5, 1.0, 0.3, [f"{page:02d}"], size=11, color=T["muted"],
             font=T["font_num"], align="r", anchor="m", name="Page")

    def new(self, title, notes=None, layout=None):
        s = self.prs.slides.add_slide(self.layout(layout))
        for ph in list(s.placeholders):  # layouts may bring empty placeholders; we draw our own
            ph._element.getparent().remove(ph._element)
        self.page += 1
        self.chrome(s, title, self.page)
        if notes:
            set_notes(s, notes)
        self.content.append(s)
        return s

    def save(self, path):
        self.prs.save(path)
        return path


# ------------------------------------------------------------------ composite components
def lead(s, msg, x=0.6, y=1.12, w=None, tag=None, W=13.333):
    """The slide's one-sentence takeaway under the title. Optional short tag pill before it."""
    w = w or (W - 0.6 - x)
    if tag:
        box(s, x, y + 0.05, 0.78, 0.38, fill=T["accent"], kind="round", radius=0.07, paras=[tag], size=13,
            bold=True, color=T["accent_on"])
        x, w = x + 0.92, w - 0.92
    text(s, x, y, w, 0.5, [msg], size=18, bold=True, color=T["accent_ink"], anchor="m")


def card(s, x, y, w, h, fill="FFFFFF", line_=None, r=0.08, shadow=True, **kw):
    return box(s, x, y, w, h, fill=fill, line=line_ or T["line"], kind="round", radius=r,
               shadow=dict(blur=12, dist=2, alpha=8) if shadow else False, **kw)


def chip(s, x, y, w, h, label, fill=None, color=None, size=13, bold=True, line_=None, r=0.05, **kw):
    kw.setdefault("margin", (0.04, 0, 0.04, 0))
    return box(s, x, y, w, h, fill=fill or T["accent_tint"], line=line_, kind="round", radius=r,
               paras=[label] if isinstance(label, (str, dict)) else label, size=size, bold=bold,
               color=color or T["accent_ink"], **kw)


def tab(s, x, y, w, h, label, fill=None, size=20):
    """Solid numbered/label block, e.g. '01'."""
    return box(s, x, y, w, h, fill=fill or T["accent"], paras=[label], size=size, bold=True,
               color=T["accent_on"], font=T["font_num"])


def chevron(s, x, ymid, color=None, w=0.2, h=0.4):
    return box(s, x, ymid - h / 2, w, h, fill=color or T["accent2"], kind="chevron")


def arrow(s, x1, y, x2, color=None, w=1.75):
    return line(s, x1, y, x2, y, color or T["accent"], w, tail="triangle")


def stat(s, x, y, w, value, unit="", label="", size=40, color=None, align="l"):
    """Big number + unit on one baseline, caption below."""
    color = color or T["accent_ink"]
    runs = [(value, size, color, True)]
    if unit:
        runs.append((unit, max(12, size * 0.4), color, True))
    text(s, x, y, w, size / 72 * 1.25, [{"runs": runs}], font=T["font_num"], align=align, anchor="b", ls=1.0)
    if label:
        text(s, x, y + size / 72 * 1.3, w, 0.4, [label], size=12.5, color=T["muted"], align=align)
