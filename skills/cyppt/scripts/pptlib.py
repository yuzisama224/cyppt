"""cyppt drawing helpers: python-pptx + raw DrawingML, driven by one theme dict.

Usage in a build script:

    import sys; sys.path.insert(0, r"<skill>/scripts")
    from pptlib import *
    set_theme({...})            # see THEME_KEYS below; missing keys fall back to DEFAULT_THEME

Every helper takes inches. Colors are 6-digit hex without '#'.
"""
import io
import os
import re
import sys

from lxml import etree
from PIL import Image, ImageDraw, ImageFont
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Emu

# ------------------------------------------------------------------ theme
DEFAULT_THEME = dict(
    paper="FFFFFF",        # slide background
    ink="1F1F1F",          # titles / strongest text
    body="333333",         # running text
    muted="7F7F7F",        # captions, helper text, default connectors
    line="D9D9D9",         # hairlines, card borders
    surface="F4F5F5",      # quiet card / band fill
    accent="2F5D8A",       # the one brand colour: focal fills, key numbers
    accent_ink="2F5D8A",   # accent used as small text (darkened if accent is light)
    accent_on="FFFFFF",    # text on an accent fill
    accent_tint="EAF0F6",  # pale accent background
    accent2="C8962E",      # optional second hue (use sparingly, <=1 job per slide)
    accent2_ink="9A6F12",
    accent2_tint="FBF4E4",
    up="C00000",           # increase (CN finance convention: red = up)
    down="2E8B57",         # decrease
    font="微软雅黑",        # body + CJK
    font_head=None,        # titles; None -> font
    font_num="Arial",      # big numbers / page numbers (latin)
)
THEME_KEYS = tuple(DEFAULT_THEME)
T = dict(DEFAULT_THEME)


def set_theme(theme):
    """Replace the active theme. Unknown keys raise so typos surface early."""
    bad = set(theme) - set(DEFAULT_THEME)
    if bad:
        raise KeyError(f"unknown theme keys: {sorted(bad)}; valid: {THEME_KEYS}")
    T.clear()
    T.update(DEFAULT_THEME)
    T.update({k: (v.lstrip("#").upper() if isinstance(v, str) and k not in ("font", "font_head", "font_num") else v)
              for k, v in theme.items()})
    if not T["font_head"]:
        T["font_head"] = T["font"]
    return T


set_theme({})


def mix(c1, c2, t):
    """Blend hex c1 toward c2 by t (0..1). mix(accent, paper, 0.9) -> a pale accent tint."""
    a = [int(c1[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(c2[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join(f"{round(x + (y - x) * t):02X}" for x, y in zip(a, b))


def I(v):
    """inches -> EMU"""
    return Emu(int(round(v * 914400)))


def rgb(h):
    return RGBColor.from_string(h)


# ------------------------------------------------------------------ low level xml
def _sub(parent, tag, **attrs):
    el = etree.SubElement(parent, qn(tag))
    for k, v in attrs.items():
        el.set(k, str(v))
    return el


def _solid(parent, color, alpha=None):
    sf = _sub(parent, "a:solidFill")
    c = _sub(sf, "a:srgbClr", val=color)
    if alpha is not None:
        _sub(c, "a:alpha", val=int(alpha * 1000))
    return sf


def clear_style(shape):
    """Drop <p:style>: otherwise PowerPoint applies the theme's outline/shadow/text colour."""
    st = shape._element.find(qn("p:style"))
    if st is not None:
        shape._element.remove(st)


def _spPr(shape):
    return shape._element.find(qn("p:spPr"))


def set_fill(shape, color, alpha=None):
    spPr = _spPr(shape)
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:pattFill", "a:blipFill"):
        for el in spPr.findall(qn(tag)):
            spPr.remove(el)
    geom = spPr.find(qn("a:prstGeom"))
    if geom is None:
        geom = spPr.find(qn("a:custGeom"))
    idx = list(spPr).index(geom) + 1
    el = etree.Element(qn("a:noFill" if color is None else "a:solidFill"))
    if color is not None:
        c = _sub(el, "a:srgbClr", val=color)
        if alpha is not None:
            _sub(c, "a:alpha", val=int(alpha * 1000))
    spPr.insert(idx, el)


def set_line(shape, color=None, w=0.75, dash=None, head=None, tail=None, alpha=None):
    """dash: 'dash' | 'sysDash' | 'sysDot' ...; head/tail: 'triangle' | 'oval' | 'stealth'."""
    spPr = _spPr(shape)
    for el in spPr.findall(qn("a:ln")):
        spPr.remove(el)
    ln = etree.Element(qn("a:ln"), w=str(int(w * 12700)))
    if color is None:
        _sub(ln, "a:noFill")
    else:
        _solid(ln, color, alpha)
        if dash:
            _sub(ln, "a:prstDash", val=dash)
        _sub(ln, "a:round")
        if head:
            _sub(ln, "a:headEnd", type=head, w="med", len="med")
        if tail:
            _sub(ln, "a:tailEnd", type=tail, w="med", len="med")
    pos = 0
    for i, ch in enumerate(spPr):
        if ch.tag in (qn("a:xfrm"), qn("a:prstGeom"), qn("a:custGeom"), qn("a:noFill"), qn("a:solidFill"),
                      qn("a:gradFill")):
            pos = i + 1
    spPr.insert(pos, ln)


def set_shadow(shape, blur=12, dist=2, alpha=8, color="1F2A2A"):
    """Soft card lift. Keep alpha <= 10; heavier shadows look dated."""
    spPr = _spPr(shape)
    eff = etree.SubElement(spPr, qn("a:effectLst"))
    sh = _sub(eff, "a:outerShdw", blurRad=int(blur * 12700), dist=int(dist * 12700), dir="5400000",
              algn="t", rotWithShape="0")
    c = _sub(sh, "a:srgbClr", val=color)
    _sub(c, "a:alpha", val=int(alpha * 1000))


def set_grad(shape, stops, angle=90):
    """stops: [(pos 0-100, color, alpha 0-100), ...]"""
    spPr = _spPr(shape)
    for tag in ("a:noFill", "a:solidFill", "a:gradFill"):
        for el in spPr.findall(qn(tag)):
            spPr.remove(el)
    geom = spPr.find(qn("a:prstGeom"))
    g = etree.Element(qn("a:gradFill"), rotWithShape="1")
    gl = _sub(g, "a:gsLst")
    for pos, col, a in stops:
        gs = _sub(gl, "a:gs", pos=int(pos * 1000))
        c = _sub(gs, "a:srgbClr", val=col)
        _sub(c, "a:alpha", val=int(a * 1000))
    _sub(g, "a:lin", ang=int(angle * 60000), scaled="0")
    spPr.insert(list(spPr).index(geom) + 1, g)


# ------------------------------------------------------------------ text
# inline markup inside any string: **ink bold**  [[up colour]]  ((down colour))  {{accent}}  <<accent2>>
_TOK = re.compile(r"(\*\*.+?\*\*|\[\[.+?\]\]|\(\(.+?\)\)|\{\{.+?\}\}|<<.+?>>)")


def _runs_of(s, color, bold):
    out = []
    for part in _TOK.split(s):
        if not part:
            continue
        mark = part[:2]
        inner = part[2:-2]
        if mark == "**":
            out.append((inner, T["ink"], True))
        elif mark == "[[":
            out.append((inner, T["up"], True))
        elif mark == "((":
            out.append((inner, T["down"], True))
        elif mark == "{{":
            out.append((inner, T["accent_ink"], True))
        elif mark == "<<":
            out.append((inner, T["accent2_ink"], True))
        else:
            out.append((part, color, bold))
    return out


def _rpr(parent, tag, size, color, bold, font, spc=None):
    rPr = _sub(parent, tag, lang="zh-CN", altLang="en-US", sz=int(round(size * 100)), b="1" if bold else "0",
               dirty="0")
    if spc is not None:
        rPr.set("spc", str(int(spc * 100)))
    _solid(rPr, color)
    # latin + ea + cs all set, or CJK text silently falls back to the theme font
    for t in ("a:latin", "a:ea", "a:cs"):
        _sub(rPr, t, typeface=font)
    return rPr


_BULLETS = {
    "dot": ("Arial", "34", "0", "●"),
    "arrow": ("Wingdings", "2", "2", "Ø"),
    "square": ("Wingdings", "2", "2", "§"),
    "dash": ("Arial", "34", "0", "–"),
}


def fill_text(txBody, paras, size=14, color=None, bold=False, align="l", anchor="t", ls=1.2,
              margin=(0, 0, 0, 0), font=None, wrap=True, space_after=0, autofit=False, vert=None):
    """paras: str | list of str | list of dict(t, runs, size, color, bold, align, bullet, indent, busz,
    bucolor, sa, sb, ls, font, spc). runs = [(text, size, color, bold), ...] overrides t."""
    color = color or T["body"]
    font = font or T["font"]
    bodyPr = txBody.find(qn("a:bodyPr"))
    for k in list(bodyPr.attrib):
        del bodyPr.attrib[k]
    for ch in list(bodyPr):
        bodyPr.remove(ch)
    bodyPr.set("wrap", "square" if wrap else "none")
    for key, v in zip(("lIns", "tIns", "rIns", "bIns"), margin):
        bodyPr.set(key, str(int(v * 914400)))
    bodyPr.set("anchor", {"t": "t", "m": "ctr", "b": "b"}[anchor])
    bodyPr.set("rtlCol", "0")
    if vert:
        bodyPr.set("vert", vert)
    _sub(bodyPr, "a:normAutofit" if autofit else "a:noAutofit")
    for p in txBody.findall(qn("a:p")):
        txBody.remove(p)
    if isinstance(paras, (str, dict)):
        paras = [paras]
    for pd in paras:
        if isinstance(pd, str):
            pd = {"t": pd}
        p = _sub(txBody, "a:p")
        pPr = _sub(p, "a:pPr", algn={"l": "l", "c": "ctr", "r": "r", "j": "just"}[pd.get("align", align)])
        bullet = pd.get("bullet")
        psize = pd.get("size", size)
        if bullet:
            ind = pd.get("indent", psize * 1.25 / 72)
            pPr.set("marL", str(int(ind * 914400)))
            pPr.set("indent", str(int(-ind * 914400)))
        _sub(_sub(pPr, "a:lnSpc"), "a:spcPct", val=int(pd.get("ls", ls) * 100000))
        _sub(_sub(pPr, "a:spcBef"), "a:spcPts", val=int(pd.get("sb", 0) * 100))
        _sub(_sub(pPr, "a:spcAft"), "a:spcPts", val=int(pd.get("sa", space_after) * 100))
        if bullet:
            _sub(_sub(pPr, "a:buClr"), "a:srgbClr", val=pd.get("bucolor", T["accent"]))
            _sub(pPr, "a:buSzPct", val=int(pd.get("busz", 80) * 1000))
            face, pitch, charset, ch = _BULLETS[bullet]
            _sub(pPr, "a:buFont", typeface=face, pitchFamily=pitch, charset=charset)
            _sub(pPr, "a:buChar", char=ch)
        else:
            _sub(pPr, "a:buNone")
        pcolor = pd.get("color", color)
        pbold = pd.get("bold", bold)
        pfont = pd.get("font", font)
        if "runs" in pd:
            runs = list(pd["runs"])
        else:
            runs = [(t_, psize, c_, b_) for t_, c_, b_ in _runs_of(pd.get("t", ""), pcolor, pbold)]
        for txt, rs, c, b in runs:
            r = _sub(p, "a:r")
            _rpr(r, "a:rPr", rs, c, b, pfont, pd.get("spc"))
            _sub(r, "a:t").text = txt
        _rpr(p, "a:endParaRPr", psize, pcolor, pbold, pfont)


def text(slide, x, y, w, h, paras, name=None, **kw):
    tb = slide.shapes.add_textbox(I(x), I(y), I(w), I(h))
    if name:
        tb.name = name
    fill_text(tb.text_frame._txBody, paras, **kw)
    return tb


# ------------------------------------------------------------------ shapes
SHAPES = {"rect": MSO_SHAPE.RECTANGLE, "round": MSO_SHAPE.ROUNDED_RECTANGLE, "oval": MSO_SHAPE.OVAL,
          "tri": MSO_SHAPE.ISOSCELES_TRIANGLE, "chevron": MSO_SHAPE.CHEVRON, "pent": MSO_SHAPE.PENTAGON,
          "rarrow": MSO_SHAPE.RIGHT_ARROW, "darrow": MSO_SHAPE.DOWN_ARROW, "hex": MSO_SHAPE.HEXAGON,
          "diamond": MSO_SHAPE.DIAMOND}


def box(slide, x, y, w, h, fill=None, line=None, lw=0.75, kind="rect", radius=None, shadow=False, alpha=None,
        dash=None, name=None, paras=None, **tkw):
    """Autoshape with explicit fill/line. radius in inches (kind='round'). paras -> centred text."""
    sp = slide.shapes.add_shape(SHAPES[kind], I(x), I(y), I(w), I(h))
    clear_style(sp)
    if name:
        sp.name = name
    set_fill(sp, fill, alpha)
    set_line(sp, line, lw, dash=dash)
    if radius is not None and kind == "round":
        sp.adjustments[0] = min(0.5, radius / min(w, h))
    if shadow:
        set_shadow(sp, **(shadow if isinstance(shadow, dict) else {}))
    if paras is not None:
        tkw.setdefault("anchor", "m")
        tkw.setdefault("align", "c")
        fill_text(sp.text_frame._txBody, paras, **tkw)
    else:
        fill_text(sp.text_frame._txBody, [""], size=tkw.get("size", 10))
    return sp


def line(slide, x1, y1, x2, y2, color=None, w=1, dash=None, head=None, tail=None, alpha=None):
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, I(x1), I(y1), I(x2), I(y2))
    clear_style(c)
    set_line(c, color or T["muted"], w, dash=dash, head=head, tail=tail, alpha=alpha)
    return c


def poly(slide, pts, color=None, w=1, dash=None, tail=None, head=None):
    """Orthogonal polyline through pts [(x, y), ...] in inches. Use for elbow connectors."""
    fb = slide.shapes.build_freeform(I(pts[0][0]), I(pts[0][1]), scale=1.0)
    fb.add_line_segments([(I(x), I(y)) for x, y in pts[1:]], close=False)
    sp = fb.convert_to_shape()
    clear_style(sp)
    set_fill(sp, None)
    set_line(sp, color or T["muted"], w, dash=dash, head=head, tail=tail)
    return sp


# ------------------------------------------------------------------ icons (Windows icon fonts)
_ICON_FONTS = [os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", f)
               for f in ("SegoeIcons.ttf", "segmdl2.ttf")]
ICON_FONT = os.environ.get("CYPPT_ICON_FONT") or next((f for f in _ICON_FONTS if os.path.exists(f)), None)
# Segoe Fluent Icons / MDL2 code points (shared by both fonts)
ICONS = dict(people=0xE716, group=0xE902, contact=0xE77B, chat=0xE8F2, message=0xE8BD, shield=0xEA18,
             lock=0xE72E, doc=0xE8A5, bank=0xE825, clock=0xE823, calendar=0xE787, sync=0xE895,
             repair=0xE90F, settings=0xE713, flag=0xE7C1, trend=0xE9D2, link=0xE71B, network=0xE968,
             edu=0xE7BE, headset=0xE95B, check=0xE73E, done=0xE930, warning=0xE7BA, bolt=0xE945,
             report=0xE9F9, search=0xE721, globe=0xE774, cert=0xEB95, briefcase=0xE821, speed=0xEC4A,
             pie=0xEB05, target=0xF272, layers=0xF156, tiles=0xECA5, process=0xE9F5, flow=0xE8AB,
             calc=0xE8EF, wallet=0xE8C7, sign=0xEE56, feedback=0xED15, share=0xE72D, timer=0xE916,
             construct=0xE822, home=0xE80F, phone=0xE717, mail=0xE715, send=0xE724, admin=0xE7EF,
             lightbulb=0xEA80, money=0xE8C7, cloud=0xE753, code=0xE943, star=0xE734, heart=0xEB51)
_icon_cache = {}


def icons_available():
    return ICON_FONT is not None


def icon_png(name, color=None, px=256):
    color = color or T["accent"]
    key = (name, color, px)
    if key not in _icon_cache:
        font = ImageFont.truetype(ICON_FONT, int(px * 0.82))
        im = Image.new("RGBA", (px, px), (0, 0, 0, 0))
        d = ImageDraw.Draw(im)
        ch = chr(ICONS[name])
        l, t, r, b = d.textbbox((0, 0), ch, font=font)
        d.text(((px - (r - l)) / 2 - l, (px - (b - t)) / 2 - t), ch, font=font, fill="#" + color)
        buf = io.BytesIO()
        im.save(buf, "PNG")
        _icon_cache[key] = buf.getvalue()
    return _icon_cache[key]


def icon(slide, name, x, y, s, color=None):
    """Monochrome icon as PNG. Without an icon font, draws a small dot so layouts still hold."""
    if not icons_available():
        print(f"[pptlib] no icon font; '{name}' drawn as a dot (set CYPPT_ICON_FONT)", file=sys.stderr)
        d = s * 0.4
        return box(slide, x + (s - d) / 2, y + (s - d) / 2, d, d, fill=color or T["accent"], kind="oval")
    return slide.shapes.add_picture(io.BytesIO(icon_png(name, color)), I(x), I(y), I(s), I(s))


def icon_badge(slide, name, x, y, d, bg=None, fg=None, ratio=0.56):
    box(slide, x, y, d, d, fill=bg or T["accent"], kind="oval")
    s = d * ratio
    return icon(slide, name, x + (d - s) / 2, y + (d - s) / 2, s, fg or T["accent_on"])


# ------------------------------------------------------------------ table
def table(slide, x, y, col_w, row_h, rows, header_fill=None, band=None, size=13, head_size=13,
          aligns=None, border="FFFFFF", bw=1.5, cell_color=None, bold_first_col=True, head_color=None):
    """Native table. rows[0] is the header. cell_color(i, j, value) -> hex lets you colour deltas."""
    header_fill = header_fill or T["accent"]
    band = band or (T["accent_tint"], T["surface"])
    nr, nc = len(rows), len(rows[0])
    gf = slide.shapes.add_table(nr, nc, I(x), I(y), I(sum(col_w)), I(row_h * nr))
    tbl = gf.table
    tblPr = tbl._tbl.tblPr
    for a in ("firstRow", "bandRow", "firstCol", "lastRow", "lastCol", "bandCol"):
        if tblPr.get(a) is not None:
            del tblPr.attrib[a]
    sid = tblPr.find(qn("a:tableStyleId"))
    if sid is None:
        sid = _sub(tblPr, "a:tableStyleId")
    sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # "No Style, No Grid": we paint every cell
    for j, w in enumerate(col_w):
        tbl.columns[j].width = I(w)
    for i in range(nr):
        tbl.rows[i].height = I(row_h)
        for j in range(nc):
            cell = tbl.cell(i, j)
            val = rows[i][j]
            head = i == 0
            al = "c" if head else (aligns[j] if aligns else ("l" if j == 0 else "r"))
            col = (head_color or T["accent_on"]) if head else (cell_color(i, j, val) if cell_color else T["body"])
            b = head or (j == 0 and bold_first_col)
            fill_text(cell.text_frame._txBody, [val] if isinstance(val, str) else val,
                      size=head_size if head else size, color=col, bold=b, align=al, anchor="m", ls=1.05,
                      margin=(0.1, 0.03, 0.12, 0.03))
            tcPr = cell._tc.get_or_add_tcPr()
            tcPr.set("anchor", "ctr")
            for k, v in (("marL", 0.1), ("marR", 0.12), ("marT", 0.03), ("marB", 0.03)):
                tcPr.set(k, str(int(v * 914400)))
            for ch in list(tcPr):
                tcPr.remove(ch)
            for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
                _solid(_sub(tcPr, tag, w=int(bw * 12700)), border)
            _solid(tcPr, header_fill if head else band[(i - 1) % 2])
    return gf


# ------------------------------------------------------------------ charts
def style_chart(chart, size=11, color=None, font=None):
    """Push font + colour into a native chart's txPr (python-pptx leaves charts on Calibri)."""
    color = color or T["body"]
    font = font or T["font"]
    cs = chart._chartSpace
    txPr = cs.find(qn("c:txPr"))
    if txPr is not None:
        cs.remove(txPr)
    txPr = etree.SubElement(cs, qn("c:txPr"))
    bp = _sub(txPr, "a:bodyPr")
    bp.set("rot", "0")
    _sub(txPr, "a:lstStyle")
    p = _sub(txPr, "a:p")
    pPr = _sub(p, "a:pPr")
    _rpr(pPr, "a:defRPr", size, color, False, font)
    _rpr(p, "a:endParaRPr", size, color, False, font)
    # c:txPr must come before c:externalData / c:userShapes if present
    for tag in ("c:externalData", "c:printSettings", "c:userShapes"):
        el = cs.find(qn(tag))
        if el is not None:
            el.addprevious(txPr)
            break
    return chart


def bar_chart(slide, x, y, w, h, categories, series, colors=None, horizontal=False, labels=True,
              number_format='#,##0.00', size=11, gap=80, legend=None):
    """Native clustered bar/column chart in theme colours, quiet frame, values on bars.
    series: {"2026": [..], "累计": [..]} (ordered). legend: None = auto (shown for 2+ series)."""
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
    cd = CategoryChartData()
    cd.categories = categories
    for name, vals in series.items():
        cd.add_series(name, vals)
    kind = XL_CHART_TYPE.BAR_CLUSTERED if horizontal else XL_CHART_TYPE.COLUMN_CLUSTERED
    gf = slide.shapes.add_chart(kind, I(x), I(y), I(w), I(h), cd)
    ch = gf.chart
    colors = colors or [T["accent"], T["accent2"], T["muted"], T["line"]]
    plot = ch.plots[0]
    plot.vary_by_categories = False
    plot.gap_width = gap
    plot.overlap = -10 if len(series) > 1 else 0
    for k, s in enumerate(plot.series):
        s.format.fill.solid()
        s.format.fill.fore_color.rgb = rgb(colors[k % len(colors)])
        s.format.line.fill.background()
    if labels:
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.number_format = number_format
        dl.number_format_is_linked = False
        dl.position = XL_LABEL_POSITION.OUTSIDE_END
    ch.has_title = False
    va = ch.value_axis
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = rgb(T["line"])
    va.major_gridlines.format.line.width = Emu(6350)
    va.format.line.fill.background()
    va.visible = not labels  # values are on the bars; the axis would repeat them
    ca = ch.category_axis
    ca.format.line.color.rgb = rgb(T["line"])
    ca.has_major_gridlines = False
    show_legend = len(series) > 1 if legend is None else legend
    ch.has_legend = show_legend
    if show_legend:
        ch.legend.position = XL_LEGEND_POSITION.TOP
        ch.legend.include_in_layout = False
    style_chart(ch, size=size)
    return gf


# ------------------------------------------------------------------ notes
def set_notes(slide, txt):
    slide.notes_slide.notes_text_frame.text = txt
