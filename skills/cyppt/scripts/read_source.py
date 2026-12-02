"""Turn the content source into Markdown the agent can plan from.

    python read_source.py report.docx > source.md
    python read_source.py notes.pptx  > source.md     (slide text + notes, e.g. last year's deck)
    python read_source.py draft.md|.txt

.docx: headings become #-levels (Word heading styles or 一、/（一）/1. numbering), tables become
Markdown tables in document order, so table numbers like 表1 stay next to their caption.
"""
import re
import sys


def docx_md(path):
    import docx
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    d = docx.Document(path)
    out = []
    num = [(re.compile(r"^[一二三四五六七八九十]+、"), 2), (re.compile(r"^（[一二三四五六七八九十]+）"), 3),
           (re.compile(r"^\d+[.．、]\s*\S"), 4)]
    for el in d.element.body.iterchildren():
        tag = el.tag.split("}")[1]
        if tag == "p":
            p = Paragraph(el, d)
            t = p.text.strip()
            if not t:
                continue
            style = (p.style.name or "").lower() if p.style is not None else ""
            m = re.search(r"heading\s*(\d)|标题\s*(\d)", style)
            if m:
                out.append("#" * int(m.group(1) or m.group(2)) + " " + t)
                continue
            lvl = next((n for rx, n in num if rx.match(t) and len(t) < 40), None)
            out.append(("#" * lvl + " " + t) if lvl else t)
        elif tag == "tbl":
            tb = Table(el, d)
            rows = [[c.text.strip().replace("\n", " ") for c in r.cells] for r in tb.rows]
            if not rows:
                continue
            out.append("| " + " | ".join(rows[0]) + " |")
            out.append("|" + "---|" * len(rows[0]))
            out += ["| " + " | ".join(r) + " |" for r in rows[1:]]
        out.append("")
    return "\n".join(out)


def pptx_md(path):
    from pptx import Presentation
    prs = Presentation(path)
    out = []
    for i, s in enumerate(prs.slides, 1):
        out.append(f"## Slide {i}")
        for sh in s.shapes:
            if getattr(sh, "has_text_frame", False) and sh.has_text_frame and sh.text_frame.text.strip():
                out.append(sh.text_frame.text.strip())
            if getattr(sh, "has_table", False) and sh.has_table:
                for r in sh.table.rows:
                    out.append("| " + " | ".join(c.text.strip() for c in r.cells) + " |")
        if s.has_notes_slide and s.notes_slide.notes_text_frame.text.strip():
            out.append("> notes: " + s.notes_slide.notes_text_frame.text.strip())
        out.append("")
    return "\n".join(out)


def main():
    path = sys.argv[1]
    low = path.lower()
    if low.endswith(".docx"):
        md = docx_md(path)
    elif low.endswith(".pptx"):
        md = pptx_md(path)
    else:
        md = open(path, encoding="utf-8", errors="replace").read()
    print(md)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
