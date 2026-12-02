"""build.py skeleton. Copy to your build folder, then fill in THEME/chrome/slides.

    python build.py            -> writes OUT

Route A (reference deck): REF points at the copied reference; reuse its cover/TOC/section/closing
slides and rebuild the content-slide chrome from inspect_ref's report.
Route B (no reference): REF = None; THEME comes from guizang_theme.py; draw cover/sections yourself.
"""
import json
import os
import sys

SKILL = os.environ.get("CYPPT_DIR") or r"<skill_dir>"          # replace with the real path
sys.path.insert(0, os.path.join(SKILL, "scripts"))
from pptlib import *                                           # noqa: E402,F401
from deck import Deck, find, set_para, lead, card, chip, tab, chevron, arrow, stat  # noqa: E402,F401

REF = None                      # e.g. "build/ref.pptx"
OUT = "out.pptx"
THEME_JSON = "build/theme.json"  # route B; route A: write the dict inline instead

set_theme(json.load(open(THEME_JSON, encoding="utf-8")) if os.path.exists(THEME_JSON) else {})
d = Deck(REF)
L, R = 0.6, d.W - 0.6


# ---------------------------------------------------------------- page chrome for content slides
def chrome(s, title, page):
    """Route A: rebuild the reference's frame (logo blob, title box, rule, page tab) at its coordinates.
    Route B: title + footer hairline + deck name + 'page / total' (no label above the title)."""
    text(s, L, 0.3, R - L - 1.5, 0.62, [title], size=26, bold=True, color=T["ink"], font=T["font_head"],
         anchor="m", name="Title")
    line(s, L, 1.0, R, 1.0, T["line"], 0.75)
    text(s, R - 1.2, d.H - 0.48, 1.2, 0.3, [f"{page:02d}"], size=11, color=T["muted"], font=T["font_num"],
         align="r", anchor="m", name="Page")


d.chrome = chrome

# ---------------------------------------------------------------- reused / hand-drawn frame slides
# Route A:
#   P = d.by_part(); cover = P["/ppt/slides/slide1.xml"]; ...
#   set_para(find(cover, "<shape name from ref.md>").text_frame.paragraphs[0], "新标题")
#   secs = [P[sec]] + [d.duplicate(P[sec]) for _ in range(3)]
# Route B:
#   cover = d.prs.slides.add_slide(d.layout()); ...draw...

# ---------------------------------------------------------------- content slides
s = d.new("页标题", notes="这一页对应的原文段落，完整放进来。")
lead(s, "这一页的结论，一句话。", W=d.W)
# ...draw with box / text / poly / table / bar_chart / stat ...

# ---------------------------------------------------------------- order + save
# d.order([cover, toc, secs[0], *chapter1, ..., closing])
d.save(OUT)
print("saved", OUT, len(d.prs.slides), "slides")
