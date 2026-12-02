"""Turn a guizang-ppt-skill theme into a cyppt theme dict (JSON on stdout).

    python guizang_theme.py <guizang_dir> --list
    python guizang_theme.py <guizang_dir> ikb                    # a preset (Swiss: ikb lemon lemon-green safety-orange;
                                                                  #  magazine: ink-classic indigo-porcelain forest-ink kraft-paper dune)
    python guizang_theme.py <guizang_dir> --brand "#438A7B" --family swiss|magazine

Reads the CSS custom properties that guizang ships in assets/template*.html (or that its
scripts/gz-theme.mjs generates for a brand colour) and maps them onto the keys pptlib.set_theme()
accepts. Fonts are mapped to faces that ship with Microsoft Office, because a .pptx is rendered
with whatever fonts the presenting machine has; the web fonts guizang uses are not assumed.
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys

FONTS = {  # family -> Office-safe faces
    "swiss": dict(font="微软雅黑", font_head="微软雅黑", font_num="Arial"),
    "magazine": dict(font="微软雅黑", font_head="华文中宋", font_num="Georgia"),
}


def blocks(guizang):
    out = {}
    for fn, fam in (("template-swiss.html", "swiss"), ("template.html", "magazine")):
        p = os.path.join(guizang, "assets", fn)
        if not os.path.exists(p):
            continue
        css = open(p, encoding="utf-8").read()
        for tid, body in re.findall(r'\[data-theme="([\w-]+)"\]\s*\{([^}]*)\}', css):
            out[tid] = (fam, body)
    return out


def props(body):
    return {k: v.strip() for k, v in re.findall(r"--([\w-]+)\s*:\s*([^;]+)", body)}


def to_theme(p, family):
    h = lambda k, d=None: (p.get(k) or d or "").lstrip("#").upper()  # noqa: E731
    from pptlib import mix
    accent = h("accent")
    paper = h("paper")
    neutral2 = h("text-secondary", p.get("muted"))
    t = dict(
        paper=paper, ink=h("text-primary", p.get("ink")), body=h("text-body", p.get("ink")),
        muted=h("text-helper", p.get("muted")), line=h("line", p.get("grey-2")), surface=h("paper-2", p.get("grey-1")),
        accent=accent, accent_ink=h("accent-ink", p.get("accent")),
        accent_on=h("accent-on-text", p.get("accent-on")),
        accent_tint=h("accent-soft") or mix(accent, paper, 0.88),
        # guizang allows one highlight colour per deck; the second hue is a neutral, not another colour
        accent2=neutral2, accent2_ink=neutral2, accent2_tint=h("paper-2", p.get("grey-1")),
    )
    t.update(FONTS[family])
    return t


def main():
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    ap = argparse.ArgumentParser()
    ap.add_argument("guizang_dir")
    ap.add_argument("theme", nargs="?")
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--brand")
    ap.add_argument("--family", choices=["swiss", "magazine"], default="swiss")
    a = ap.parse_args()
    bl = blocks(a.guizang_dir)
    if a.list:
        for tid, (fam, body) in bl.items():
            print(f"{fam:9s} {tid:18s} accent={props(body).get('accent')}")
        return 0
    if a.brand:
        node = shutil.which("node")
        if not node:
            sys.exit("node is required for --brand (guizang's gz-theme.mjs)")
        r = subprocess.run([node, os.path.join(a.guizang_dir, "scripts", "gz-theme.mjs"), "brand", a.brand,
                            "--family", a.family], capture_output=True, text=True, encoding="utf-8")
        m = re.search(r"\{([^}]*)\}", r.stdout)
        if not m:
            sys.exit(r.stdout + r.stderr)
        note = r.stdout.split("\n", 1)[0]
        print(note, file=sys.stderr)  # guizang explains how it adjusted the colour
        theme = to_theme(props(m.group(1)), a.family)
    else:
        if a.theme not in bl:
            sys.exit(f"unknown theme {a.theme!r}; use --list")
        fam, body = bl[a.theme]
        theme = to_theme(props(body), fam)
    print(json.dumps(theme, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        _s.reconfigure(encoding="utf-8")
    sys.exit(main())
