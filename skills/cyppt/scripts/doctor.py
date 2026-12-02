"""Check that everything cyppt needs is in place, and print where the companion skills live.

    python doctor.py            human-readable report, exit 1 if something required is missing
    python doctor.py --json     same, machine-readable

Required: Python >= 3.9, python-pptx, lxml, Pillow, python-docx, a renderer (PowerPoint or LibreOffice),
          companion skills guizang-ppt-skill, diagram-design, impeccable.
Optional: PyMuPDF (needed only for the LibreOffice renderer), Anthropic's pptx skill (validate.py),
          Windows icon font (icons; without it pptlib.icon() draws dots).
"""
import glob
import importlib
import json
import os
import platform
import shutil
import sys

HOME = os.path.expanduser("~")
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

COMPANIONS = {  # skill dir name -> (required, install source for `npx skills add`)
    "guizang-ppt-skill": (True, "op7418/guizang-ppt-skill"),
    "diagram-design": (True, "cathrynlavery/diagram-design"),
    "impeccable": (True, "pbakaus/impeccable"),
    "pptx": (False, "anthropics/skills"),
}
PY_PKGS = [("pptx", "python-pptx", True), ("lxml", "lxml", True), ("PIL", "Pillow", True),
           ("docx", "python-docx", True), ("fitz", "pymupdf", False)]


def skill_roots():
    kimi_home = os.environ.get("KIMI_CODE_HOME", os.path.join(HOME, ".kimi-code"))
    # the folder cyppt itself was installed into comes first: setup.py puts the companions there
    roots = [os.path.dirname(os.path.dirname(HERE)),
             os.path.join(kimi_home, "skills"), os.path.join(HOME, ".agents", "skills"),
             os.path.join(HOME, ".kimi", "skills"), os.path.join(HOME, ".config", "agents", "skills"),
             os.path.join(HOME, ".claude", "skills"), os.path.join(HOME, ".codex", "skills"),
             os.path.join(HOME, ".cursor", "skills"), os.path.join(HOME, ".gemini", "skills"),
             os.path.join(HOME, ".config", "opencode", "skills"),
             os.path.join(os.getcwd(), ".agents", "skills"), os.path.join(os.getcwd(), ".kimi-code", "skills"),
             os.path.join(os.getcwd(), ".claude", "skills")]
    return [r for r in dict.fromkeys(roots) if os.path.isdir(r)]


def find_skill(name):
    """First usable copy of a companion skill. A stale guizang copy is skipped when a current one exists."""
    hits = [os.path.join(r, name) for r in skill_roots() if os.path.isfile(os.path.join(r, name, "SKILL.md"))]
    # Claude Code plugin cache: ~/.claude/plugins/cache/<mkt>/<plugin>/<ver>/skills/<name>/SKILL.md
    hits += [os.path.dirname(p) for p in sorted(glob.glob(os.path.join(
        HOME, ".claude", "plugins", "cache", "*", "*", "*", "skills", name, "SKILL.md")), reverse=True)]
    if name == "guizang-ppt-skill":
        current = [h for h in hits if not guizang_outdated(h)]
        hits = current or hits
    return hits[0] if hits else None


def guizang_outdated(path):
    """cyppt reads guizang's per-theme token blocks ([data-theme="ikb"]{...}); older releases lack them."""
    tpl = os.path.join(path, "assets", "template-swiss.html")
    try:
        return '[data-theme="ikb"]' not in open(tpl, encoding="utf-8").read()
    except OSError:
        return True


def renderer():
    from render import has_powerpoint, soffice_path
    if has_powerpoint():
        return "powerpoint"
    if soffice_path():
        return "libreoffice"
    return None


def collect():
    r = {"python": sys.version.split()[0], "python_exe": sys.executable, "os": platform.system(),
         "packages": {}, "skills": {}, "missing_required": [], "warnings": []}
    if sys.version_info < (3, 9):
        r["missing_required"].append("python>=3.9")
    for mod, pip_name, req in PY_PKGS:
        try:
            importlib.import_module(mod)
            r["packages"][pip_name] = True
        except Exception:
            r["packages"][pip_name] = False
            (r["missing_required"] if req else r["warnings"]).append(f"pip:{pip_name}")
    try:
        r["renderer"] = renderer()
    except Exception as e:  # render.py import problems should not hide the rest
        r["renderer"] = None
        r["warnings"].append(f"renderer probe failed: {e}")
    if not r["renderer"]:
        r["missing_required"].append("renderer: Microsoft PowerPoint (Windows) or LibreOffice")
    elif r["renderer"] == "libreoffice" and not r["packages"].get("pymupdf"):
        r["missing_required"].append("pip:pymupdf (LibreOffice renderer needs it)")
    for name, (req, src) in COMPANIONS.items():
        p = find_skill(name)
        r["skills"][name] = p
        if not p:
            (r["missing_required"] if req else r["warnings"]).append(f"skill:{name} ({src})")
        elif name == "guizang-ppt-skill" and guizang_outdated(p):
            r["missing_required"].append(f"skill:{name} outdated at {p} (setup.py reinstalls it)")
    try:
        from pptlib import ICON_FONT
        r["icon_font"] = ICON_FONT
        if not ICON_FONT:
            r["warnings"].append("no icon font (Windows Segoe Fluent Icons / MDL2); icons render as dots")
    except Exception as e:
        r["icon_font"] = None
        r["warnings"].append(f"pptlib import failed: {e}")
    r["npx"] = shutil.which("npx")
    return r


def main():
    r = collect()
    if "--json" in sys.argv:
        print(json.dumps(r, ensure_ascii=False, indent=1))
    else:
        print(f"python   {r['python']}  ({r['python_exe']})")
        for k, v in r["packages"].items():
            print(f"pip      {'ok ' if v else '-- '} {k}")
        print(f"render   {r['renderer'] or '-- none'}")
        for k, v in r["skills"].items():
            print(f"skill    {'ok ' if v else '-- '} {k}: {v or 'not found'}")
        print(f"icons    {r['icon_font'] or '-- none'}")
        print(f"npx      {r['npx'] or '-- none (needed by setup.py to install skills)'}")
        for w in r["warnings"]:
            print(f"warn     {w}")
        for m in r["missing_required"]:
            print(f"MISSING  {m}")
        print("READY" if not r["missing_required"] else "NOT READY -> run: python setup.py")
    return 1 if r["missing_required"] else 0


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        _s.reconfigure(encoding="utf-8")
    sys.exit(main())
