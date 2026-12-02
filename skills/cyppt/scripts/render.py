"""Render slides to PNG for visual QA, plus a contact sheet.

    python render.py deck.pptx outdir [--only 3,5,9] [--width 1600] [--sheet] [--engine auto|powerpoint|libreoffice]

Engines:
  powerpoint   Windows + Microsoft PowerPoint, via COM (render_powerpoint.ps1). Most faithful: same
               font metrics and line breaking your audience will see. Opens the file read-only and
               closes only the presentation it opened.
  libreoffice  soffice -> PDF -> PNG with PyMuPDF. Works everywhere, but CJK line breaks and
               font widths can differ from PowerPoint, so treat near-overflow as "check in PowerPoint".
Output files: outdir/s01.png, s02.png ... and outdir/sheet.png with --sheet.
"""
import argparse
import glob
import os
import platform
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))


def has_powerpoint():
    if platform.system() != "Windows":
        return False
    try:
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"PowerPoint.Application"))
        return True
    except OSError:
        return False


def soffice_path():
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if os.path.exists(p):
            return p
    return None


def render_powerpoint(pptx, outdir, width, only):
    ps = shutil.which("pwsh") or shutil.which("powershell")
    cmd = [ps, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", os.path.join(HERE, "render_powerpoint.ps1"),
           "-Pptx", os.path.abspath(pptx), "-OutDir", os.path.abspath(outdir), "-Width", str(width)]
    if only:
        cmd += ["-Only", ",".join(map(str, only))]
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode != 0:
        raise RuntimeError(r.stderr or r.stdout)


def render_libreoffice(pptx, outdir, width, only):
    import fitz  # PyMuPDF
    so = soffice_path()
    if not so:
        raise RuntimeError("LibreOffice not found (install it, or use Windows + PowerPoint)")
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run([so, "--headless", "--convert-to", "pdf", "--outdir", tmp, os.path.abspath(pptx)],
                       check=True, capture_output=True, timeout=300)
        pdf = glob.glob(os.path.join(tmp, "*.pdf"))[0]
        doc = fitz.open(pdf)
        for i, page in enumerate(doc, 1):
            if only and i not in only:
                continue
            zoom = width / page.rect.width
            page.get_pixmap(matrix=fitz.Matrix(zoom, zoom)).save(os.path.join(outdir, f"s{i:02d}.png"))


def contact_sheet(outdir, cols=4, thumb=480):
    from PIL import Image, ImageDraw
    files = sorted(glob.glob(os.path.join(outdir, "s[0-9][0-9].png")))
    if not files:
        return None
    ims = [Image.open(f) for f in files]
    w = thumb
    h = int(ims[0].height * w / ims[0].width)
    rows = (len(ims) + cols - 1) // cols
    pad = 16
    sheet = Image.new("RGB", (cols * (w + pad) + pad, rows * (h + pad + 22) + pad), "white")
    d = ImageDraw.Draw(sheet)
    for k, (f, im) in enumerate(zip(files, ims)):
        x = pad + (k % cols) * (w + pad)
        y = pad + (k // cols) * (h + pad + 22)
        sheet.paste(im.convert("RGB").resize((w, h)), (x, y + 22))
        d.rectangle([x, y + 22, x + w - 1, y + 22 + h - 1], outline="#cccccc")
        d.text((x, y + 4), os.path.basename(f), fill="#333333")
    p = os.path.join(outdir, "sheet.png")
    sheet.save(p)
    return p


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("outdir")
    ap.add_argument("--only", default="")
    ap.add_argument("--width", type=int, default=1600)
    ap.add_argument("--sheet", action="store_true")
    ap.add_argument("--engine", default="auto", choices=["auto", "powerpoint", "libreoffice"])
    a = ap.parse_args()
    os.makedirs(a.outdir, exist_ok=True)
    only = [int(x) for x in a.only.split(",") if x.strip()]
    engine = a.engine
    if engine == "auto":
        engine = "powerpoint" if has_powerpoint() else "libreoffice"
    (render_powerpoint if engine == "powerpoint" else render_libreoffice)(a.pptx, a.outdir, a.width, only)
    print(f"engine={engine}")
    for f in sorted(glob.glob(os.path.join(a.outdir, "s[0-9][0-9].png"))):
        print(f)
    if a.sheet:
        print(contact_sheet(a.outdir))


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        _s.reconfigure(encoding="utf-8")
    sys.exit(main())
