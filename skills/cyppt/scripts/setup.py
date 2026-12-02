"""One-shot environment setup for cyppt. Safe to re-run: it only installs what doctor.py reports missing.

    python setup.py                      # Python packages + companion skills for detected agents
    python setup.py --agents kimi-code-cli claude-code
    python setup.py --skip-skills        # Python packages only

Steps
  1. pip install python-pptx lxml Pillow python-docx pymupdf (into the interpreter running this script)
  2. npx skills add <source> --skill <name> -g -y -a <agents>   for each missing companion skill
     (guizang-ppt-skill, diagram-design, impeccable, and Anthropic's pptx for validate.py)
  3. prints how to get a renderer if neither PowerPoint nor LibreOffice is present
  4. runs doctor.py
"""
import argparse
import os
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
HOME = os.path.expanduser("~")
sys.path.insert(0, HERE)

PIP = ["python-pptx>=1.0", "lxml", "Pillow", "python-docx", "pymupdf"]


def detect_agents():
    """Map installed agent CLIs to `npx skills` agent ids. kimi-code-cli writes ~/.agents/skills,
    which Kimi Code, Codex, Pi, Zed, Warp and others all read."""
    found = []
    probes = [("kimi-code-cli", [".kimi-code", ".kimi"], ["kimi"]), ("claude-code", [".claude"], ["claude"]),
              ("codex", [".codex"], ["codex"]), ("cursor", [".cursor"], ["cursor-agent"]),
              ("gemini-cli", [".gemini"], ["gemini"]), ("opencode", [".config/opencode"], ["opencode"])]
    for agent, dirs, bins in probes:
        if any(os.path.isdir(os.path.join(HOME, d)) for d in dirs) or any(shutil.which(b) for b in bins):
            found.append(agent)
    if "codex" in found and "kimi-code-cli" in found:
        found.remove("codex")  # same directory (~/.agents/skills)
    return found or ["kimi-code-cli"]


def run(cmd):
    print("+", " ".join(cmd), flush=True)
    return subprocess.run(cmd).returncode


def pip_install():
    base = [sys.executable, "-m", "pip", "install", "--disable-pip-version-check", "-q"]
    if run(base + PIP) != 0:
        print("pip failed; retrying with --user")
        return run(base + ["--user"] + PIP)
    return 0


def install_skills(agents):
    from doctor import COMPANIONS, find_skill, guizang_outdated
    npx = shutil.which("npx")
    missing = [(n, src) for n, (_, src) in COMPANIONS.items()
               if not find_skill(n) or (n == "guizang-ppt-skill" and guizang_outdated(find_skill(n)))]
    if not missing:
        print("companion skills: all present")
        return 0
    if not npx:
        print("npx not found. Install Node.js 18+ (https://nodejs.org), then re-run setup.py.\n"
              "Or install each manually by cloning into ~/.agents/skills/<name>:")
        for n, src in missing:
            print(f"  {n}: https://github.com/{src}")
        return 1
    rc = 0
    agent_args = sum((["-a", a] for a in agents), [])
    for name, src in missing:
        rc |= run([npx, "-y", "skills", "add", src, "--skill", name, "-g", "-y"] + agent_args)
    return rc


def renderer_hint():
    from render import has_powerpoint, soffice_path
    if has_powerpoint() or soffice_path():
        return
    print("\nNo slide renderer found. cyppt needs one to look at its own slides:\n"
          "  Windows: Microsoft PowerPoint (best fidelity), or  winget install TheDocumentFoundation.LibreOffice\n"
          "  macOS:   brew install --cask libreoffice\n"
          "  Linux:   sudo apt install libreoffice-impress  (plus fonts-noto-cjk for Chinese)\n")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--agents", nargs="*", default=None, help="npx skills agent ids; default: auto-detect")
    ap.add_argument("--skip-skills", action="store_true")
    ap.add_argument("--self", dest="self_src", default=None,
                    help="also install cyppt itself from this source (repo path or owner/repo)")
    a = ap.parse_args()
    rc = pip_install()
    if not a.skip_skills:
        agents = a.agents or detect_agents()
        print("agents:", ", ".join(agents))
        if a.self_src:
            npx = shutil.which("npx")
            if not npx:
                print("npx not found: install Node.js 18+ first")
                return 1
            rc |= run([npx, "-y", "skills", "add", a.self_src, "--skill", "cyppt", "-g", "-y"]
                      + sum((["-a", x] for x in agents), []))
        rc |= install_skills(agents)
    renderer_hint()
    print()
    rc |= subprocess.run([sys.executable, os.path.join(HERE, "doctor.py")]).returncode
    return rc


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        _s.reconfigure(encoding="utf-8")
    sys.exit(main())
