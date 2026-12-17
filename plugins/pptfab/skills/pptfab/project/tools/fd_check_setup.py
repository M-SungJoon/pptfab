"""PPT-Fab setup check - run on a new PC: python tools/fd_check_setup.py
Checks what the PPTX tools need (brand book §11): Python packages, the desktop fonts of the three font sets,
PowerPoint desktop (for fd_finish.ps1), theme and sample images, and (optional) the gpt-image skill.
Prints OK / MISSING / OPTIONAL with the fix. Only MISSING items make the exit code 1.
Most fixes are one step: double-click SETUP.cmd in the kit folder (it installs what can be installed)."""
import importlib, os, shutil, sys
from pathlib import Path

# a Korean Windows console pipe is cp949: never crash on a character it cannot show
for s in (sys.stdout, sys.stderr):
    try: s.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError): pass

TOOLS = Path(__file__).resolve().parent
PROJECT = TOOLS.parent
ROOT = PROJECT.parent
SETUP = "double-click SETUP.cmd in the kit folder (or run it in your own PowerShell)"
bad = 0
def row(ok, what, fix="", optional=False):
    global bad
    if not ok and not optional: bad += 1
    tag = "  OK       " if ok else ("  OPTIONAL " if optional else "  MISSING  ")
    print(tag + what + ("" if ok or not fix else "\n             -> " + fix))

print("피티팹 PPT-Fab setup check\n")
print("[Python]")
row(sys.version_info >= (3, 9), f"Python {sys.version.split()[0]} (3.9 or newer)", SETUP)
for mod, pkg in (("pptx", "python-pptx"), ("lxml", "lxml"), ("PIL", "pillow"), ("numpy", "numpy")):
    try: importlib.import_module(mod); row(True, pkg)
    except ImportError: row(False, pkg, "pip install -r project/tools/requirements.txt  (SETUP.cmd does this)")

sys.path.insert(0, str(TOOLS))
import fd_presets as FP
dirs = [Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts", Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "Windows" / "Fonts"]
have = {f.name.lower() for d in dirs if d.is_dir() for f in d.iterdir()}
have_stem = {Path(n).stem for n in have}
print("\n[Fonts - installed in Windows]")
for fid, files in FP.FONT_FILES.items():
    miss = [f for f in files if f.lower() not in have and Path(f).stem.lower() not in have_stem]
    need = fid == "pretendard" or fid == FP.FONT_ID          # Pretendard always (bullet glyphs); others when chosen
    row(not miss, f"{FP.FONTS[fid][0]} ({len(files) - len(miss)}/{len(files)} files)" + ("" if need else " - only for FD_FONT=" + fid),
        SETUP + (" - missing: " + ", ".join(miss) if miss else ""), optional=not need)

print("\n[PowerPoint desktop - fd_finish.ps1 places icons/CI and exports PNG + PDF]")
ok = False
if sys.platform == "win32":
    try:
        import winreg; winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"PowerPoint.Application")); ok = True
    except OSError: pass
row(ok, "PowerPoint.Application (Windows)", "install Microsoft PowerPoint desktop; Mac and web PowerPoint cannot run fd_finish.ps1")

print("\n[Images]")
try:
    import fd_master as FM
    for th in ("general", "road", "estate"):
        try: row(True, f"theme '{th}' in {FM.forest_theme_dir(th)}")
        except FileNotFoundError: row(False, f"theme '{th}'", "use the PPT-Fab kit (images in project/assets/Themes), or ask its owner for a new kit")
except ImportError as e:
    row(False, f"fd_master import ({e})", "fix the Python packages above first")
for n in ("cover-river-valley", "concept-industrial-site"):
    p = [ROOT / "images" / f"{n}-1920.jpg", PROJECT / "assets" / "Images" / f"{n}.jpg"]
    row(any(x.exists() for x in p), f"sample image {n}", "only the starter deck needs it; copy it to project/assets/Images")

print("\n[Image generation - optional: new themes and body images (§8-1)]")
skill = Path.home() / ".claude" / "skills" / "gpt-image" / "SKILL.md"
row(skill.exists(), "gpt-image skill for Claude Code", "run SETUP.cmd and answer Y to gpt-image (needs a paid ChatGPT plan)", optional=True)
row(bool(shutil.which("codex")), "Codex CLI", "SETUP.cmd installs it with the gpt-image skill", optional=True)

print("\n" + ("All set - build with: python project/tools/fd_build_starter.py" if not bad else f"{bad} item(s) missing - fix them, then run this again."))
sys.exit(1 if bad else 0)
