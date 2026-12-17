"""Make the PPT-Fab kit for another PC: python tools/fd_make_kit.py [out_dir]
Writes <out_dir>/PPT-Fab-Kit.zip (default out_dir: field-deck/dist). The kit is assembled in a temp folder, so a
synced folder (Google Drive, OneDrive) holding the old kit never blocks the rebuild.
The kit = project/ (brand book, tokens, components, tools, icons, fonts) + the published theme and sample
images copied into project/assets/Themes|Images + the starter PPTX/PDF. Share the zip yourself (Drive, mail);
the recipient follows brand book §11.
AGENTS.md / GEMINI.md (from tools/kit-agents.md) let Codex and Gemini/Antigravity follow the same procedure. Rebuild the kit after every design-system change."""
import json, shutil, sys, tempfile
from pathlib import Path

TOOLS = Path(__file__).resolve().parent
PROJECT = TOOLS.parent
ROOT = PROJECT.parent
OUT = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else ROOT / "dist"
OUT.mkdir(parents=True, exist_ok=True)
TMP = Path(tempfile.mkdtemp(prefix="fd-kit-"))
KIT = TMP / "PPT-Fab-Kit"
shutil.copytree(PROJECT, KIT / "project", ignore=shutil.ignore_patterns("__pycache__", "*.pyc", "*.icons.json", "*.logo.json", "repo-template"))

# images the published system lists (design-system.json asset groups), from the authoring folder
ds = json.load(open(PROJECT / "design-system.json", encoding="utf-8"))
n = 0
for group, sub, alt in (("Themes", "themes", "{}"), ("Images", "", "{}-1920")):
    for name in ds["assetGroups"].get(group, {}).get("files", {}):
        stem = Path(name).stem
        src = None
        for cand in (ROOT / "images" / sub / (alt.format(stem) + ".jpg"), ROOT / "images" / sub / name):
            if cand.exists(): src = cand; break
        if not src: sys.exit(f"missing image for {group}/{name} under {ROOT / 'images'}")
        shutil.copy2(src, KIT / "project" / "assets" / group / name); n += 1
for f in ("PPT-Fab-Starter.pptx", "PPT-Fab-Starter.pdf"):
    if (ROOT / f).exists(): shutil.copy2(ROOT / f, KIT / f)

# desktop fonts of the three font sets (all SIL OFL 1.1; licence texts in project/fonts/licenses), from this PC's
# Windows font folders, so SETUP.cmd can install the missing ones on the new PC
import os
sys.path.insert(0, str(TOOLS))
import fd_presets as FP
font_dirs = [Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "Windows" / "Fonts", Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"]
nf = 0
for fid, files in FP.FONT_FILES.items():
    dst = KIT / "fonts" / fid
    dst.mkdir(parents=True, exist_ok=True)
    for name in files:
        src = next((d / name for d in font_dirs if (d / name).exists()), None)
        if not src: sys.exit(f"font file {name} is not installed on this PC - install it, then make the kit again")
        shutil.copy2(src, dst / name); nf += 1
    lic = PROJECT / "fonts" / "licenses" / f"{files[0].split('-')[0].replace('.ttf', '')}-OFL.txt"
    if lic.exists(): shutil.copy2(lic, dst / "OFL.txt")

(KIT / "SETUP.cmd").write_bytes(
    b'@echo off\r\nrem PPT-Fab setup: Python packages, fonts, optional gpt-image skill, then the setup check.\r\n'
    b'powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0project\\tools\\fd_setup.ps1" %*\r\n')
(KIT / "START-HERE.txt").write_text(
    "피티팹 PPT-Fab 키트 (국문 '피티팹', 영문 'PPT-Fab' — 어느 이름으로 불러도 됩니다)\n\n"
    "1. PowerPoint 데스크톱이 있는 Windows PC인지 확인합니다.\n"
    "2. 이 폴더의 SETUP.cmd를 더블클릭합니다 (Claude 앱 안에서 실행하지 말고 직접).\n"
    "   Python·패키지·글꼴(Pretendard·Freesentation·나눔고딕)을 설치하고, gpt-image 스킬 설치 여부를 묻고, 점검까지 합니다.\n"
    "3. 점검 결과에 MISSING이 없으면, Claude Code에서 이 폴더를 열고:\n"
    "   project/README.md를 읽고 피티팹(PPT-Fab)으로 덱을 만들어 줘\n\n"
    "Codex(ChatGPT) · Antigravity(Gemini)에서도 같은 방법으로 씁니다. 이 폴더를 열면 AGENTS.md / GEMINI.md의 지침을 읽습니다.\n"
    "   자동으로 읽지 않으면 이렇게 요청합니다: AGENTS.md와 project/README.md를 읽고 피티팹(PPT-Fab)으로 덱을 만들어 줘\n\n"
    "자세한 설명: project/README.md §11 (다른 PC에서 쓰기)\n", encoding="utf-8-sig")
# instructions for other coding agents (Codex reads AGENTS.md, Gemini / Antigravity read GEMINI.md): one source, two names
guide = (TOOLS / "kit-agents.md").read_text(encoding="utf-8")
for name, tool in (("AGENTS.md", "Codex 등 AGENTS.md를 읽는 AI"), ("GEMINI.md", "Gemini · Antigravity")):
    (KIT / name).write_text(f"<!-- {tool}용. 원본: project/tools/kit-agents.md (AGENTS.md와 GEMINI.md는 같은 내용) -->\n" + guide, encoding="utf-8")
z = shutil.make_archive(str(TMP / "PPT-Fab-Kit"), "zip", TMP, "PPT-Fab-Kit")
dst = OUT / "PPT-Fab-Kit.zip"; shutil.copyfile(z, dst); shutil.rmtree(TMP, ignore_errors=True)
print(f"zip: {dst} ({dst.stat().st_size / 1e6:.1f} MB), {n} images, {nf} font files")
