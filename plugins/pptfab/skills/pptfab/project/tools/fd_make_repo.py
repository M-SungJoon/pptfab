"""Make the GitHub distribution of PPT-Fab: python tools/fd_make_repo.py [repo_dir] [--version X.Y.Z]
Default repo_dir: <Design System>/pptfab-repo (next to field-deck). Builds the same kit as fd_make_kit.py, unpacks it
as the skill folder of a Claude Code plugin, and adds SKILL.md (from tools/kit-agents.md) plus the plugin and
marketplace manifests:

  <repo>/.claude-plugin/marketplace.json
  <repo>/plugins/pptfab/.claude-plugin/plugin.json
  <repo>/plugins/pptfab/skills/pptfab/   <- the kit: SKILL.md, AGENTS.md, GEMINI.md, SETUP.cmd, project/, fonts/, starter
  <repo>/release/pptfab-skill.zip        <- the skill folder zipped for claude.ai upload and GitHub Releases (gitignored)

The skill folder is replaced on every run; README.md, NOTICE.md, LICENSE and .gitignore at the repo root are written
only when missing, so edit them freely. Re-run after every design-system change, then commit and push."""
import json, re, shutil, subprocess, sys, tempfile, zipfile
from datetime import date
from pathlib import Path

TOOLS = Path(__file__).resolve().parent
PROJECT = TOOLS.parent
argv, args, version = sys.argv[1:], [], None
while argv:
    a = argv.pop(0)
    if a == "--version": version = argv.pop(0)
    elif a.startswith("--version="): version = a.split("=", 1)[1]
    else: args.append(a)
REPO = Path(args[0]).resolve() if args else PROJECT.parents[1] / "pptfab-repo"
PLUGIN = REPO / "plugins" / "pptfab"
SKILL = PLUGIN / "skills" / "pptfab"

# keep the version already in plugin.json unless one is given; first run starts from today's date
pj = PLUGIN / ".claude-plugin" / "plugin.json"
if not version:
    version = json.loads(pj.read_text(encoding="utf-8")).get("version") if pj.exists() else None
    version = version or date.today().strftime("%Y.%m.%d").replace(".0", ".")

# 1. the kit, built by fd_make_kit.py into a temp folder, unpacked as the skill folder
tmp = Path(tempfile.mkdtemp(prefix="fd-repo-"))
subprocess.run([sys.executable, str(TOOLS / "fd_make_kit.py"), str(tmp)], check=True)
with zipfile.ZipFile(tmp / "PPT-Fab-Kit.zip") as z: z.extractall(tmp / "x")
# sync instead of rmtree: a synced folder (Google Drive, OneDrive) can lock directories against deletion
src = tmp / "x" / "PPT-Fab-Kit"
SKILL.mkdir(parents=True, exist_ok=True)
shutil.copytree(src, SKILL, dirs_exist_ok=True)
keep = {f.relative_to(src) for f in src.rglob("*")} | {Path("SKILL.md")}
for f in sorted(SKILL.rglob("*"), key=lambda f: len(f.parts), reverse=True):
    if f.relative_to(SKILL) in keep: continue
    try: f.unlink() if f.is_file() else f.rmdir()
    except OSError as e: print(f"could not remove stale {f}: {e}")
shutil.rmtree(tmp, ignore_errors=True)

# 2. SKILL.md = front matter + how the kit sits inside a plugin + kit-agents.md (same procedure as AGENTS.md)
DESCRIPTION = ("피티팹(PPT-Fab) 디자인 시스템으로 보고서형 발표자료(PPTX)를 만든다. 착수보고·주민설명회·사후환경영향조사·"
               "공공사업·내부 보고처럼 근거와 숫자로 설득하는 덱에 쓴다. 사용자가 피티팹, PPT-Fab, PPT Fab, PPTFab, "
               "pptfab, Field Deck을 말하거나 이 스타일로 발표자료·PPT·PPTX·덱·슬라이드를 만들어 달라고 하면 사용한다. "
               "Windows와 PowerPoint 데스크톱에서 python-pptx로 빌드하고 글꼴 포함·PNG/PDF 내보내기까지 한다.")
guide = (TOOLS / "kit-agents.md").read_text(encoding="utf-8")
guide = re.sub(r"^# .*\n", "", guide, count=1)
head = f"""---
name: pptfab
description: {DESCRIPTION}
---

# 피티팹 PPT-Fab

이 스킬 폴더가 곧 **피티팹 키트**입니다. 아래 지침의 `project/…`, `SETUP.cmd`, `fonts/`는 모두 **이 SKILL.md가 있는 폴더**를 기준으로 한 경로입니다. 명령을 실행할 때는 이 폴더의 절대 경로를 붙여 씁니다.

- **필요한 환경:** Windows + PowerPoint 데스크톱 + Python 3.10 이상. 보통 `INSTALL.cmd`로 `%LOCALAPPDATA%\\pptfab`에 설치되어 있고, 설치할 때 Python 패키지와 글꼴도 함께 설치됩니다. 점검(`fd_check_setup.py`)에서 MISSING이 나오면 사용자에게 이 폴더의 `SETUP.cmd` **절대 경로를 알려 주고 직접 더블클릭**하게 합니다(Claude 안에서 실행하지 않습니다).
- **키트 폴더는 읽기 전용으로 다룹니다.** 업데이트(`UPDATE.cmd`)할 때 이 폴더가 통째로 바뀝니다. 덱·빌드 스크립트·그림 같은 결과물은 현재 작업 폴더나 사용자가 정한 폴더에 둡니다.
- **claude.ai(웹·앱)에 업로드해 쓸 때**는 PowerPoint가 없는 리눅스 환경이라 `fd_finish.ps1`(글꼴 포함·PNG·PDF 내보내기)을 돌릴 수 없습니다. python-pptx로 초안 PPTX까지만 만들고, 마무리는 Windows PC에서 하도록 안내합니다.

"""
(SKILL / "SKILL.md").write_text(head + guide, encoding="utf-8")

(SKILL / "VERSION").write_text(version + "\n", encoding="utf-8")

# repo root: the installer launcher (latest GitHub release) and pointers for agents opened at the root
KITREL = r"plugins\pptfab\skills\pptfab"
for cmd, extra, what in (("INSTALL.cmd", "", "installs the latest GitHub release"),):
    (REPO / cmd).write_bytes(
        f'@echo off\r\nrem PPT-Fab {what}.\r\n'
        f'powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0{KITREL}\\project\\tools\\fd_install.ps1"{extra} %*\r\n'.encode())
for name in ("AGENTS.md", "GEMINI.md"):
    (REPO / name).write_text(
        "# 피티팹 PPT-Fab 저장소\n\n"
        f"이 저장소의 키트와 지침은 `plugins/pptfab/skills/pptfab/`에 있습니다. 피티팹 · PPT-Fab으로 발표자료를 만들 때는 "
        f"`plugins/pptfab/skills/pptfab/{name}`를 읽고 따르며, 그 지침의 `project/…` 경로는 `plugins/pptfab/skills/pptfab/` 기준입니다.\n\n"
        "여러 프로젝트에서 쓰려면 이 폴더를 열지 말고 `INSTALL.cmd`로 설치하세요(README 참고).\n", encoding="utf-8")

# 3. manifests
pj.parent.mkdir(parents=True, exist_ok=True)
pj.write_text(json.dumps({
    "name": "pptfab",
    "version": version,
    "description": "피티팹(PPT-Fab) — 보고서형 PPTX 디자인 시스템과 빌드 도구(브랜드북·토큰·컴포넌트·표지 디자인 17종·글꼴)",
    "author": {"name": "SJ"},
    "homepage": "https://github.com/M-SungJoon/pptfab",
    "repository": "https://github.com/M-SungJoon/pptfab",
    "license": "MIT",
    "keywords": ["pptx", "powerpoint", "design-system", "presentation", "korean"],
}, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
mp = REPO / ".claude-plugin" / "marketplace.json"
owner = json.loads(mp.read_text(encoding="utf-8")).get("owner") if mp.exists() else None
mp.parent.mkdir(parents=True, exist_ok=True)
mp.write_text(json.dumps({
    "name": "pptfab",
    "owner": owner or {"name": "SJ"},
    "metadata": {"description": "피티팹(PPT-Fab) 디자인 시스템 배포 저장소"},
    "plugins": [{"name": "pptfab", "source": "./plugins/pptfab", "version": version,
                 "description": "보고서형 PPTX를 피티팹 규칙으로 만드는 스킬과 도구"}],
}, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

# 4. claude.ai upload / GitHub Releases zip: one top folder 'pptfab' holding SKILL.md
rel = REPO / "release"; rel.mkdir(exist_ok=True)
zp = rel / "pptfab-skill.zip"
if zp.exists(): zp.unlink()
with zipfile.ZipFile(zp, "w", zipfile.ZIP_DEFLATED) as z:
    for f in sorted(SKILL.rglob("*")):
        if f.is_file(): z.write(f, Path("pptfab") / f.relative_to(SKILL))

# 5. repo-root files, only when missing (hand-maintained after the first run)
TEMPLATES = TOOLS / "repo-template"
for name in ("README.md", "NOTICE.md", "LICENSE", ".gitignore"):
    if not (REPO / name).exists() and (TEMPLATES / name).exists():
        shutil.copy2(TEMPLATES / name, REPO / name)

size = sum(f.stat().st_size for f in SKILL.rglob("*") if f.is_file()) / 1e6
big = [f for f in REPO.rglob("*") if f.is_file() and ".git" not in f.parts and "release" not in f.parts and f.stat().st_size > 50e6]
print(f"repo: {REPO}\nversion {version} · skill {size:.1f} MB · release zip {zp.stat().st_size / 1e6:.1f} MB")
if big: print("WARNING files over 50 MB (GitHub warns at 50 MB, refuses 100 MB):", *big, sep="\n  ")
