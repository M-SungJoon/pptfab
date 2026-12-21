"""PPT-Fab — once-a-day update check (brand book §10 step 0, kit-agents.md §2).

    python project/tools/fd_update_check.py          # prints a notice only when GitHub has a newer release
    python project/tools/fd_update_check.py --open   # opens the kit folder in Explorer with UPDATE.cmd selected

The kit's own version is the VERSION file at the kit root (written by fd_make_repo.py). The latest version is the
tag of the newest GitHub release (not the newest commit), so a push without a release changes nothing.
The check runs at most once a day: the date is kept in ~/.pptfab/update-check.json, outside the kit folder because
UPDATE.cmd replaces that folder. No VERSION file (a hand-copied kit), no network, a timeout (3 s) or any other error:
it prints nothing and exits 0 — deck work never waits on it.
The AI never runs UPDATE.cmd itself: inside an AI app the install could land in the app's private AppData, where
other apps and PowerPoint cannot see the kit. --open only shows the user the file to double-click.

Testing: --force (ignore today's stamp), --latest X.Y.Z (pretend GitHub said X.Y.Z; nothing is fetched).
"""
import json, subprocess, sys, urllib.request
from datetime import date
from pathlib import Path

REPO = "M-SungJoon/pptfab"
API = f"https://api.github.com/repos/{REPO}/releases/latest"
KIT = Path(__file__).resolve().parents[2]                      # tools -> project -> kit root
STAMP = Path.home() / ".pptfab" / "update-check.json"

def ver(s):
    try: return tuple(int(p) for p in s.strip().lstrip("vV").split("."))
    except (ValueError, AttributeError): return None

def current():
    f = KIT / "VERSION"
    return f.read_text(encoding="utf-8").strip() if f.exists() else None

def latest():
    req = urllib.request.Request(API, headers={"User-Agent": "pptfab-update-check", "Accept": "application/vnd.github+json"})
    with urllib.request.urlopen(req, timeout=3) as r:
        return json.load(r).get("tag_name", "").lstrip("vV")

def open_folder():
    upd = KIT / "UPDATE.cmd"
    if sys.platform != "win32":
        print(f"업데이트 파일: {upd}"); return
    target = f'/select,"{upd}"' if upd.exists() else f'"{KIT}"'
    subprocess.Popen(f"explorer.exe {target}")
    print(f"탐색기에서 키트 폴더를 열었습니다: {KIT}")
    print("선택된 UPDATE.cmd를 직접 더블클릭하세요. 끝나면 AI 앱을 새 세션으로 다시 시작하세요.")

def main(argv):
    if "--open" in argv: open_folder(); return
    force = "--force" in argv
    fake = argv[argv.index("--latest") + 1] if "--latest" in argv and argv.index("--latest") + 1 < len(argv) else None
    cur = current()
    if not cur or not ver(cur): return
    today = date.today().isoformat()
    try: seen = json.loads(STAMP.read_text(encoding="utf-8"))
    except (OSError, ValueError): seen = {}
    if not force and seen.get("date") == today: return
    try: new = fake or latest()
    except Exception: return                                  # offline, blocked, rate-limited: try again tomorrow
    try:
        STAMP.parent.mkdir(parents=True, exist_ok=True)
        STAMP.write_text(json.dumps({"date": today, "current": cur, "latest": new}), encoding="utf-8")
    except OSError: pass
    if ver(new) and ver(new) > ver(cur):
        print(f"피티팹(PPT-Fab) 새 버전 {new}이(가) 있습니다 (현재 {cur}).")
        print(f"업데이트: 탐색기에서 {KIT / 'UPDATE.cmd'} 를 더블클릭 (AI 앱 안에서 실행하지 않음).")
        print(f"폴더 열기: python \"{Path(__file__).resolve()}\" --open")

if __name__ == "__main__":
    try: main(sys.argv[1:])
    except Exception: pass
