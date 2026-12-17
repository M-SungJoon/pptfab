"""Bottom-fill check for HTML previews. Needs: pip install playwright (uses the installed Edge). Run tools/fd_preview.py first (it writes _shots/<Name>.html).
Usage: python tools/fd_html_fill.py [ComponentName ...]
"""
import glob, os, re, subprocess, sys
from pathlib import Path
P = str(Path(__file__).resolve().parent.parent / "components")
import tempfile
os.chdir(Path(tempfile.gettempdir()) / "fd_shots")
edge = r"C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe"
FILL_JS = "() => { (() => {" + "const s=document.querySelector('.fd-slide');if(!s||!s.querySelector('.fd-header')){document.body.setAttribute('data-fill','skip');return}\nconst R=s.getBoundingClientRect();const bar=s.querySelector('.fd-bar');let zone=bar?640:672;\nconst cap=[...s.querySelectorAll('.fd-source,.src,.fd-src')].map(e=>e.getBoundingClientRect().top-R.top).filter(t=>t>=zone-60);if(cap.length)zone=Math.min(zone,Math.min(...cap)-12);\nlet b=0;for(const e of s.querySelectorAll('*')){if(e.closest('.fd-header,.fd-foot,.fd-bar,.fd-source,.src,.fd-src'))continue;const r=e.getBoundingClientRect();if(!r.width||!r.height)continue;const t=r.top-R.top;if(t<120)continue;if(getComputedStyle(e).position==='absolute'&&e.children.length&&r.height>400)continue;b=Math.max(b,r.bottom-R.top)}\ndocument.body.setAttribute('data-fill',Math.round(zone)+':'+Math.round(b))" + "})(); return document.body.getAttribute('data-fill') }"
names = sys.argv[1:] or sorted(os.path.basename(os.path.dirname(p)) for p in glob.glob(P + "/*/preview.html"))
from playwright.sync_api import sync_playwright   # uses installed Edge (channel msedge), no browser download
with sync_playwright() as pw:
    br = pw.chromium.launch(channel="msedge")
    pg = br.new_page(viewport={"width": 1280, "height": 720})
    for n in names:
        if not os.path.exists(f"shots/{n}.html"): print(f"{n:<16} not rendered - run tools/fd_preview.py {n}"); continue
        pg.goto("file:///" + os.path.abspath(f"shots/{n}.html").replace("\\", "/")); pg.wait_for_timeout(400)
        v = pg.evaluate(FILL_JS) or "?"
        if ":" in v:
            z, b = map(int, v.split(":")); e = z - b
            print(f"{n:<16} {'FAIL' if e > 24 else 'ok':<4} zone {z} body {b} empty {e}")
        else: print(f"{n:<16} {v}")
    br.close()
