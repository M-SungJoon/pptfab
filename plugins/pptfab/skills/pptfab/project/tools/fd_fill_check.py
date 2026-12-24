"""PPT-Fab — bottom-fill check for a finished PPTX.

Rule (brand book §7-2): on every content slide the body must reach the bottom of the body zone.
  body zone bottom = 640px when the slide has a key-message bar (bar top 656 - 16)
                   = 672px otherwise (footer line 690 - 18)
  allowed empty band = 24px.  Anything larger is a FAIL and the slide must be reworked.

Slides are judged by their layout (brand book §2-1): '본문' → zone 672, '본문 + 키 메시지' → zone 640, every
other layout (표지 · 표지 사진 · 목차 · 간지) is skipped. Decks built without masters fall back to the old shape test
(header tag at x=48,y=26; a full-width shape at y >= 650 is the bar).

Layouts (brand book §2-2): the builder writes "PPT-Fab layout=<id>" in the file's keywords; the zone bottoms and the
header line then come from fd_presets.LAYOUT_BOX (e.g. glass 608/672, editorial 610/670, geometric 642/672).

What counts as content: every slide shape below the header (y >= 120) except placeholders (title, message) and
shapes at y >= 650. A small caption line (<= 20px high, runs <= 10.5pt) attached to a figure is ignored.

Also reports the largest vertical gap between content blocks (WARN > 56px): a slide that
"fills" the zone only by pushing one element to the bottom still reads as empty.

usage:  python fd_fill_check.py deck.pptx [--json]
exit code 1 when any slide fails.
"""
import sys, json, re
from pathlib import Path
from pptx import Presentation
sys.path.insert(0, str(Path(__file__).resolve().parent))
from fd_presets import LAYOUT_BOX

EMU = 9525
TOL, GAP_WARN = 24, 56


def px(v): return (v or 0) / EMU


def is_caption(sh, cap=10.5):
    if not sh.has_text_frame or px(sh.height) > 20 or px(sh.width) < 200: return False
    sizes = [r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size]
    return bool(sizes) and max(sizes) <= cap


def check(path):
    prs = Presentation(path)
    W = px(prs.slide_width)
    m = re.search(r"PPT-Fab layout=(\w+)", prs.core_properties.keywords or "")
    _, _, top, zkey, zplain = LAYOUT_BOX.get(m.group(1) if m else "default", LAYOUT_BOX["default"])
    head = min(120, top - 10)
    cap = 12 if "size=large" in (prs.core_properties.keywords or "") else 10.5      # caption size (FD_SIZE)
    out = []
    for i, s in enumerate(prs.slides, 1):
        shapes = [sh for sh in s.shapes if not sh.is_placeholder]
        lay = s.slide_layout.name
        if lay in ("본문", "본문 + 키 메시지"):
            bar = lay == "본문 + 키 메시지"
        elif any(abs(px(sh.left) - 48) < 2 and abs(px(sh.top) - 26) < 2 for sh in shapes):     # deck without masters
            bar = any(px(sh.top) >= 650 and px(sh.width) >= W - 2 for sh in shapes)
        else:
            out.append(dict(slide=i, status="skip", reason=f"layout '{lay}'")); continue
        zone = zkey if bar else zplain
        boxes, caps = [], []
        for sh in shapes:
            t, b = px(sh.top), px(sh.top) + px(sh.height)
            if t < head or t >= 650: continue
            if is_caption(sh, cap): continue
            boxes.append((t, b))
        if not boxes:
            out.append(dict(slide=i, status="FAIL", zone=zone, bottom=None, empty=zone - top)); continue
        bottom = max(b for _, b in boxes)
        empty = round(zone - bottom)
        # largest vertical gap between content blocks (merge overlapping spans)
        spans = sorted(boxes); merged = [list(spans[0])]
        for t, b in spans[1:]:
            if t <= merged[-1][1] + 1: merged[-1][1] = max(merged[-1][1], b)
            else: merged.append([t, b])
        gaps = [round(merged[k + 1][0] - merged[k][1]) for k in range(len(merged) - 1)]
        big = max(gaps) if gaps else 0
        status = "FAIL" if empty > TOL else ("WARN" if big > GAP_WARN else "ok")
        out.append(dict(slide=i, status=status, zone=zone, bottom=round(bottom), empty=empty, largest_gap=big))
    return out


if __name__ == "__main__":
    res = check(sys.argv[1])
    if "--json" in sys.argv: print(json.dumps(res, ensure_ascii=False, indent=1))
    else:
        for r in res:
            if r["status"] == "skip": print(f"slide {r['slide']:>2}  skip   {r['reason']}")
            else: print(f"slide {r['slide']:>2}  {r['status']:<4}  body ends {r['bottom']}px / zone {r['zone']}px  -> empty {r['empty']}px, largest gap {r.get('largest_gap', 0)}px")
    sys.exit(1 if any(r["status"] == "FAIL" for r in res) else 0)
