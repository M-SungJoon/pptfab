"""PPT-Fab text size (brand book §3-3) — FD_SIZE=small | large, chosen together with the font.

small = the brand-book sizes (body 14pt). large = body-slide text one step up (body 16pt, small 14pt, caption 12pt).
Nothing to call: fd_master.new() runs grow() inside prs.save(), after every block and fd_layouts.fit_body() are done.

Boxes never move. Each group of like boxes on a slide (same width, height and sizes; a whole table) grows by the
largest step that still fits, so siblings stay equal and nothing overflows. Boxes that could not grow the full step are
printed: enlarge them or shorten the text. Only the body layouts change; text of 20pt and up (titles, KPI numbers), the
cover, agenda, divider, header and page number keep their size.
"""
import os
from functools import lru_cache
from pathlib import Path
from PIL import ImageFont
from pptx.oxml.ns import qn

import fd_presets as FP

TOP_PT = 20                                   # text this big or bigger stays as it is
BODY = ("본문", "본문 + 키 메시지")
PXPT = 0.75
_DIRS = [Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "Windows" / "Fonts",
         Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts",
         *(Path(__file__).resolve().parents[2] / "fonts" / k for k in FP.FONT_FILES)]
_FILES = {"Pretendard": "Pretendard-Regular", "Pretendard Medium": "Pretendard-Medium", "Pretendard SemiBold": "Pretendard-SemiBold",
          "Pretendard ExtraBold": "Pretendard-ExtraBold", "Freesentation 4 Regular": "Freesentation-4Regular",
          "Freesentation 5 Medium": "Freesentation-5Medium", "Freesentation 6 SemiBold": "Freesentation-6SemiBold",
          "Freesentation 7 Bold": "Freesentation-7Bold", "Freesentation 8 ExtraBold": "Freesentation-8ExtraBold",
          "NanumGothic": "NanumGothic", "NanumGothicExtraBold": "NanumGothicExtraBold"}
_BOLD = {"Pretendard": "Pretendard-Bold", "NanumGothic": "NanumGothicBold"}


@lru_cache(None)
def _font(face, bold):
    """Font at 100pt for measuring; None when the file is not installed (then widths are estimated)."""
    stem = (_BOLD.get(face) if bold else None) or _FILES.get(face)
    p = next((d / f"{stem}.ttf" for d in _DIRS if (d / f"{stem}.ttf").exists()), None) if stem else None
    return ImageFont.truetype(str(p), 100) if p else None


@lru_cache(None)
def _width(t, face, bold):
    f = _font(face, bold)
    return f.getlength(t) / 100 if f else sum(.95 if ord(c) > 0x2E80 else .58 for c in t)


@lru_cache(None)
def _line(face, bold):
    f = _font(face, bold)
    return max(1.17, sum(f.getmetrics()) / 100) if f else 1.2


def scaled(pt, f):
    return pt if pt >= TOP_PT else max(pt, round(pt * f * 2) / 2)


class Box:
    """One text body (shape or table cell) with its paragraphs, resolved to (text, pt, face, bold, spacing) runs."""
    def __init__(self, body, w, h, dflt=(14, FP.WEIGHT[500][0], False)):
        bp = body.find(qn("a:bodyPr")); m = lambda k, d: int(bp.get(k, d)) / 12700 if bp is not None else d / 12700
        self.body, self.w, self.h, self.paras, self.runs = body, w - m("lIns", 91440) - m("rIns", 91440), h - m("tIns", 45720) - m("bIns", 45720), [], []
        ls = body.find(qn("a:lstStyle"))
        for p in body.findall(qn("a:p")):
            pPr = p.find(qn("a:pPr"))
            lv = ls.find(qn(f"a:lvl{int(pPr.get('lvl', 0)) + 1 if pPr is not None else 1}pPr")) if ls is not None else None
            dr = lv.find(qn("a:defRPr")) if lv is not None else None
            def att(k):
                for e in (pPr, lv):
                    if e is not None and e.get(k) is not None: return int(e.get(k)) / 12700
                return 0
            def pct(tag, d):
                for e in (pPr, lv):
                    x = e.find(f"{qn('a:' + tag)}/{qn('a:spcPct')}") if e is not None else None
                    if x is not None: return int(x.get("val")) / 100000
                return d
            def pts(tag):
                for e in (pPr, lv):
                    x = e.find(f"{qn('a:' + tag)}/{qn('a:spcPts')}") if e is not None else None
                    if x is not None: return int(x.get("val")) / 100
                return 0
            runs = []
            for r in p:
                if r.tag == qn("a:br"): runs.append(None); continue
                t = r.find(qn("a:t"))
                if t is None or not t.text: continue
                rp = r.find(qn("a:rPr"))
                def pick(k, d):
                    for e in (rp, dr):
                        if e is not None and e.get(k) is not None: return e.get(k)
                    return d
                face = next((e.find(qn("a:latin")).get("typeface") for e in (rp, dr) if e is not None and e.find(qn("a:latin")) is not None), dflt[1])
                run = (t.text, int(pick("sz", dflt[0] * 100)) / 100, face, pick("b", "1" if dflt[2] else "0") == "1", int(pick("spc", 0)) / 100)
                runs.append(run); self.runs.append(run)
            self.paras.append((runs, att("marL"), pct("lnSpc", 1.0), pts("spcBef") + pts("spcAft")))

    def measure(self, f):
        """(lines, height pt, longest word fits, lines per paragraph, widest line pt) at step f, breaking at spaces."""
        lines, height, ok, per, wide = 0, 0, True, [], 0
        for runs, ind, sp, gap in self.paras:
            avail, x, n, big = (self.w - ind) * .97, 0, 1, 0
            word = 0
            for r in runs:
                if r is None: x = word = 0; n += 1; continue
                t, pt, face, b, spc = r; pt = scaled(pt, f); big = max(big, pt * _line(face, b))
                for k, tok in enumerate(t.split(" ")):
                    if k: x += word + _width(" ", face, b) * pt; word = 0
                    word += _width(tok, face, b) * pt + spc * len(tok)
                    if x and x + word > avail: x = 0; n += 1
                    wide = max(wide, ind + x + word)
                    if word > avail + .5: ok = False
            per.append(n); lines += n; height += n * (big or 14 * 1.2) * sp + gap
        return lines, height, ok, per, wide

    def fits(self, f, room=None, one_line=True, side=None):
        l0, h0, ok0, p0, w0 = self.measure(1); l1, h1, ok1, p1, w1 = self.measure(f)
        if ok0 and not ok1: return False
        if side is not None and w1 > max(side, w0): return False                # would touch what stands to its right
        if one_line and len(self.paras) == 1 and l1 > l0: return False     # a label never gains a line, nor does a heading
        if any(b > a and max((r[1] for r in q[0] if r), default=0) >= 16 for a, b, q in zip(p0, p1, self.paras)): return False
        if l1 == 1: h1 /= max(1, self.paras[0][2])                             # one line: extra leading is only air
        return h1 <= max(self.h, room or 0) + 1

    def apply(self, f, dflt=None):
        for tag in ("a:rPr", "a:defRPr", "a:endParaRPr"):
            for e in self.body.iter(qn(tag)):
                if e.get("sz"): e.set("sz", str(int(scaled(int(e.get("sz")) / 100, f) * 100)))
                elif dflt and tag == "a:rPr": e.set("sz", str(int(scaled(dflt, f) * 100)))


def _steps(full): return [full, 1 + (full - 1) * .5]          # full step, then half a step, else unchanged


def _room(sh, shapes):
    """Height (pt) an unfilled, top-anchored text box may use: down to the next shape below it or the edge of its card."""
    sp = sh._element.spPr
    bp = sh._element.txBody.find(qn("a:bodyPr"))
    if sh._element.find(f".//{qn('p:cNvSpPr')}[@txBox='1']") is None or sp.find(qn("a:solidFill")) is not None or bp.get("anchor", "t") != "t":
        return 0
    x0, x1, t, b = sh.left, sh.left + sh.width, sh.top, sh.top + sh.height
    lim = 650 * 9525
    for o in shapes:
        if o is sh or o.is_placeholder or o.left >= x1 or o.left + o.width <= x0: continue
        ot, ob = o.top, o.top + o.height
        if ot >= b - 9525: lim = min(lim, ot - 3 * 9525)
        elif ot <= t and ob >= b: lim = min(lim, ob - 8 * 9525)     # the card it sits on
        elif ot > t: return 0                                       # something already overlaps it: leave the box alone
    return max(0, (lim - t) / 12700)


def _side(sh, shapes):
    """Width (pt) a left-aligned text box may fill before it comes within 8px of the next shape on its right."""
    pPr = sh._element.txBody.find(qn("a:p")).find(qn("a:pPr"))
    if sh._element.find(f".//{qn('p:cNvSpPr')}[@txBox='1']") is None or (pPr is not None and pPr.get("algn", "l") != "l"): return None
    mid = [o.left for o in shapes if o is not sh and not o.is_placeholder and o.left > sh.left + 9525
           and o.top < sh.top + sh.height and o.top + o.height > sh.top]
    return (min(mid) - sh.left) / 12700 - 6 if mid else None


def grow(prs):
    """Apply the chosen size to a finished deck once (called by prs.save). Returns [(slide, name, text)] left smaller."""
    full = FP.SIZES[FP.SIZE_ID][1]
    kw = prs.core_properties.keywords or ""
    if full == 1 or "size=" in kw: return []
    short, total = [], 0
    for n, s in enumerate(prs.slides, 1):
        if s.slide_layout.name not in BODY: continue
        shapes, groups = list(s.shapes), {}
        for sh in shapes:
            if getattr(sh, "has_chart", False) and sh.has_chart:
                for e in sh.chart._chartSpace.iter(qn("a:rPr"), qn("a:defRPr")):
                    if e.get("sz"): e.set("sz", str(int(scaled(int(e.get("sz")) / 100, full) * 100)))
            elif getattr(sh, "has_table", False) and sh.has_table:
                tb = sh.table; items = []
                for r, row in enumerate(tb.rows):
                    for c, col in enumerate(tb.columns):
                        cell = tb.cell(r, c)
                        if cell.is_spanned: continue
                        w = sum(tb.columns[c + k].width for k in range(cell.span_width)) if cell.is_merge_origin else col.width
                        h = sum(tb.rows[r + k].height for k in range(cell.span_height)) if cell.is_merge_origin else row.height
                        b = Box(cell._tc.txBody, w / 12700, h / 12700)
                        b.w = (w - cell.margin_left - cell.margin_right) / 12700
                        b.h = (h - cell.margin_top - cell.margin_bottom) / 12700
                        if b.runs: items.append((sh, b, 0, None, None))
                for it in items: groups.setdefault((sh.shape_id, r_head(it[1], tb)), []).append(it)
            elif sh.has_text_frame and sh.text_frame.text.strip():
                key = sh.is_placeholder and sh.placeholder_format.idx == 13
                if sh.is_placeholder and not key: continue                       # slide title
                dflt = None
                if key:
                    lp = next(p for p in s.slide_layout.placeholders if p.placeholder_format.idx == 13)
                    d = lp._element.find(f".//{qn('a:lvl1pPr')}/{qn('a:defRPr')}")
                    dflt = int(d.get("sz")) / 100
                    b = Box(sh._element.txBody, lp.width / 12700, lp.height / 12700, (dflt, FP.WEIGHT[700][0], FP.WEIGHT[700][1]))
                    b.w, b.h = lp.width / 12700, lp.height / 12700
                    for r in sh._element.txBody.iter(qn("a:r")): r.get_or_add_rPr()
                else: b = Box(sh._element.txBody, sh.width / 12700, sh.height / 12700)
                if not b.runs: continue
                sizes = tuple(sorted({r[1] for r in b.runs}))
                groups.setdefault((round(sh.width / 38100), round(sh.height / 38100), sizes, key), []).append((sh, b, 0 if key else _room(sh, shapes), dflt, None if key else _side(sh, shapes)))
        for key, items in groups.items():
            for _, b, *_ in items:                                  # PowerPoint wraps Korean between words only in ko-KR runs
                for r in b.body.iter(qn("a:r")): r.get_or_add_rPr().set("lang", "ko-KR")
            if all(r[1] >= TOP_PT for _, b, *_ in items for r in b.runs): continue
            tab = len(key) == 2; total += len(items)
            f = next((f for f in _steps(full) if all(b.fits(f, rm, not tab, sd) for _, b, rm, _, sd in items)), 1)
            if f < full: short.append((n, items[0][0].name, items[0][1].runs[0][0][:24], len(items), f > 1))
            if f == 1: continue
            for sh, b, rm, dflt, _ in items:
                need = b.measure(f)[1] + (sh.height / 12700 - b.h if not tab else 0)
                b.apply(f, dflt)
                if not tab and not dflt and rm and need > sh.height / 12700: sh.height = int(need * 12700)
    prs.core_properties.keywords = (kw + f" size={FP.SIZE_ID}").strip()
    left = sum(x[3] for x in short)
    print(f"text size {FP.SIZE_ID}: {total - left}/{total} text boxes at the full step")
    for n, name, t, k, half in short:
        print(f"  slide {n}: {'half step' if half else 'unchanged'} - {name} ×{k} '{t}'")
    return short


def r_head(b, tb):
    """Head row and body rows of a table are two groups."""
    return any(b.body is tb.cell(0, c)._tc.txBody for c in range(len(tb.columns)))
