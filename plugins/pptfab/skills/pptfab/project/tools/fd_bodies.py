"""PPT-Fab layout bodies (brand book §2-2, stage 3) — the five body patterns of the design proposal drawn natively for
each non-default layout, after the approved HTML drafts (dist/layout-preview/src/slides.src.js · slides.css):

    ov  OverviewCards   (starter slide 5)     sv  IconCards (6)     pr  ProcessFlow (9)
    wf  ProcedureTracks (11)                  rk  DataTable + facts (13)

    FL.SK.body(s, "ov", DATA["ov"], icon_slots)  -> True when the layout drew it (the slide then skips fit_body)

Data shapes are the drafts' (see fd_build_starter.BODY): text may carry **emphasis**. Sizes are CSS px on the
1280×720 grid. Every text stays an editable text box; tables are native tables.
"""
import re
from lxml import etree
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.dml import MSO_LINE_DASH_STYLE

import fd_layouts as FL
from fd_layouts import (T, glass, alpha, line, shadow, picture, slide_no, mix, W_, INK, DEEP, TEAL, TEAL1, MUTED, LINE,
                        ROWLINE, ACCBAR, ATINT, EMW, GLINE, GLIGHT, TINT2, CREAM, ONACCBAR, LIGHT)
from fd_master import px, H, A, rect, pic_fill
import fd_master as FM

C = FL.C
SAND, SOFT2 = C["SAND"], C["SOFT2"]
SUB = "3A3A3A"; SUB4 = "444444"; INK3 = "333333"
L, CTR, R = PP_ALIGN.LEFT, PP_ALIGN.CENTER, PP_ALIGN.RIGHT
TOP, MID, BOT = MSO_ANCHOR.TOP, MSO_ANCHOR.MIDDLE, MSO_ANCHOR.BOTTOM
pad = lambda n: f"{n:02d}"

# ---------------------------------------------------------------- helpers
def md(t, base, em):
    """'a **b** c' -> paragraph of runs; base/em are run options ({'px', 'w', 'color'})."""
    out = []
    for i, part in enumerate(re.split(r"\*\*", t)):
        if part: out.append((part, dict(em if i % 2 else base)))
    return tuple(out) or (("", dict(base)),)

def plain(t): return t.replace("**", "")

def oval(s, x, y, d, fill=None, border=None, bw=1, name=None):
    o = rect(s, x, y, d, d, fill, MSO_SHAPE.OVAL)
    if border: line(o, border, bw)
    if name: o.name = name
    return o

def hline(s, x, y, w, col, t=1):
    return rect(s, x, y, w, t, col)

def vline(s, x, y, h, col, t=1):
    return rect(s, x, y, t, h, col)

def icon(s, slots, name, x, y, d, on=False):
    slots.append((slide_no(s), name, x, y, d, on))

def num(s, x, y, w, h, v, u, size, usize, col, ucol=None, wt=800, uwt=700, align=L, anchor=BOT, spc=0, name=None):
    """Big number + small unit on one baseline."""
    return T(s, x, y, w, h, [((v, {'px': size, 'w': wt, 'color': col}), (u, {'px': usize, 'w': uwt, 'color': ucol or col}))],
             size, col, wt, spc=spc, align=align, anchor=anchor, lh=1.0, name=name)

def _cell(cell, fill=None, top=None, bottom=None):
    tcPr = cell._tc.get_or_add_tcPr()
    for ch in list(tcPr): tcPr.remove(ch)
    for side in ('L', 'R', 'T', 'B'):
        spec = top if side == 'T' else bottom if side == 'B' else None
        if spec:
            col, w = spec
            ln = etree.SubElement(tcPr, A + 'ln' + side, w=str(int(w * 9525)), cmpd='sng')
            etree.SubElement(etree.SubElement(ln, A + 'solidFill'), A + 'srgbClr').set('val', col)
        else:
            etree.SubElement(etree.SubElement(tcPr, A + 'ln' + side, w='0'), A + 'noFill')
    if fill: etree.SubElement(etree.SubElement(tcPr, A + 'solidFill'), A + 'srgbClr').set('val', fill)
    else: etree.SubElement(tcPr, A + 'noFill')

def table(s, x, y, widths, head, rows, hh, rh, st, name="DataTable"):
    """Native table. st: head_px, head_col, head_fill, head_top, head_bot, px, key_col, body_col, cause_col,
    line (row rule), zebra (fill of even rows), hi_fill, hi_col (emphasised verdict), align (per column)."""
    n = len(rows)
    gt = s.shapes.add_table(n + 1, len(widths), px(x), px(y), px(sum(widths)), px(hh + rh * n)); gt.name = name
    tbl = gt.table; tblPr = tbl._tbl.tblPr
    tblPr.set('firstRow', '1'); tblPr.set('bandRow', '0')
    for ch in list(tblPr): tblPr.remove(ch)
    sid = etree.SubElement(tblPr, A + 'tableStyleId'); sid.text = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'
    for i, w in enumerate(widths): tbl.columns[i].width = px(w)
    al = st.get('align', [CTR] * len(widths))
    for c, v in enumerate(head):
        cell = tbl.cell(0, c); tbl.rows[0].height = px(hh)
        _cell(cell, st.get('head_fill'), st.get('head_top'), st.get('head_bot'))
        cell.margin_left = cell.margin_right = px(12); cell.margin_top = cell.margin_bottom = 0
        cell.vertical_anchor = MID
        T(s, 0, 0, 0, 0, v, st['head_px'], st['head_col'], 700, align=al[c], anchor=MID, shape=cell)
    for r, row in enumerate(rows, 1):
        tbl.rows[r].height = px(rh)
        hi = len(row) > 5 and row[5]
        fill = st.get('hi_fill') if hi else (st.get('zebra') if r % 2 == 0 else None)
        for c in range(len(widths)):
            v = row[c]; cell = tbl.cell(r, c)
            _cell(cell, fill, None, (st['line'], 1) if r < n and st.get('line') else None)
            cell.margin_left = cell.margin_right = px(12); cell.margin_top = cell.margin_bottom = 0
            cell.vertical_anchor = MID
            base = {'px': st['px'], 'w': 500, 'color': st['body_col']}
            if c == 0: base = {'px': st['px'], 'w': 700, 'color': st['key_col']}
            if c == 4 and hi: base = {'px': st['px'], 'w': 800, 'color': st['hi_col']}
            T(s, 0, 0, 0, 0, [md(v, base, {'px': st['px'], 'w': 700, 'color': st['cause_col']})], st['px'], base['color'],
              base['w'], align=al[c], anchor=MID, shape=cell)
    return gt

def body_text_lines(s, x, y, w, lines, size, col, pitch, align=L, wt=400):
    for i, t in enumerate(lines):
        T(s, x, y + i * pitch, w, pitch, t, size, col, wt, align=align)

# ================================================================ GLASS (.sl.G)
GW = dict(fa=60, ba=85)

def glass_ov(s, d, slots):
    glass(s, 56, 140, 676, 468, 20, name="Glass panel · 과업 개요")
    for y, title, ic in ((176, "과업 개요", "file-text"), (378, "과업 추진계획", "calendar-days")):
        shadow(oval(s, 85, y, 34, TEAL), 6, 2, DEEP, 18); icon(s, slots, ic, 93, y + 8, 18, "cream")
        T(s, 131, y, 572, 34, title, 20, DEEP, 800, spc=-0.3, anchor=MID)
    for i, (k, v) in enumerate(d["info"]):
        y = 220 + i * 37.7
        T(s, 85, y + 2, 96, 22, k, 15, MUTED, 600, anchor=MID)
        T(s, 193, y, 510, 26, [md(v, {'px': 17, 'w': 500, 'color': INK}, {'px': 17, 'w': 800, 'color': DEEP})], 17, INK, anchor=MID)
    for (t, x, sub, now), y in zip(_plan(d), (422, 459, 519)):
        T(s, 85, y + 1, 128, 24, t, 16, EMW if now else DEEP, 800, anchor=MID)
        T(s, 225, y, 478, 26, [md(x, {'px': 17, 'w': 600, 'color': INK}, {'px': 17, 'w': 800, 'color': DEEP})], 17, INK, anchor=MID)
        if sub: T(s, 225, y + 27, 478, 20, sub, 14, MUTED, 400)
    pic_fill(s, 756, 140, 468, 468, d["img"], radius=20, name="Picture card · 개념도")
    cap = glass(s, 772, 555, 168, 37, 12, sh=(12, 3, DEEP, 14), name="Glass chip · caption")
    T(s, 0, 0, 0, 0, d["cap"], 13, DEEP, 700, align=CTR, anchor=MID, shape=cap)

def _plan(d):
    return [(p[0], p[1], p[2] if len(p) > 2 else "", len(p) > 3 and p[3]) for p in d["plan"]]

def glass_sv(s, d, slots):
    for i, (n, lines, v, u, hi, ic) in enumerate(d["items"]):
        x = 56 + i * 297
        g = glass(s, x, 140, 277, 468, 20, fa=90 if hi else 60, border=ACCBAR if hi else W_, ba=100 if hi else 85,
                  name=f"Glass card · {n}")
        if hi: line(g, ACCBAR, 2)
        shadow(oval(s, x + 27, 169, 56, ACCBAR if hi else TEAL), 8, 3, DEEP, 18)
        icon(s, slots, ic, x + 41, 183, 28, True if hi else "cream")
        T(s, x + 200, 171, 50, 20, pad(i + 1), 14, MUTED, 800, align=R)
        T(s, x + 27, 245, 223, 34, n, 24, DEEP, 800, spc=-0.3)
        body_text_lines(s, x + 27, 288, 223, lines, 16, SUB, 26)
        for k in range(min(int(v), 10)):
            oval(s, x + 27 + k * 21, 452, 14, ACCBAR if hi else SOFT2)
        col = EMW if hi else DEEP
        hline(s, x + 27, 480, 223, col)
        num(s, x + 27, 482, 223, 96, v, " " + u, 80, 24, col, spc=-2.4)

def glass_pr(s, d, slots):
    glass(s, 56, 140, 1168, 448, 20, name="Glass panel · steps")
    for i, (n, du, p, w, o, hi, ic) in enumerate(d["steps"]):
        x = 85 + i * 229
        if hi: shadow(alpha(rect(s, x - 18, 151, 229, 426, W_, MSO_SHAPE.ROUNDED_RECTANGLE, radius=14), 92), 18, 6, DEEP, 16)
        shadow(oval(s, x, 171, 44, ACCBAR if hi else TEAL), 6, 2, DEEP, 18)
        icon(s, slots, ic, x + 11, 182, 22, True if hi else "cream")
        T(s, x, 240, 193, 22, f"STEP {pad(i + 1)}", 13, TEAL, 800, spc=0.52)
        T(s, x, 266, 193, 60, n, 20, DEEP, 800)
        T(s, x, 336, 193, 46, du, 30, EMW if hi else DEEP, 800, spc=-0.9, anchor=MID)
        T(s, x, 398, 193, 54, p, 15, SUB, 400, lh=1.45)
        T(s, x, 458, 193, 24, w, 14, TEAL, 700)
        hline(s, x, 495, 193, INK)
        T(s, x, 503, 193, 16, "산출물", 12, MUTED, 600)
        T(s, x, 521, 193, 40, o, 15, INK, 700)
    T(s, 56, 593, 1168, 19, "※ " + d["note"], 13, MUTED, 400)

def glass_wf(s, d, slots):
    glass(s, 56, 140, 1168, 532, 20, name="Glass panel · procedure")
    T(s, 331, 159, 510, 32, d["lanes"][0], 16, DEEP, 800, anchor=MID)
    T(s, 861, 159, 340, 32, d["lanes"][1], 16, DEEP, 800, anchor=MID)
    y0, ph, gap = 199, 48, 6.3
    ry = lambda r: y0 + (r - 1) * (ph + gap)
    for i, st in enumerate(d["steps"]):
        n, sub = st[0], st[1]; hi = len(st) > 2 and st[2]; op = len(st) > 3 and st[3]
        y = ry(i + 1)
        b = rect(s, 331, y, 510, ph, W_, MSO_SHAPE.ROUNDED_RECTANGLE, radius=10)
        if op: alpha(b, 45); line(b, TEAL, 1.25); b.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        elif hi: shadow(b, 14, 4, DEEP, 14)
        else: alpha(b, 72)
        T(s, 347, y, 26, ph, pad(i + 1), 14, EMW if hi else TEAL, 800, anchor=MID)
        T(s, 381, y, 450, ph, [((n, {'px': 17, 'w': 600 if op else 700, 'color': MUTED if op else INK}),
                               (("   " + sub) if sub else "", {'px': 14, 'w': 400, 'color': MUTED}))], 17, INK, anchor=MID)
    for r, k, b, sm in d["actors"]:
        top, bot = ry(r), ry(r + k - 1) + ph
        T(s, 80, top, 215, bot - top, [((b, {'px': 16, 'w': 700, 'color': DEEP}),), ((sm, {'px': 13, 'w': 400, 'color': MUTED}),)],
          16, DEEP, align=R, anchor=MID, lh=1.35)
    for r, k, b, sm in d["climate"]:
        top, bot = ry(r), ry(r + k - 1) + ph
        c = rect(s, 861, top, 340, bot - top, W_, MSO_SHAPE.ROUNDED_RECTANGLE, radius=10)
        alpha(c, 50); shadow(c, 12, 3, DEEP, 12)
        T(s, 877, top, 308, bot - top, [((b, {'px': 16, 'w': 700, 'color': DEEP}),), ((sm, {'px': 13, 'w': 400, 'color': MUTED}),)],
          16, DEEP, anchor=MID, lh=1.3)

def glass_rk(s, d, slots):
    glass(s, 56, 140, 1168, 360, 20, name="Glass panel · table")
    icon(s, slots, "triangle-alert", 81, 158, 24)
    T(s, 113, 157, 1000, 26, [((d["cap"][0], {'px': 20, 'w': 800, 'color': DEEP}), ("   " + d["cap"][1], {'px': 14, 'w': 500, 'color': MUTED}))],
      20, DEEP, anchor=MID)
    table(s, 81, 191, [168, 89, 246, 470, 145], d["head"], d["rows"], 40, 42,
          dict(head_px=14, head_col=DEEP, head_bot=(DEEP, 1.5), px=15, key_col=DEEP, body_col=INK3, cause_col=DEEP,
               line=mix(W_, DEEP, .12), hi_fill=ATINT, hi_col=EMW))
    for i, (n, u, t) in enumerate(d["stats"]):
        x = 56 + i * 394.5
        glass(s, x, 516, 379, 72, 16, sh=None, name=f"Glass tile · {t}")
        col = EMW if i == 0 else DEEP
        num(s, x + 23, 522, 90, 56, n, u, 42, 12.6, col, anchor=MID, spc=-1.26)
        T(s, x + 97, 516, 270, 72, t, 15, SUB, 400, anchor=MID)

# ================================================================ EDITORIAL · RAIL (.sl.E)
def edi_ov(s, d, slots):
    hline(s, 260, 98, 530, DEEP); hline(s, 260, 183, 530, DEEP)
    rect(s, 260, 99, 177, 84, TINT2)
    for i, (l_, v, u) in enumerate(d["stats"]):
        x = 260 + i * 177
        if i: vline(s, x, 106, 70, LINE)
        T(s, x + 16, 114, 144, 17, l_, 12, MUTED, 700)
        num(s, x + 16, 134, 150, 36, v, " " + u, 33, 11.88, DEEP, MUTED, uwt=600, spc=-1.155)
    info = [kv for kv in d["info"] if kv[0] in ("과업명", "위치")]
    for (y, no, title) in ((208, "01", "과업 개요"), (348, "02", "과업 추진계획")):
        T(s, 260, y, 530, 31, [((no + "  ", {'px': 12, 'w': 700, 'color': TEAL}), (title, {'px': 16.5, 'w': 800, 'color': DEEP}))],
          16.5, DEEP, anchor=MID, spc=-0.3)
        hline(s, 260, y + 34, 530, LINE)
    for i, (k, v) in enumerate(info):
        y = 255 + i * 38
        T(s, 260, y + 2, 90, 22, k, 15, MUTED, 600, anchor=MID)
        T(s, 362, y, 428, 26, [md(v, {'px': 16.5, 'w': 500, 'color': INK}, {'px': 16.5, 'w': 800, 'color': DEEP})], 16.5, INK, anchor=MID)
    for (t, x, sub, now), y in zip(_plan(d), (395, 433, 493)):
        T(s, 260, y + 1, 120, 23, t, 15.5, EMW if now else DEEP, 800, anchor=MID)
        T(s, 392, y, 398, 25, [md(x, {'px': 16, 'w': 600, 'color': INK}, {'px': 16, 'w': 800, 'color': DEEP})], 16, INK, anchor=MID)
        if sub: T(s, 392, y + 25, 398, 20, sub, 13.5, MUTED, 400)
    picture(s, d["img"], 826, 98, 398, 476, "center", name="Picture · 개념도")
    hline(s, 826, 583, 398, LINE)
    T(s, 826, 591, 330, 19, [(("Fig. 01  ", {'px': 12, 'w': 800, 'color': DEEP}), (d["cap_e"], {'px': 12, 'w': 400, 'color': MUTED}))], 12, MUTED, anchor=MID)
    T(s, 1124, 591, 100, 19, "AI 생성", 12, MUTED, 400, align=R, anchor=MID)

def edi_sv(s, d, slots):
    hline(s, 260, 98, 964, DEEP); hline(s, 260, 609, 964, DEEP)
    for i, (n, lines, v, u, hi, ic) in enumerate(d["items"]):
        cx, cy = 260 + (i % 2) * 482, 99 + (i // 2) * 255
        if hi: rect(s, cx, cy, 482, 255, TINT2)
        icon(s, slots, ic, cx + 30, cy + 26, 20)
        T(s, cx + 58, cy + 27, 120, 17, f"ITEM {pad(i + 1)}", 12, TEAL, 800, spc=0.72)
        if hi:
            tg = rect(s, cx + 390, cy + 26, 61, 22, DEEP)
            T(s, 0, 0, 0, 0, "중점 관리", 11, CREAM, 700, spc=0.44, align=CTR, anchor=MID, shape=tg)
        T(s, cx + 30, cy + 56, 421, 31, n, 22, DEEP, 800, spc=-0.3)
        body_text_lines(s, cx + 30, cy + 95, 421, lines, 15.5, SUB, 25)
        hline(s, cx + 30, cy + 169, 421, ROWLINE)
        col = EMW if hi else TEAL
        for k in range(max(int(v), 8)):
            sq = rect(s, cx + 30 + k * 14, cy + 213, 9, 9, col if k < int(v) else None)
            if k >= int(v): line(sq, SAND, 1)
        num(s, cx + 251, cy + 180, 200, 50, v, " " + u, 46, 16.56, EMW if hi else DEEP, MUTED, uwt=600, align=R, spc=-1.61)
    vline(s, 742, 107, 494, LINE); hline(s, 268, 354, 948, LINE)

def edi_pr(s, d, slots):
    hline(s, 260, 98, 964, DEEP); hline(s, 260, 589, 964, DEEP)
    for i, (n, du, p, w, o, hi, ic) in enumerate(d["steps"]):
        x = 276 + i * 192.75
        if hi: rect(s, x - 16, 99, 193, 490, TINT2)
        rect(s, x, 115, 160, 7, ROWLINE); rect(s, x + i * 32, 115, 32, 7, DEEP if hi else TEAL)
        if hi:
            ch = rect(s, x, 140, 70, 21, DEEP)
            T(s, 0, 0, 0, 0, f"STEP {pad(i + 1)}", 12, CREAM, 800, spc=0.72, align=CTR, anchor=MID, shape=ch)
        else: T(s, x, 141, 100, 17, f"STEP {pad(i + 1)}", 12, TEAL, 800, spc=0.72)
        icon(s, slots, ic, x + 140, 140, 20)
        T(s, x, 172, 160, 30, du, 24, EMW if hi else DEEP, 800, spc=-0.6)
        T(s, x, 208, 160, 28, n, 17.5, INK, 800)
        T(s, x, 243, 160, 60, p, 14.5, SUB4, 400, lh=1.5)
        hline(s, x, 464, 160, LINE)
        T(s, x, 477, 160, 14, "주관", 10.5, MUTED, 600, spc=0.42)
        T(s, x, 494, 160, 20, w, 13, TEAL, 700)
        hline(s, x, 522, 160, LINE)
        T(s, x, 531, 160, 15, "산출물", 10.5, MUTED, 600, spc=0.42)
        T(s, x, 548, 160, 36, o, 13.5, DEEP, 700)
    T(s, 260, 594, 964, 19, [(("Note  ", {'px': 13, 'w': 800, 'color': EMW}), (d["note"], {'px': 13, 'w': 400, 'color': MUTED}))], 13, MUTED)

def edi_wf(s, d, slots):
    for x, w, t in ((260, 192, ""), (468, 468, d["lanes"][0]), (952, 272, d["lanes"][1])):
        hline(s, x, 98, w, DEEP); hline(s, x, 134, w, DEEP)
        if t: T(s, x, 98, w, 37, t, 14.5, DEEP, 800, align=CTR, anchor=MID)
    y0, ph = 143, 64
    ry = lambda r: y0 + (r - 1) * ph
    for i, st in enumerate(d["steps"]):
        n, sub = st[0], st[1]; hi = len(st) > 2 and st[2]; op = len(st) > 3 and st[3]
        y = ry(i + 1)
        if hi: rect(s, 468, y, 468, ph - 5, TINT2)
        hline(s, 468, y + ph - 3, 468, ROWLINE)
        T(s, 480, y, 26, ph - 5, pad(i + 1), 14, DEEP if hi else TEAL, 800, anchor=MID)
        T(s, 514, y, 412, ph - 5, [((n, {'px': 15.5, 'w': 500 if op else 700, 'color': MUTED if op else (DEEP if hi else INK)}),
                                 (("   " + sub) if sub else "", {'px': 12.5, 'w': 400, 'color': MUTED}))], 15.5, INK, anchor=MID)
    for (rows, x, w) in ((d["actors"], 260, 192), (d["climate"], 952, 272)):
        for r, k, b, sm in rows:
            top, bot = ry(r), ry(r + k - 1) + ph - 5
            rect(s, x, top, w, bot - top, TINT2); hline(s, x, top, w, LINE); hline(s, x, bot - 1, w, LINE)
            T(s, x + 12, top, w - 24, bot - top, [((b, {'px': 14.5, 'w': 700, 'color': DEEP}),), ((sm, {'px': 12, 'w': 400, 'color': MUTED}),)],
              14.5, DEEP, anchor=MID, lh=1.35)
    T(s, 260, 653, 964, 19, [(("※ ", {'px': 13, 'w': 800, 'color': EMW}), (d["note"], {'px': 13, 'w': 400, 'color': MUTED}))], 13, MUTED)

def edi_rk(s, d, slots):
    hline(s, 260, 98, 964, DEEP); hline(s, 260, 180, 964, DEEP)
    rect(s, 260, 99, 321, 81, TINT2)
    for i, (n, u, t) in enumerate(d["stats"]):
        x = 260 + i * 321.3
        if i: vline(s, x, 108, 62, LINE)
        num(s, x + 20, 110, 280, 37, n, " " + u, 34, 12.24, EMW if i == 0 else DEEP, MUTED, uwt=600, spc=-1.19)
        T(s, x + 20, 149, 280, 20, t, 13.5, INK3, 600)
    icon(s, slots, "triangle-alert", 260, 199, 20)
    T(s, 288, 197, 900, 23, [((d["cap"][0], {'px': 18, 'w': 800, 'color': DEEP}), ("   " + d["cap"][1], {'px': 13.5, 'w': 600, 'color': MUTED}))], 18, DEEP, anchor=MID)
    rh = 54
    table(s, 260, 229, [145, 77, 212, 405, 125], d["head"], d["rows"], 38, rh,
          dict(head_px=14, head_col=DEEP, head_top=(DEEP, 1), head_bot=(DEEP, 1), px=15, key_col=DEEP, body_col="2B2B2B",
               cause_col=DEEP, line=ROWLINE, hi_fill=ATINT, hi_col=EMW))
    y = 229 + 38 + rh * len(d["rows"]) + 14
    T(s, 260, y, 500, 17, d["src"], 12, MUTED, 400)
    T(s, 1024, y, 200, 17, "※ 최근 6건 기준", 12, MUTED, 400, align=R)

# ================================================================ GEOMETRIC FRAME (.sl.Q)
def ring(s, slots, x, y, dd, ic, idd, bw=2, fill=W_, col=TEAL1, on=False):
    oval(s, x, y, dd, fill, col, bw)
    icon(s, slots, ic, x + (dd - idd) / 2, y + (dd - idd) / 2, idd, on)

def geo_ov(s, d, slots):
    Y = lambda v: 145 + (v - 145) * 1.1                   # the draft ends at 590; stretch to the zone (642)
    p = pic_fill(s, 48, 145, 510, Y(430) - 145, d["img"], radius=2, shadow=False, name="Picture · 개념도"); line(p, GLINE, 1)
    oval(s, 48, Y(444), 8, TEAL1)
    T(s, 64, Y(439), 300, 20, d["cap_e"], 15, DEEP, 700, anchor=MID)
    T(s, 358, Y(439), 200, 20, "이미지: AI 생성", 14, MUTED, 500, align=R, anchor=MID)
    hline(s, 48, Y(479), 510, GLINE)
    for i, (l_, v, u) in enumerate(d["stats"]):
        x = 48 + i * 170 + (15 if i else 0)
        if i: vline(s, 48 + i * 170, Y(497), Y(590) - Y(497), GLINE)
        ring(s, slots, x, Y(498), 49, ["map", "map-pin", "calendar-days"][i], 25)
        T(s, x + 64, Y(498), 100, 49, l_, 16, MUTED, 600, anchor=MID, spc=-0.38)
        num(s, x, Y(552), 160, 40, v, u, 37, 16, DEEP, uwt=600, spc=-1.66)
    info = [kv for kv in d["info"] if kv[0] != "과업 규모"]
    T(s, 598, 145, 634, 30, "과업 개요", 24, DEEP, 800, spc=-0.72)
    hline(s, 598, Y(187), 634, GLINE)
    for i, (k, v) in enumerate(info):
        y = Y(200 + i * 49.5)
        T(s, 598, y, 100, 28, k, 17, MUTED, 600, anchor=MID)
        T(s, 713, y, 519, 28, [md(v, {'px': 19, 'w': 500, 'color': INK}, {'px': 19, 'w': 800, 'color': DEEP})], 19, INK, anchor=MID, spc=-0.34)
        hline(s, 598, y + 39, 634, GLINE)
    T(s, 598, Y(364), 634, 30, "과업 추진계획", 24, DEEP, 800, spc=-0.72)
    ys = [Y(407), Y(456), Y(532)]
    vline(s, 610, ys[0] + 12, ys[-1] - ys[0], TEAL1)
    for i, ((t, x, sub, now), y) in enumerate(zip(_plan(d), ys)):
        oval(s, 598, y, 25, DEEP if i == 0 else W_, DEEP if i == 0 else TEAL1)
        T(s, 633, y - 1, 140, 27, t, 20, EMW if now else DEEP, 800, anchor=MID, spc=-0.66)
        T(s, 776, y - 1, 456, 27, [md(x, {'px': 19, 'w': 500, 'color': INK}, {'px': 19, 'w': 700, 'color': DEEP})], 19, INK, anchor=MID, spc=-0.46)
        if sub: T(s, 776, y + 31, 456, 22, sub, 16, MUTED, 500, spc=-0.46)

def geo_sv(s, d, slots):
    for i, (n, lines, v, u, hi, ic) in enumerate(d["items"]):
        x = 48 + i * 301
        b = rect(s, x, 145, 281, 491, mix(W_, ATINT, .45) if hi else W_, MSO_SHAPE.ROUNDED_RECTANGLE, radius=4)
        line(b, ACCBAR if hi else GLINE, 1.5 if hi else 1)
        ring(s, slots, x + 86, 174, 109, ic, 54, 3, ATINT if hi else W_, ACCBAR if hi else TEAL1)
        T(s, x, 304, 281, 36, n, 27, DEEP, 800, align=CTR, spc=-0.95)
        body_text_lines(s, x + 20, 352, 241, lines, 19, INK, 29, align=CTR, wt=500)
        hline(s, x + 20, 534, 241, ACCBAR if hi else DEEP, 2 if hi else 1)
        num(s, x + 20, 538, 241, 82, v, " " + u, 59, 21, EMW if hi else DEEP, MUTED, uwt=600, align=CTR, spc=-2.66)

def geo_pr(s, d, slots):
    steps = d["steps"]
    cxs = [157.5 + i * 241.1 for i in range(len(steps))]
    for a, b in zip(cxs, cxs[1:]):
        ln = s.shapes.add_connector(1, px(a + 62), px(205.5), px(b - 62), px(205.5))
        ln.line.color.rgb = H(TEAL1); ln.line.width = Pt(1.5); ln.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    for i, (n, du, p, w, o, hi, ic) in enumerate(steps):
        cx = cxs[i]
        ring(s, slots, cx - 55.5, 150, 111, ic, 45, 3, ATINT if hi else W_, ACCBAR if hi else TEAL1)
        b = oval(s, cx + 27.5, 146, 33, EMW if hi else DEEP, W_, 3)
        T(s, 0, 0, 0, 0, pad(i + 1), 14, W_, 700, align=CTR, anchor=MID, shape=b)
        T(s, cx - 85, 280, 170, 58, n, 21, DEEP, 800, align=CTR, anchor=MID, spc=-0.63)
        T(s, cx - 100, 346, 200, 36, du, 24, EMW if hi else DEEP, 800, align=CTR, anchor=MID)
        T(s, cx - 110, 394, 220, 50, p, 17, INK, 400, align=CTR, lh=1.45)
        T(s, cx - 110, 460, 220, 22, w, 15, MUTED, 400, align=CTR)
        ob = rect(s, cx - 109.5, 532, 219, 88, GLIGHT)
        hline(s, cx - 109.5, 532, 219, ACCBAR if hi else DEEP, 2)
        T(s, cx - 100, 548, 200, 18, "산출물", 13, MUTED, 600, align=CTR)
        T(s, cx - 100, 570, 200, 40, o, 15, DEEP, 600, align=CTR)
    T(s, 48, 626, 1184, 19, "※ " + d["note"], 13, MUTED, 400)

def geo_wf(s, d, slots):
    Y = lambda v: 145 + (v - 128) * (527 / 550)
    T(s, 294, Y(128), 544, 28, d["lanes"][0], 15, DEEP, 800, align=CTR, anchor=MID)
    T(s, 864, Y(128), 368, 28, d["lanes"][1], 15, DEEP, 800, align=CTR, anchor=MID)
    tops = [167, 244, 297, 361, 426, 490, 568, 621]
    for i, st in enumerate(d["steps"]):
        n, sub = st[0], st[1]; hi = len(st) > 2 and st[2]; op = len(st) > 3 and st[3]
        y = Y(tops[i])
        if op:                                             # optional step: one dashed white card holding both lines
            b = rect(s, 294, y, 544, 54, W_); line(b, DEEP, 1.25); b.line.dash_style = MSO_LINE_DASH_STYLE.DASH
            T(s, 294, y + 3, 544, 26, [((n, {'px': 15, 'w': 700, 'color': DEEP}), ("  " + sub, {'px': 12.5, 'w': 600, 'color': TEAL}))],
              15, DEEP, align=CTR, anchor=MID)
            T(s, 294, y + 29, 544, 20, "선택 단계", 11.5, MUTED, 600, spc=0.6, align=CTR, anchor=MID)
            continue
        fill, tc = (ACCBAR, ONACCBAR) if hi else (DEEP, W_)
        b = rect(s, 294, y, 544, 31, fill)
        T(s, 0, 0, 0, 0, n, 15, tc, 700, align=CTR, anchor=MID, shape=b)
        if sub:
            sb = rect(s, 294, y + 31, 544, 23, GLIGHT)
            T(s, 0, 0, 0, 0, sub, 12.5, SUB4, 400, align=CTR, anchor=MID, shape=sb)
    for y, h, (r, k, b, sm) in zip((166, 296, 360, 555), (123, 58, 188, 123), d["actors"]):
        a = rect(s, 48, Y(y), 220, h * 527 / 550, GLIGHT)
        T(s, 0, 0, 0, 0, [((b, {'px': 14.5, 'w': 700, 'color': DEEP}),), ((sm, {'px': 12, 'w': 400, 'color': MUTED}),)], 14.5, DEEP,
          align=CTR, anchor=MID, lh=1.35, shape=a)
        a.text_frame.margin_left = a.text_frame.margin_right = px(12)
    for y, (r, k, b, sm) in zip((166, 296, 360, 620), d["climate"]):
        c = rect(s, 864, Y(y), 368, 56, W_); line(c, GLINE, 1); shadow(c, 10, 2, DEEP, 10)
        T(s, 0, 0, 0, 0, [((b, {'px': 14.5, 'w': 700, 'color': DEEP}),), ((sm, {'px': 12, 'w': 400, 'color': MUTED}),)], 14.5, DEEP,
          align=CTR, anchor=MID, lh=1.3, shape=c)

def geo_rk(s, d, slots):
    ring(s, slots, 48, 145, 34, "triangle-alert", 19, 1)
    T(s, 92, 145, 900, 34, [((d["cap"][0], {'px': 21, 'w': 800, 'color': DEEP}), ("   " + d["cap"][1], {'px': 15, 'w': 500, 'color': MUTED}))], 21, DEEP, anchor=MID)
    table(s, 48, 191, [201, 107, 296, 414, 166], d["head"], d["rows"], 42, 46,
          dict(head_px=16, head_col=W_, head_fill=DEEP, px=16, key_col=INK, body_col=INK, cause_col=DEEP, line=None,
               zebra=GLIGHT, hi_fill=None, hi_col=EMW))
    hline(s, 48, 560, 1184, GLINE)
    for i, (n, u, t) in enumerate(d["stats"]):
        x = 48 + i * 394.7 + (22 if i else 0)
        if i: vline(s, 48 + i * 394.7, 576, 66, GLINE)
        ring(s, slots, x, 582, 54, ["users", "scale", "calendar-days"][i], 29)
        num(s, x + 68, 574, 260, 44, n, " " + u, 39, 18, DEEP, MUTED, uwt=600, spc=-1.37)
        T(s, x + 68, 620, 300, 22, t, 16, MUTED, 500)

# ---------------------------------------------------------------- stage 4: restyle the shared patterns per layout
# The other body patterns (DataTable pair · ProcedureFlow · bar chart + takeaway · blank) keep their shared drawing
# (fd_build_starter · fd_proc) and are mapped into the layout zone by fit_body; restyle() then gives their surfaces the
# layout's material, by shape name: glass = frosted cards on the gradient, editorial = flat paper with hairlines,
# geometric = light grey blocks, square-ish corners and deep table heads.
def _no_shadow(sh):
    sp = sh._element.spPr
    for e in sp.findall(A + 'effectLst'): sp.remove(e)
    etree.SubElement(sp, A + 'effectLst')

def _radius(sh, r):
    try: sh.adjustments[0] = r / max(1, min(sh.width, sh.height) / 9525)
    except (IndexError, AttributeError): pass

def _fill(sh, col):
    sh.fill.solid(); sh.fill.fore_color.rgb = FM.RGBColor.from_string(col)

def _is_white(sh):
    try: return sh.fill.type == 1 and str(sh.fill.fore_color.rgb) == "FFFFFF"
    except Exception: return False

def _dashed(sh):
    ln = sh._element.spPr.find(A + 'ln')
    return ln is not None and ln.find(A + 'prstDash') is not None

def _cell_fill(cell, col=None, a=None):
    """Set a cell's fill (keeps its borders); col None keeps the colour (white when unfilled); a = opacity %."""
    tc = cell._tc.get_or_add_tcPr()
    f = tc.find(A + 'solidFill')
    old = f[0].get('val') if f is not None and len(f) else "FFFFFF"
    for e in tc.findall(A + 'solidFill') + tc.findall(A + 'noFill'): tc.remove(e)
    f = etree.Element(A + 'solidFill'); clr = etree.SubElement(f, A + 'srgbClr'); clr.set('val', col or old)
    if a is not None: etree.SubElement(clr, A + 'alpha').set('val', str(int(a * 1000)))
    lns = [e for e in tc if e.tag in (A + 'lnL', A + 'lnR', A + 'lnT', A + 'lnB', A + 'lnTlToBr', A + 'lnBlToTr')]
    (lns[-1].addnext(f) if lns else tc.insert(0, f))

def _head_text(cell, col):
    for p in cell.text_frame.paragraphs:
        for r in p.runs: r.font.color.rgb = FM.RGBColor.from_string(col)

def restyle(s, lid):
    nm = lambda sh: sh.name
    for sh in s.shapes:
        n = nm(sh)
        step = re.fullmatch(r"Step \d+", n); panel = re.fullmatch(r"Panel \d+", n); arrow = re.fullmatch(r"Arrow \d+", n)
        chart_panel = sh.shape_type == 1 and n.startswith("Rounded Rectangle") and sh.width / 9525 > 300 and not _is_white(sh)
        if getattr(sh, "has_table", False) and sh.has_table and n.startswith("DataTable"):
            if lid == "geometric":                                   # deep head row, as the geometric DataTable
                for c in sh.table.rows[0].cells: _cell_fill(c, DEEP); _head_text(c, W_)
            elif lid == "glass":                                     # body rows frosted so the gradient shows through
                for r in list(sh.table.rows)[1:]:
                    for c in r.cells: _cell_fill(c, None, 82)
            continue
        if step and not _dashed(sh):
            cur = _is_white(sh)                                      # the current step keeps its white card + outline
            if lid == "glass":
                if not cur: _fill(sh, W_); alpha(sh, 62); line(sh, W_, 1, 90)
                shadow(sh, 18, 6, DEEP, 14 if cur else 8)
            elif lid == "editorial":
                if not cur: _fill(sh, TINT2)
                _no_shadow(sh); _radius(sh, 0)
            else:
                if not cur: _fill(sh, GLIGHT)
                _no_shadow(sh); _radius(sh, 3)
        elif panel:
            if lid == "glass":
                if not _dashed(sh): alpha(sh, 70); line(sh, W_, 1, 90); shadow(sh, 24, 8, DEEP, 16)
                else: alpha(sh, 55)
                _radius(sh, 16)
            elif lid == "editorial":
                _no_shadow(sh); _radius(sh, 0)
                if not _dashed(sh): line(sh, LINE, .75)
            else:
                _no_shadow(sh); _radius(sh, 4)
                if not _dashed(sh): line(sh, GLINE, 1)
        elif arrow:
            _fill(sh, {"glass": TEAL, "editorial": DEEP, "geometric": TEAL1}[lid])
            if lid == "glass": alpha(sh, 55)
        elif chart_panel:
            _radius(sh, {"glass": 20, "editorial": 0, "geometric": 4}[lid])
            if lid == "glass": shadow(sh, 30, 10, DEEP, 22)

DRAW = {"glass": dict(ov=glass_ov, sv=glass_sv, pr=glass_pr, wf=glass_wf, rk=glass_rk),
        "editorial": dict(ov=edi_ov, sv=edi_sv, pr=edi_pr, wf=edi_wf, rk=edi_rk),
        "geometric": dict(ov=geo_ov, sv=geo_sv, pr=geo_pr, wf=geo_wf, rk=geo_rk)}
