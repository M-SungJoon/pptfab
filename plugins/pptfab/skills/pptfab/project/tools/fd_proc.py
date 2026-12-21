"""PPT-Fab procedure diagrams — one layout, two emitters (PowerPoint shapes / HTML preview).

Layout fills the body band exactly (no dead space at the bottom): step heights and gaps are solved
so the last element ends on BODY_BOTTOM; gaps are kept inside [GAP_MIN, GAP_MAX] by growing boxes.
"""
BODY_TOP, BODY_BOTTOM = 128, 672          # body starts under the 76px header (no lead line)

# ---------------------------------------------------------------- primitive ops
class Canvas:
    def __init__(self): self.ops = []
    def box(self, x, y, w, h, fill, radius=0, shadow=None, name="", line=None):
        self.ops.append(("box", dict(x=x, y=y, w=w, h=h, fill=fill, radius=radius, shadow=shadow, name=name, line=line)))

    def text(self, x, y, w, h, runs, size=12, color="ink", bold=False, align="l", valign="m", name=""):
        if isinstance(runs, str): runs = [[(runs, {})]]
        self.ops.append(("text", dict(x=x, y=y, w=w, h=h, runs=runs, size=size, color=color, bold=bold, align=align, valign=valign, name=name)))
    def line(self, x1, y1, x2, y2, color="line-strong", width=1, dash=False, elbow=False, name=""):
        self.ops.append(("line", dict(x1=x1, y1=y1, x2=x2, y2=y2, color=color, width=width, dash=dash, elbow=elbow, name=name)))
    def dot(self, cx, cy, r, color, name=""):
        self.ops.append(("dot", dict(cx=cx, cy=cy, r=r, color=color, name=name)))
    def tri(self, cx, cy, w, h, color, name=""):
        self.ops.append(("tri", dict(cx=cx, cy=cy, w=w, h=h, color=color, name=name)))
    def check(self, x, y, s, name=""):
        self.ops.append(("check", dict(x=x, y=y, s=s, name=name)))

# Border rules (brand book §5): 1 same-colour surfaces get a hairline, 2 the one current item gets a
# 1.5pt deep outline instead of a fill, 3 conditional / optional items get a dashed outline on a plain white card (no shadow).
HAIR = ("line", 0.75, False)
CURRENT = ("deep", 1.5, False)
OPTIONAL = ("line-strong", 1, True)

COL = {"deep": "004445", "teal": "2C786C", "amber": "EAA700", "cream": "FAF5E4", "ink": "10231F", "ink-sub": "3E4F4B",
       "ink-muted": "5F6E6A", "line": "E3DCC4", "line-strong": "C9C0A3", "surface-100": "FAF5E4", "surface-200": "F2EDD9",
       "white": "FFFFFF", "brand-2": "2C786C", "accent-ink": "8A5F00", "sage": "8FB9A8", "tint": "DCEBE6", "night": "00302F"}
import fd_presets as _P                              # colour theme (FD_PALETTE): same roles, theme values
if _P.PALETTE_ID != "forest":
    _c = _P.C
    COL.update({"deep": _c["DEEP"], "teal": _c["TEAL"], "amber": _c["AMBER"], "cream": _c["CREAM"], "ink": _c["INKD"],
                "ink-sub": _P.mix(_c["INKD"], "FFFFFF", .2), "ink-muted": _c["MUTED"], "line": _c["LINE"], "line-strong": _c["SAND"],
                "surface-100": _c["CREAM"], "surface-200": _c["S200"], "brand-2": _c["TEAL"], "accent-ink": _c["ACCINK"],
                "sage": _c["SAGE"], "tint": _c["TINT"], "night": _c["NIGHT"]})

def spread(sizes, top, bottom, gmin, gmax, grow):
    """Return (positions, sizes) so items fill [top,bottom]. If the gap would exceed gmax, grow items
    (grow(i, extra) -> new size) before widening gaps; if below gmin, the caller has too much content."""
    n = len(sizes); span = bottom - top
    gap = (span - sum(sizes)) / max(1, n - 1)
    if gap > gmax:
        extra = (span - sum(sizes) - gmax * (n - 1)) / n
        sizes = [grow(i, s, extra) for i, s in enumerate(sizes)]
        gap = (span - sum(sizes)) / max(1, n - 1)
    ys, y = [], top
    for s in sizes: ys.append(y); y += s + gap
    return ys, sizes, gap

# ---------------------------------------------------------------- A. ProcedureFlow (annotations left · steps centre · detail panels right)
def procedure_flow(c, steps, panels, top=BODY_TOP, bottom=BODY_BOTTOM):
    LX, LW = 48, 220                 # left: legal basis, right-aligned toward its step
    SX, SW = 284, 460                # centre: step column (date notes sit in the gap, right of the arrow)
    PX, PW = 812, 420                # right: detail panels, wired from the step's right edge
    base = [60 if s.get("sub") else 44 for s in steps]
    caps = [72 if s.get("sub") else 56 for s in steps]
    ys, hs, gap = spread(base, top, bottom, 18, 30, lambda i, s, e: min(caps[i], s + e))
    centers = []
    for i, (s, y, h) in enumerate(zip(steps, ys, hs)):
        hi = s.get("hi")
        c.box(SX, y, SW, h, "white" if hi else "surface-100", radius=8, shadow="soft" if hi else None, line=CURRENT if hi else None, name=f"Step {i+1}")
        runs = [[(s["title"], {"bold": True, "color": "deep" if hi else "ink", "size": 17.33})]]
        if s.get("sub"): runs.append([(s["sub"], {"color": "ink-muted", "size": 14})])
        c.text(SX + 16, y, SW - 32, h, runs, align="c", valign="m", name=f"Step {i+1} text")
        if s.get("law"):
            c.text(LX, y, LW, h, [[(l, {"size": 14, "color": "ink-muted"})] for l in s["law"]], align="r", valign="m", name=f"Law {i+1}")
        centers.append(y + h / 2)
        if i < len(steps) - 1:
            gy = y + h; g = ys[i + 1] - gy
            c.tri(SX + SW / 2, gy + g / 2, 16, 9, "line-strong", name=f"Arrow {i+1}")
            if s.get("note"):
                c.text(SX + SW / 2 + 18, gy, SW / 2 - 18, g, [[(s["note"], {"size": 14, "color": "teal", "bold": True})]], align="r", valign="m", name=f"Note {i+1}")
    # side panels — stacked to fill the same band, then wired to their step
    ph = [12 + 26 + 4 + len(p["items"]) * 26 + 10 for p in panels]
    pys, phs, pgap = spread(ph, top, bottom, 12, 40, lambda i, s, e: s + min(e, 16))
    for k, (p, y, h) in enumerate(zip(panels, pys, phs)):
        cond = p.get("cond")
        c.box(PX, y, PW, h, "white", radius=12, shadow=None if cond else "soft", line=OPTIONAL if cond else HAIR, name=f"Panel {k+1}")
        title = [(p["title"], {"bold": True, "color": "deep", "size": 17.33})]
        if p.get("qual"): title.append(("  " + p["qual"], {"size": 14, "color": "ink-muted"}))
        c.text(PX + 18, y + 12, PW - 36, 26, [title], valign="m", name=f"Panel {k+1} title")
        iy = y + 12 + 26 + 4 + (h - ph[k]) / 2
        for j, (lab, val) in enumerate(p["items"]):
            c.check(PX + 18, iy + j * 26 + 4, 18, name=f"Panel {k+1} check {j+1}")
            c.text(PX + 46, iy + j * 26, PW - 64, 26, [[(lab, {"bold": True, "color": "ink", "size": 16}), (" : " + val, {"color": "ink-sub", "size": 16})]], valign="m", name=f"Panel {k+1} item {j+1}")
        sy = centers[p["step"]]; ty = y + 25
        c.line(SX + SW + 6, sy, PX - 8, ty, color="deep", width=1.25, dash=True, elbow=True, name=f"Link {k+1}")
        c.dot(SX + SW + 6, sy, 3.5, "deep", name=f"Link {k+1} start")
        c.dot(PX - 6, ty, 4, "deep", name=f"Link {k+1} end")

# ---------------------------------------------------------------- B. ProcedureTracks (main track + actor notes + parallel track)
def procedure_tracks(c, heads, steps, left, right, chips=(), top=BODY_TOP - 4, bottom=BODY_BOTTOM):
    LX, LW = 48, 272
    CX, CW = 352, 392
    RX, RW = 776, 456
    # column heads
    for (x, w, t) in ((CX, CW, heads[0]), (RX, RW, heads[1])):
        c.text(x, top - 6, w, 26, [[(t, {"bold": True, "color": "deep", "size": 18.67})]], align="c", name=f"Head {t}")
        c.box(x, top + 26, w, 2, "deep", name=f"Head rule {t}")
    t0 = top + 40
    BAND = 34
    blocks = [BAND + (len(s.get("desc", [])) * 20 + 8 if s.get("desc") else 0) for s in steps]
    ys, hs, gap = spread(blocks, t0, bottom, 8, 22, lambda i, s, e: s + min(e, 10))
    bands = []
    c.box(CX + CW / 2 - 1, ys[0] + 10, 2, ys[-1] - ys[0], "sage", name="Spine")
    for i, (s, y, h) in enumerate(zip(steps, ys, hs)):
        extra = h - blocks[i]
        bh = BAND + (extra if not s.get("desc") else extra / 2)
        cond = s.get("cond")
        c.box(CX, y, CW, bh, "white" if cond else "deep", radius=6, line=("deep", 1, True) if cond else None, name=f"Step {i+1}")
        c.text(CX, y, CW, bh, [[(s["title"], {"bold": True, "color": "deep" if cond else "cream", "size": 17.33})] + ([(s["tag"], {"color": "brand-2" if cond else "sage", "size": 14, "bold": True})] if s.get("tag") else [])], align="c", name=f"Step {i+1} text")
        if s.get("desc"):
            dy = y + bh; dh = h - bh
            c.box(CX, dy, CW, dh, "surface-100", radius=0, name=f"Step {i+1} detail")   # same width as its title band
            c.text(CX, dy, CW, dh, [[(l, {"size": 14, "color": "ink-sub"})] for l in s["desc"]], align="c", name=f"Step {i+1} detail text")
        bands.append((y, bh))
    for k, n in enumerate(left):
        y, bh = bands[n["step"]]; cy = y + bh / 2
        lines = [[(n["title"], {"bold": True, "color": "ink", "size": 16}), ((n.get("qual") or ""), {"size": 14, "color": "ink-muted"})]] + [[(l, {"size": 14, "color": "ink-muted"})] for l in n.get("lines", [])]
        h = 22 + len(lines) * 21
        c.box(LX, cy - h / 2, LW, h, "surface-200", radius=8, name=f"Actor {k+1}")
        c.text(LX + 12, cy - h / 2, LW - 24, h, lines, align="c", name=f"Actor {k+1} text")
        c.line(LX + LW, cy, CX, cy, color="line-strong", width=1, name=f"Actor link {k+1}")
    for k, n in enumerate(right):
        y, bh = bands[n["step"]]; cy = y + bh / 2
        if n.get("band"):
            dl = n.get("lines", [])
            h = bh + len(dl) * 20 + 8
            c.box(RX, y, RW, bh, "teal", radius=6, name=f"Track {k+1}")
            c.text(RX, y, RW, bh, [[(n["title"], {"bold": True, "color": "cream", "size": 17.33})]], align="c", name=f"Track {k+1} text")
            c.box(RX, y + bh, RW, h - bh, "white", shadow="soft", line=HAIR, name=f"Track {k+1} detail")
            c.text(RX, y + bh, RW, h - bh, [[(l, {"size": 14, "color": "ink-sub"})] for l in dl], align="c", name=f"Track {k+1} detail text")
        else:
            lines = [[(n["title"], {"size": 16, "color": "ink", "bold": True})]] + [[(l, {"size": 14, "color": "ink-muted"})] for l in n.get("lines", [])]
            h = 18 + len(lines) * 22
            c.box(RX, cy - h / 2, RW, h, "white", radius=8, shadow="soft", line=HAIR, name=f"Track {k+1}")   # one width per column
            c.text(RX, cy - h / 2, RW, h, lines, align="c", name=f"Track {k+1} text")
        c.line(CX + CW, cy, RX, cy, color="line-strong", width=1, name=f"Track link {k+1}")
    for ch in chips:
        y, bh = bands[ch["step"]]
        c.box(CX + CW + 12, y + bh + 6, 24 + len(ch["text"]) * 13, 26, None, radius=13, line=OPTIONAL, name="Chip")
        c.text(CX + CW + 12, y + bh + 6, 24 + len(ch["text"]) * 13, 26, [[(ch["text"], {"size": 14, "bold": True, "color": "deep"})]], align="c", name="Chip text")

# ---------------------------------------------------------------- HTML emitter
def to_html(c):
    V = lambda k: f"#{COL[k]}" if k in COL else k
    out = []
    for kind, o in c.ops:
        if kind == "box":
            sh = {"soft": "box-shadow:var(--shadow-soft);", "md": "box-shadow:0 2px 4px rgba(0,48,47,.06),0 14px 30px rgba(0,48,47,.16);"}.get(o["shadow"], "")
            ln = o.get("line"); bd = f'border:{max(1, round(ln[1] * 4 / 3, 1))}px {"dashed" if ln[2] else "solid"} {V(ln[0])};' if ln else ""
            bgc = V(o["fill"]) if o["fill"] else "transparent"
            out.append(f'<div style="position:absolute;left:{o["x"]}px;top:{o["y"]:.1f}px;width:{o["w"]}px;height:{o["h"]:.1f}px;background:{bgc};border-radius:{o["radius"]}px;{bd}{sh}"></div>')
        elif kind == "text":
            js = {"l": "flex-start", "c": "center", "r": "flex-end"}[o["align"]]
            paras = "".join("<div>" + "".join(f'<span style="font-size:{st.get("size", o["size"])}px;color:{V(st.get("color", o["color"]))};font-weight:{700 if st.get("bold", o["bold"]) else 400}">{t}</span>' for t, st in p) + "</div>" for p in o["runs"])
            out.append(f'<div style="position:absolute;left:{o["x"]}px;top:{o["y"]:.1f}px;width:{o["w"]}px;height:{o["h"]:.1f}px;display:flex;flex-direction:column;justify-content:center;align-items:{js};text-align:{ {"l":"left","c":"center","r":"right"}[o["align"]] };line-height:1.4;white-space:nowrap">{paras}</div>')
        elif kind == "line":
            st = f'stroke="{V(o["color"])}" stroke-width="{o["width"]*1.33:.2f}" fill="none"' + (' stroke-dasharray="4 3"' if o["dash"] else "")
            if o["elbow"]:
                mx = (o["x1"] + o["x2"]) / 2
                d = f'M{o["x1"]} {o["y1"]:.1f} H{mx:.1f} V{o["y2"]:.1f} H{o["x2"]}'
            else:
                d = f'M{o["x1"]} {o["y1"]:.1f} L{o["x2"]} {o["y2"]:.1f}'
            out.append(f'<svg style="position:absolute;left:0;top:0;overflow:visible" width="1" height="1"><path d="{d}" {st}/></svg>')
        elif kind == "dot":
            out.append(f'<div style="position:absolute;left:{o["cx"]-o["r"]:.1f}px;top:{o["cy"]-o["r"]:.1f}px;width:{2*o["r"]}px;height:{2*o["r"]}px;border-radius:50%;background:{V(o["color"])}"></div>')
        elif kind == "tri":
            out.append(f'<svg style="position:absolute;left:{o["cx"]-o["w"]/2:.1f}px;top:{o["cy"]-o["h"]/2:.1f}px" width="{o["w"]}" height="{o["h"]}"><path d="M0 0 H{o["w"]} L{o["w"]/2} {o["h"]} Z" fill="{V(o["color"])}"/></svg>')
        elif kind == "check":
            s = o["s"]
            out.append(f'<svg style="position:absolute;left:{o["x"]}px;top:{o["y"]:.1f}px" width="{s}" height="{s}" viewBox="0 0 16 16"><rect width="16" height="16" rx="4" fill="#{COL['deep']}"/><path d="M4.2 8.3 L6.9 10.8 L11.8 5.4" stroke="#{COL['cream']}" stroke-width="1.9" fill="none" stroke-linecap="round" stroke-linejoin="round"/></svg>')
    return '<div style="position:absolute;inset:0">' + "".join(out) + "</div>"

# ---------------------------------------------------------------- PowerPoint emitter (needs build_pptx helpers in globals: px, rect, text, H, ns, etree, MSO_SHAPE...)
def to_pptx(c, s, g):
    px, H, ns, etree = g["px"], g["H"], g["ns"], g["etree"]
    from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.enum.dml import MSO_LINE
    from pptx.util import Pt
    A = '{%s}' % ns['a']
    def shadow(sh, kind):
        spPr = sh._element.spPr
        for e in spPr.findall(A + 'effectLst'): spPr.remove(e)
        eff = etree.SubElement(spPr, A + 'effectLst')
        if not kind: return
        blur, dist, alpha = {"soft": (15, 4.5, 9), "md": (22, 7, 16)}[kind]
        o = etree.SubElement(eff, A + 'outerShdw', blurRad=str(int(Pt(blur))), dist=str(int(Pt(dist))), dir='5400000', algn='t', rotWithShape='0')
        cl = etree.SubElement(o, A + 'srgbClr', val=COL['night']); etree.SubElement(cl, A + 'alpha', val=str(alpha * 1000))
    for kind, o in c.ops:
        if kind == "box":
            shp = MSO_SHAPE.ROUNDED_RECTANGLE if o["radius"] else MSO_SHAPE.RECTANGLE
            ln = o.get("line")
            sh = g["rect"](s, o["x"], o["y"], o["w"], o["h"], COL[o["fill"]] if o["fill"] else None, shp, line=COL[ln[0]] if ln else None, radius=o["radius"] or None)
            if ln:
                sh.line.width = Pt(ln[1])
                if ln[2]: sh.line.dash_style = MSO_LINE.DASH
            shadow(sh, o["shadow"]); sh.name = o["name"]
        elif kind == "text":
            al = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[o["align"]]
            paras = [tuple((t, {k: (COL[v] if k == "color" else (v * 0.75 if k == "size" else v)) for k, v in st.items()}) for t, st in p) for p in o["runs"]]
            tb = g["text"](s, o["x"], o["y"], o["w"], o["h"], paras, size=o["size"] * 0.75, color=COL[o["color"]], bold=o["bold"], align=al, anchor=MSO_ANCHOR.MIDDLE, spacing=1.15)
            tb.name = o["name"]
        elif kind == "line":
            ct = MSO_CONNECTOR.ELBOW if o["elbow"] else MSO_CONNECTOR.STRAIGHT
            ln = s.shapes.add_connector(ct, px(o["x1"]), px(o["y1"]), px(o["x2"]), px(o["y2"]))
            ln.line.color.rgb = H(COL[o["color"]]); ln.line.width = Pt(o["width"])
            if o["dash"]: ln.line.dash_style = MSO_LINE.DASH
            spPr = ln._element.spPr; etree.SubElement(spPr, A + 'effectLst')
            ln.name = o["name"]
        elif kind == "dot":
            sh = g["rect"](s, o["cx"] - o["r"], o["cy"] - o["r"], 2 * o["r"], 2 * o["r"], COL[o["color"]], MSO_SHAPE.OVAL); sh.name = o["name"]
        elif kind == "tri":
            sh = g["rect"](s, o["cx"] - o["w"] / 2, o["cy"] - o["h"] / 2, o["w"], o["h"], COL[o["color"]], MSO_SHAPE.ISOSCELES_TRIANGLE)
            sh.rotation = 180; sh.name = o["name"]
        elif kind == "check":
            sh = g["rect"](s, o["x"], o["y"], o["s"], o["s"], COL["deep"], MSO_SHAPE.ROUNDED_RECTANGLE, radius=4)
            g["text"](s, 0, 0, 0, 0, "✓", size=8.5, color=COL["cream"], bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=sh)
            for r in sh.text_frame.paragraphs[0].runs: r.font.name = "Segoe UI Symbol"
            sh.name = o["name"]
