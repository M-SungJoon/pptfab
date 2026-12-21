"""PPT-Fab layouts (brand book §2-2) — the fourth deck choice, next to colour theme, font set and cover design.

    FD_LAYOUT=default | glass | editorial | geometric          (fd_presets.LAYOUTS)

A layout is the frame of every slide: cover, agenda, divider, the body header, the key-message bar, page number,
logo place and the body zone. Colours (FD_PALETTE), fonts (FD_FONT) and cover art (THEME) are the same in every layout.
The designs are the approved HTML drafts in dist/layout-preview (src/slides.css, `.sl.G` · `.sl.E` · `.sl.Q`);
sizes below are their CSS px on the 1280×720 grid (font pt = px × 0.75).

    import fd_layouts as FL
    FL.set_logos(light=LOGO, dark=LOGO_DARK)       # before FM.build: which CI slots to leave
    L = FM.build(prs, chapters, theme=THEME, logo=bool(LOGO), doc=DOC)   # FM.build calls FL.build for non-default
    FL.SK.cover(s, INFO, slots)                    # cover text block of the chosen layout (slide content)
    FL.SK.agenda(s, CHAPTERS, slots)               # agenda rows
    FL.SK.divider(s, items)                        # sub-items under a divider title
    FL.SK.body(s, kind, data, slots)               # stage 3: ov · sv · pr · wf · rk drawn for the layout (fd_bodies.py)
    FL.fit_body(prs, slots)                        # map the other default-zone body blocks into the layout's zone

Masters keep the brand-book structure (§2-1): common master (표지 · 표지 사진 · 목차) + one master per chapter
(간지 · 본문 · 본문 + 키 메시지). Slides carry only title, key-message sentence and body shapes.
Effects PowerPoint cannot draw (CSS backdrop blur, blurred light blobs, multiply-blended facets over the cover art)
are baked once into pictures per colour theme (cached in %TEMP%/ppt-fab-layouts) — every text stays editable.
"""
import os, json, hashlib, tempfile
from pathlib import Path
from lxml import etree
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

import fd_presets as FP
import fd_master as FM
from fd_master import px, H, A, P, rect, text, weight, logo_slot, shade

C, MODE = FP.C, FP.MODE
LIGHT = MODE == "light"
F = lambda v: v * 0.75                      # CSS px -> pt
W_ = "FFFFFF"
mix = FP.mix
DEEP, DEEP2, TEAL, TEAL1, TEAL2, TINT2, SAGE = (C[k] for k in ("DEEP", "DEEP2", "TEAL", "TEAL1", "TEAL2", "TINT2", "SAGE"))
MUTED, LINE, ROWLINE, ACCINK, ACCBAR, ONACCBAR, ATINT = (C[k] for k in ("MUTED", "LINE", "ROWLINE", "ACCINK", "ACCBAR", "ONACCBAR", "ATINT"))
SURF, ONSURF, ONSURF2, ONSURF3, CREAM, NIGHT = (C[k] for k in ("SURF", "ONSURF", "ONSURF2", "ONSURF3", "CREAM", "NIGHT"))
INK = "1E1E1E"
EMW = ACCBAR if LIGHT else ACCINK           # accent word on white (CSS --EMW)
QA = SAGE if LIGHT else C["HILITE"]          # accent numbers on the geometric deep band (CSS --QA)
GLINE, GLIGHT = mix(W_, DEEP, .14), mix(W_, DEEP, .055)    # geometric --g-line / --g-light
# glass cover / divider ground (CSS --CV*): dark themes = night ground + white text, light themes = paper + deep text
CVG0 = CREAM if LIGHT else NIGHT
CVT = DEEP if LIGHT else W_
CVS = MUTED if LIGHT else mix(CVG0, W_, .74)
CVA = ACCBAR if LIGHT else C["HILITE"]
GL_A, GB_A = (58, 95) if LIGHT else (8, 24)          # glass panel fill / border, % white
CVGB = mix(CVG0, W_, GB_A / 100)                     # the panel border as a solid colour (rules inside panels)

LOGOS = {"light": False, "dark": False}
def set_logos(light=None, dark=None):
    """Which client CI files the deck has: a ground with no matching file gets no slot (and no text) — brand book §8."""
    LOGOS["light"], LOGOS["dark"] = bool(light), bool(dark)

# ---------------------------------------------------------------- small drawing helpers
def alpha(sh, a):
    """Transparency on a shape's solid fill (a = opacity %)."""
    if a >= 100: return sh
    clr = sh._element.spPr.find(A + 'solidFill')[0]
    for e in clr.findall(A + 'alpha'): clr.remove(e)
    etree.SubElement(clr, A + 'alpha').set('val', str(int(a * 1000)))
    return sh

def line(sh, col, w=1, a=100):
    sh.line.color.rgb = H(col); sh.line.width = Pt(w * 0.75)
    if a < 100:
        clr = sh._element.spPr.find(A + 'ln').find(A + 'solidFill')[0]
        etree.SubElement(clr, A + 'alpha').set('val', str(int(a * 1000)))
    return sh

def shadow(sh, blur, dist, col="000000", a=25, ang=90):
    """Outer shadow (CSS box-shadow, spread folded into a shorter distance)."""
    eff = FM.no_effect(sh)._element.spPr.find(A + 'effectLst')
    sd = etree.SubElement(eff, A + 'outerShdw', blurRad=str(int(px(blur))), dist=str(int(px(dist))),
                          dir=str(ang * 60000), algn='t', rotWithShape='0')
    etree.SubElement(etree.SubElement(sd, A + 'srgbClr', val=col), A + 'alpha').set('val', str(int(a * 1000)))
    return sh

def text_alpha(tb, a):
    """Opacity % on every run colour of a text box (ghost numbers that must read on any ground)."""
    for clr in tb._element.iter(A + 'srgbClr'):
        if clr.getparent().tag == A + 'solidFill' and clr.getparent().getparent().tag == A + 'rPr':
            for e in clr.findall(A + 'alpha'): clr.remove(e)
            etree.SubElement(clr, A + 'alpha').set('val', str(int(a * 1000)))
    return tb

def ls(tb, v):
    """Letter spacing (CSS px) on every run of a text box."""
    for r in tb._element.iter(A + 'r'):
        rpr = r.find(A + 'rPr')
        if rpr is not None: rpr.set('spc', str(int(round(v * 75))))
    for f in tb._element.iter(A + 'fld'):
        rpr = f.find(A + 'rPr')
        if rpr is not None: rpr.set('spc', str(int(round(v * 75))))
    return tb

def T(s, x, y, w, h, runs, size, color=INK, wt=500, spc=0, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, lh=1.2, name=None, shape=None):
    """Text in CSS units: size in px, weight 400–800, letter spacing spc in px, CSS line-height lh."""
    def conv(seg):
        t, o = seg if isinstance(seg, tuple) else (seg, {})
        o = dict(o)
        if 'px' in o: o['size'] = F(o.pop('px'))
        o.setdefault('w', wt)
        return (t, o)
    def para(p):
        if isinstance(p, tuple) and p and isinstance(p[0], tuple): return tuple(conv(x) for x in p)
        return (conv(p),)
    paras = [para(p) for p in (runs if isinstance(runs, list) else [runs])]
    tb = text(s, x, y, w, h, paras, size=F(size), color=color, align=align, anchor=anchor, spacing=lh / 1.2, shape=shape)
    if spc: ls(tb, spc)
    if name: tb.name = name
    return tb

def pnum(s, x, y, w, h, size, color, wt=700, align=PP_ALIGN.RIGHT, spc=0, anchor=MSO_ANCHOR.TOP):
    tb = FM.page_number(s, x, y, w, h, color=color, size=F(size), align=align, anchor=anchor)
    for f in tb._element.iter(A + 'fld'): weight(f.find(A + 'rPr'), wt)
    if spc: ls(tb, spc)
    return tb

def poly(s, pts, col, a=100, name=None):
    """Filled polygon (px points) with no line."""
    ff = s.shapes.build_freeform(int(px(pts[0][0])), int(px(pts[0][1])), scale=1.0)
    ff.add_line_segments([(int(px(x)), int(px(y))) for x, y in pts[1:]], close=True)
    sh = ff.convert_to_shape()
    sh.fill.solid(); sh.fill.fore_color.rgb = H(col); alpha(sh, a)
    sh.line.fill.background(); FM.no_effect(sh)
    if name: sh.name = name
    return sh

def picture(s, path, x, y, w, h, halign="right", name=None):
    """Picture cropped to fill a box like CSS background-size:cover (right- or centre-aligned, vertically centred)."""
    from PIL import Image
    iw, ih = Image.open(path).size
    k = max(w / iw, h / ih); sw, sh_ = iw * k, ih * k
    p = s.shapes.add_picture(str(path), px(x), px(y), px(w), px(h))
    cx = (sw - w) / sw if sw > w else 0
    if halign == "right": p.crop_left, p.crop_right = cx, 0
    else: p.crop_left = p.crop_right = cx / 2
    cy = (sh_ - h) / sh_ if sh_ > h else 0
    p.crop_top = p.crop_bottom = cy / 2
    if name: p.name = name
    return p

def glass(s, x, y, w, h, r, fill=W_, fa=60, border=W_, ba=85, sh=(24, 8, DEEP, 22), name=None):
    """Glass panel: translucent fill + light border + soft shadow (CSS .gp / .gl without the backdrop blur)."""
    g = rect(s, x, y, w, h, fill, MSO_SHAPE.ROUNDED_RECTANGLE, radius=r)
    alpha(g, fa); line(g, border, 1, ba)
    if sh: shadow(g, *sh)
    if name: g.name = name
    return g

def slide_no(s):
    sl = s.part.package.presentation_part.presentation.slides
    return [x.slide_id for x in sl].index(s.slide_id) + 1

def logo_block(s, x, y, w, ground, size=18, color=None, sub=None, align=PP_ALIGN.RIGHT, slot_h=28, conf=True, wt=800):
    """CI place: a slot for fd_finish.ps1 when the deck has a CI file for this ground, else 'CI·Logo' text when the
    deck has no CI at all, else nothing (no reverse CI → no logo on a dark ground)."""
    has = LOGOS["dark"] if ground == "dark" else LOGOS["light"]
    left = " · left" if align == PP_ALIGN.LEFT else ""
    if has: return logo_slot(s, x, y, w, slot_h, ("Logo slot (dark)" if ground == "dark" else "Logo slot") + left)
    if LOGOS["dark"] or LOGOS["light"]: return None
    runs = [(("CI·Logo", {'px': size, 'w': wt, 'color': color}),)]
    if conf: runs.append((("CONFIDENTIAL", {'px': 7, 'w': 600, 'color': sub}),))
    tb = T(s, x, y, w, slot_h + 4, runs, size, color, wt, align=align, lh=1.05, name="Logo slot")
    for p in tb.text_frame.paragraphs[1:]:
        p.space_before = Pt(2)
        for r in p.runs: r.font._rPr.set('spc', str(int(0.98 * 75)))
    return tb

# ---------------------------------------------------------------- baked pictures (cached per colour theme)
def _cache(kind, stamp, make):
    key = hashlib.sha1(json.dumps([kind, C, stamp], sort_keys=True, default=str).encode()).hexdigest()[:10]
    out = Path(tempfile.gettempdir()) / "ppt-fab-layouts" / f"{FP.PALETTE_ID}-{kind}-{key}.jpg"
    if not out.exists():
        out.parent.mkdir(parents=True, exist_ok=True)
        tmp = out.with_name(out.stem + f".{os.getpid()}.tmp.jpg")
        make().convert("RGB").save(tmp, quality=93)
        os.replace(tmp, out)
    return str(out)

def _rgb(h): return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))

def glass_ground(blobs, kind):
    """TINT2 ground with blurred light blobs (CSS .G .bl, filter blur 64px)."""
    def make():
        import numpy as np
        from PIL import Image, ImageDraw, ImageFilter
        S = .5; Wd, Hd, pad = int(1280 * S), int(720 * S), int(320 * S)
        img = np.ones((Hd + 2 * pad, Wd + 2 * pad, 3)) * np.array(_rgb(TINT2), float)
        for x, y, w, h, col, op in blobs:
            m = Image.new('L', (Wd + 2 * pad, Hd + 2 * pad), 0)
            ImageDraw.Draw(m).ellipse([pad + x * S, pad + y * S, pad + (x + w) * S, pad + (y + h) * S], fill=255)
            a = np.asarray(m.filter(ImageFilter.GaussianBlur(64 * S)), float)[..., None] / 255 * op
            img = img * (1 - a) + np.array(_rgb(col), float) * a
        im = Image.fromarray(img[pad:pad + Hd, pad:pad + Wd].clip(0, 255).astype('uint8'))
        return im.resize((1280, 720), Image.BICUBIC)
    return _cache(kind, blobs, make)

FACETS = (((27, 0), (100, 0), (100, 100), (0, 100)), ((44, 0), (74, 0), (56, 100), (14, 100)),
          ((74, 0), (100, 0), (100, 100), (56, 100)), ((44, 0), (74, 0), (56, 100)))
FACET_COLS = (DEEP2, TEAL1, TEAL2, DEEP2)

def geo_art(src, Wd, Hd, img_x, ops, kind):
    """Geometric cover / divider art: deep ground + cover-design picture clipped to the facet slant + the four facets
    multiply-blended over it (CSS .qband / .qdvimg + .qdvf)."""
    def make():
        import numpy as np
        from PIL import Image, ImageDraw
        img = np.ones((Hd, Wd, 3)) * np.array(_rgb(DEEP), float)
        iw = Wd - img_x
        pic = Image.open(src).convert("RGB")
        k = max(iw / pic.width, Hd / pic.height)
        pic = pic.resize((round(pic.width * k), round(pic.height * k)), Image.LANCZOS)
        top = (pic.height - Hd) // 2
        pic = np.asarray(pic.crop((pic.width - iw, top, pic.width, top + Hd)), float)
        m = Image.new('L', (iw, Hd), 0)
        ImageDraw.Draw(m).polygon([(.27 * iw, 0), (iw, 0), (iw, Hd), (0, Hd)], fill=255)
        a = np.asarray(m, float)[..., None] / 255
        img[:, img_x:] = img[:, img_x:] * (1 - a) + pic * a
        fx, fw = Wd - 760, 760
        for pts, col, op in zip(FACETS, FACET_COLS, ops):
            m = Image.new('L', (Wd, Hd), 0)
            ImageDraw.Draw(m).polygon([(fx + fw * u / 100, Hd * v / 100) for u, v in pts], fill=255)
            a = np.asarray(m, float)[..., None] / 255 * op
            img = img * (1 - a) + img * np.array(_rgb(col), float) / 255 * a
        return Image.fromarray(img.clip(0, 255).astype('uint8'))
    return _cache(kind, [str(src), int(Path(src).stat().st_mtime), Wd, Hd, img_x, ops], make)

# ---------------------------------------------------------------- the layouts
NATIVE = set()                                  # slide ids whose body the layout drew itself (fit_body leaves them)

class Default:
    """The original PPT-Fab frame — masters by fd_master.build(); these helpers are the starter's own blocks."""
    id = "default"

    def body(self, s, kind, data, slots):
        """Draw a body pattern in this layout's own design; False = not drawn here (the caller draws the default)."""
        if self.id == "default": return False
        import fd_bodies
        fn = fd_bodies.DRAW.get(self.id, {}).get(kind)
        if not fn: return False
        fn(s, data, slots); NATIVE.add(s.slide_id)
        return True

    def cover_text(self, s, info, sub_color):
        c = rect(s, 64, 60, 92, 28, ACCBAR, MSO_SHAPE.ROUNDED_RECTANGLE, radius=4)
        text(s, 0, 0, 0, 0, info["badge"], size=11, color=ONACCBAR, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=c)
        text(s, 172, 60, 400, 28, info["eye"], size=12, color=C["HILITE"], bold=True, anchor=MSO_ANCHOR.MIDDLE)
        text(s, 64, 220, 820, 160, list(info["title"]), size=45, color=ONSURF, bold=True, spacing=1.1)
        text(s, 64, 400, 700, 32, info["sub"], size=18, color=sub_color, bold=True)
        for i, (k, v) in enumerate(info["meta"]):
            text(s, 64 + i * 180, 592, 170, 56, [((k, {'size': 10.5, 'color': C["HILITE"], 'bold': True}),), ((v, {'size': 14, 'color': ONSURF2}),)], spacing=1.3)

    def cover(self, s, info, slots=None):
        self.cover_text(s, info, ONSURF3)
        rect(s, 64, 452, 64, 4, ACCBAR)
        if LOGOS["dark"]: logo_slot(s, 1064, 614, 152, 40, "Logo slot (dark)")     # reverse CI only; no reverse → no cover logo
        elif not LOGOS["light"]: text(s, 1000, 618, 216, 30, "CI·Logo", size=16.5, color=ONSURF, bold=True, align=PP_ALIGN.RIGHT)

    def agenda(self, s, chapters, slots=None):
        RH = 176                                               # row pitch: 3 rows end at y 648 (no empty band)
        for i, (n, t, subs) in enumerate(chapters):
            y = 120 + i * RH
            text(s, 480, y + 50, 80, 60, n, size=33, color=ACCINK, bold=True)
            text(s, 576, y + 48, 640, 40, t, size=24, color=DEEP, bold=True)
            text(s, 576, y + 96, 640, 28, " · ".join(subs), size=14, color="4D4D4D")
            rect(s, 480, y + RH, 736, 1, LINE)

    def divider(self, s, items):
        text(s, 64, 470, 600, 140, [((n + "   ", {'color': C["HILITE"], 'bold': True}), (t, {})) for n, t in items], size=16, color=ONSURF2, spacing=1.5)


class Base(Default):
    """Shared master plumbing for the drawn layouts. Subclasses define the drawing hooks."""
    TITLE = (48, 58, 1000, 44, 32, DEEP, -0.6)        # x, y, w, h, size px, colour, letter spacing px
    KEY = (200, 656, 936, 64, 20, DEEP)                # key-message placeholder
    KEYBG = W_                                         # bar ground the emphasis run must read on
    GROUND = {}                                        # layout name -> background colour

    def keyhi(self):
        return FP._darken_until(ACCINK, self.KEYBG, 4.5)

    def build(self, prs, chapters, theme, logo, doc):
        self.doc, self.chapters = doc, chapters
        TH = str(FM.theme_dir(theme)) + "/" + theme
        self.TH = TH
        T = prs.slide_master
        tree = T.shapes._spTree
        FM._clear(tree, keep_title=True)
        title = next(sp for sp in tree.iter(P + 'sp') if sp.find('.//' + P + 'ph') is not None)
        spPr = title.find(P + 'spPr')
        for c in list(spPr): spPr.remove(c)
        x, y, w, h, sz, col, spc = self.TITLE
        xf = etree.SubElement(spPr, A + 'xfrm')
        etree.SubElement(xf, A + 'off', x=str(px(x)), y=str(px(y))); etree.SubElement(xf, A + 'ext', cx=str(px(w)), cy=str(px(h)))
        bp = title.find('.//' + A + 'bodyPr')
        for k in list(bp.attrib): del bp.attrib[k]
        for c in list(bp): bp.remove(c)
        bp.attrib.update({'lIns': '0', 'tIns': '0', 'rIns': '0', 'bIns': '0', 'anchor': 't'}); etree.SubElement(bp, A + 'noAutofit')
        ts = T._element.find(P + 'txStyles').find(P + 'titleStyle')
        for c in list(ts): ts.remove(c)
        ts.append(FM._lvl1(F(sz), col, spc=int(round(spc * 75))))

        names = ["표지", "표지 사진", "목차", "간지", "본문", "본문 + 키 메시지"]
        lays = list(T.slide_layouts)
        for l in lays[len(names):]: T.slide_layouts.remove(l)
        lays = list(T.slide_layouts)
        for l, n in zip(lays, names):
            FM._name(l, n); FM._clear(l.shapes._spTree)
        cover, photo, agenda, divider, body, barl = lays
        for l in (cover, photo, agenda, divider): l._element.set('showMasterSp', '0')
        g = dict({"표지 사진": SURF}, **self.GROUND)
        for l in lays:
            if l.name in g: self._bg(l, g[l.name])
        FM._draw(prs, cover, self.d_cover)
        FM._draw(prs, agenda, self.d_agenda)
        FM._draw(prs, divider, self.d_divider)
        x, y, w, h, sz, col = self.DIV_TITLE
        FM._ph(divider.shapes._spTree, "title", "Chapter title", xywh=(x, y, w, h), lst=FM._lvl1(F(sz), col, spc=int(round(self.DIV_SPC * 75))))
        for l in (body, barl): FM._ph(l.shapes._spTree, "title", "Title")
        FM._draw(prs, body, self.d_body)
        FM._draw(prs, barl, self.d_bar)
        x, y, w, h, sz, col = self.KEY
        FM._ph(barl.shapes._spTree, "body", "Key message", idx=13, xywh=(x, y, w, h), lst=FM._lvl1(F(sz), col, w=700, algn='l'),
               prompt="결론 문장 — 강조 구절 하나만 강조색", anchor='ctr')
        for l in lays: FM._renumber(l.shapes._spTree)

        out = {}
        for i, ch in enumerate(chapters):
            num, name = ch[0], ch[1]
            m = FM._clone_master(prs, T)
            tag = f"{num} {name}"
            FM._name(m, tag); FM._theme_name(m, tag)
            for l in list(m.slide_layouts):
                if l.name in ("표지", "표지 사진", "목차"): m.slide_layouts.remove(l)
            FM._draw(prs, m, lambda s, i=i: self.head(s, i))
            mt = m.shapes._spTree                                  # art behind the title placeholder
            for el in list(mt)[2:]:
                if el.find('.//' + P + 'ph') is not None: mt.remove(el); mt.append(el)
            FM._renumber(mt)
            for l in m.slide_layouts:
                for t in l.shapes._spTree.iter(A + 't'):
                    if t.text and "{NUM}" in t.text: t.text = t.text.replace("{NUM}", f"{i + 1:02d}")
            out[i] = {l.name: l for l in m.slide_layouts}
        for l in list(T.slide_layouts):
            if l.name in ("간지", "본문", "본문 + 키 메시지"): T.slide_layouts.remove(l)
        FM._name(T, "PPT-Fab · 공통"); FM._theme_name(T, "PPT-Fab · 공통")
        out["공통"] = {l.name: l for l in T.slide_layouts}
        FM._renumber_ids(prs)
        FM.KEYHI = self.keyhi()
        return out

    @staticmethod
    def _bg(l, col):
        bgx = l._element.cSld.find(P + 'bg')
        if bgx is not None: l._element.cSld.remove(bgx)
        b = etree.Element(P + 'bg'); bpr = etree.SubElement(b, P + 'bgPr')
        etree.SubElement(etree.SubElement(bpr, A + 'solidFill'), A + 'srgbClr', val=col); etree.SubElement(bpr, A + 'effectLst')
        l._element.cSld.insert(0, b)


# ======================================================== 글래스 (G)
BLOBS_BODY = ((800, -220, 640, 520, TEAL, .34), (-180, 500, 560, 460, SAGE, .5), (589, 630, 280, 220, ACCBAR, .18))
BLOBS_TOC = ((840, -240, 640, 520, TEAL, .34), (260, 500, 560, 460, SAGE, .5), (589, 630, 280, 220, ACCBAR, .18))

class Glass(Base):
    id = "glass"
    TITLE = (56, 72, 1000, 40, 32, DEEP, -0.6)
    KEY = (224, 624, 924, 60, 20, DEEP)
    KEYBG = mix(TINT2, W_, .6)
    GROUND = {"표지": CVG0, "간지": CVG0, "목차": TINT2}
    DIV_TITLE = (101, 356, 470, 60, 42, CVT)
    DIV_SPC = -1

    def _square(self, s):
        """The big rotated glass square in the corner (CSS .G .sq)."""
        q = rect(s, 950, -170, 440, 440, W_, MSO_SHAPE.ROUNDED_RECTANGLE, radius=72)
        FM.grad(q, ((0, W_, 55), (100, W_, 6)), ang=2700000)
        line(q, W_, 1, 75); FM.no_effect(q)
        q.rotation = 14; q.name = "Glass square"

    def head(self, s, i):
        s.shapes.add_picture(glass_ground(BLOBS_BODY, "glass-body"), 0, 0, px(1280), px(720)).name = "Glass ground"
        self._square(s)
        c = rect(s, 56, 32, 30, 30, DEEP, MSO_SHAPE.OVAL)
        T(s, 0, 0, 0, 0, f"{i + 1:02d}", 13, W_, 800, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=c)
        c.name = "Chapter badge"
        T(s, 96, 32, 700, 30, self.chapters[i][1], 14, TEAL, 700, anchor=MSO_ANCHOR.MIDDLE, name="Section tag")
        logo_block(s, 1072, 32, 152, "light", color=DEEP, sub=MUTED)
        if self.doc: T(s, 56, 691, 900, 16, self.doc, 11, MUTED, 400, name="Document name")

    def d_body(self, s):
        pnum(s, 1124, 690, 100, 18, 13, DEEP)

    def d_bar(self, s):
        glass(s, 56, 624, 1168, 60, 16, name="Key message bar")
        rect(s, 85, 650, 8, 8, ACCBAR, MSO_SHAPE.OVAL).name = "Key message dot"
        T(s, 103, 624, 120, 60, "KEY MESSAGE", 12, TEAL, 800, spc=1.2, anchor=MSO_ANCHOR.MIDDLE, name="Key message label")
        pnum(s, 1124, 624, 71, 60, 14, MUTED, anchor=MSO_ANCHOR.MIDDLE)

    def d_cover(self, s):
        picture(s, self.TH + "-cover.jpg", 0, 0, 1280, 720, name="Theme cover")
        shade(s, 0, 0, 1280, 720, ((0, 78), (48, 30), (70, 0)), col=CVG0)
        glass(s, 56, 96, 640, 322, 24, fa=GL_A, ba=GB_A, sh=(30, 12, "000000", 0 if LIGHT else 28), name="Cover panel")
        glass(s, 56, 586, 443, 78, 18, fa=GL_A, ba=GB_A, sh=(30, 12, "000000", 0 if LIGHT else 28), name="Cover info panel")

    def d_agenda(self, s):
        s.shapes.add_picture(glass_ground(BLOBS_TOC, "glass-toc"), 0, 0, px(1280), px(720)).name = "Glass ground"
        picture(s, self.TH + "-agenda.jpg", 0, 0, 380, 720, halign="center", name="Theme agenda")
        T(s, 48, 62, 320, 50, "Contents", 44, CVT, 800, spc=-0.8, lh=1.1)
        T(s, 48, 122, 320, 25, "발표 순서", 17, CVA, 700)
        pnum(s, 1124, 677, 100, 19, 13, MUTED)

    def d_divider(self, s):
        picture(s, self.TH + "-divider.jpg", 0, 0, 1280, 720, name="Theme divider")
        shade(s, 0, 0, 1280, 720, ((0, 78), (48, 30), (70, 0)), col=CVG0)
        glass(s, 56, 127, 560, 467, 24, fa=GL_A, ba=GB_A, sh=(30, 12, "000000", 0 if LIGHT else 28), name="Divider panel")
        T(s, 101, 160, 300, 18, "CHAPTER", 13, CVS, 800, spc=1.82)
        T(s, 95, 206, 470, 150, "{NUM}", 150, CVA, 800, spc=-6, lh=.92, name="Chapter number")
        rect(s, 101, 439, 470, 1, CVGB).name = "Divider rule"
        pnum(s, 1124, 677, 100, 19, 13, CVS)

    def cover(self, s, info, slots=None):
        b = rect(s, 97, 133, 73, 27, CVA, MSO_SHAPE.ROUNDED_RECTANGLE, radius=13.5)
        T(s, 0, 0, 0, 0, info["badge"], 13, ONACCBAR, 700, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=b)
        T(s, 184, 133, 460, 27, info["eye"], 13, CVA, 700, spc=1.04, anchor=MSO_ANCHOR.MIDDLE)
        T(s, 97, 186, 580, 124, list(info["title"]), 48, CVT, 800, spc=-1.2, lh=1.22, name="Cover title")
        T(s, 97, 325, 580, 32, info["sub"], 22, CVT, 600)
        rect(s, 97, 379, 48, 4, CVA, MSO_SHAPE.ROUNDED_RECTANGLE, radius=2)
        xs = (93, 252, 402)
        for j, (k, v) in enumerate(info["meta"][:3]):
            if j: rect(s, xs[j] - 29, 603, 1, 44, CVGB)
            T(s, xs[j], 601, 150, 18, k, 12, CVA, 800, spc=1.2)
            T(s, xs[j], 621, 150, 26, v, 17, CVT, 600)
        logo_block(s, 1072, 32, 152, "light" if LIGHT else "dark", color=CVT, sub=CVS)

    def agenda(self, s, chapters, slots=None):
        n = len(chapters); top, bot, gap = 96, 624, 20
        h = (bot - top - gap * (n - 1)) / n
        card = mix(TINT2, W_, .6)
        for i, (r, t, subs) in enumerate(chapters):
            y = top + i * (h + gap); cy = y + h / 2
            glass(s, 440, y, 776, h, 20, name=f"Agenda card {i + 1}")
            c = rect(s, 471, cy - 30, 60, 60, TEAL, MSO_SHAPE.OVAL)       # agenda: no amber — every chapter weighs the same
            shadow(c, 14, 4, TEAL, 35)
            T(s, 0, 0, 0, 0, r, 24, W_, 800, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=c)
            T(s, 559, cy - 36, 520, 38, t, 26, DEEP, 800, spc=-0.5)
            T(s, 559, cy + 7, 520, 24, " · ".join(subs), 15, MUTED, 400)
            g = T(s, 1059, cy - 33, 120, 64, f"{i + 1:02d}", 44, DEEP, 800, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
            text_alpha(g, 16)

    def divider(self, s, items):
        pitch = 34 if len(items) <= 3 else 29
        for k, (n, t) in enumerate(items):
            T(s, 101, 456 + k * pitch, 470, 26, ((n + "  ", {'color': CVA, 'w': 800}), (t, {})), 18, CVT, 600)


# ======================================================== 에디토리얼·레일 (E)
class Editorial(Base):
    id = "editorial"
    TITLE = (260, 34, 964, 40, 31, DEEP, -0.65)
    KEY = (352, 626, 870, 48, 18.5, DEEP)
    KEYBG = W_
    GROUND = {"표지": W_, "간지": W_, "목차": W_}
    DIV_TITLE = (88, 368, 640, 66, 46, DEEP)
    DIV_SPC = -1.2

    def keyhi(self): return FP._darken_until(EMW, W_, 4.5)

    def head(self, s, i):
        rect(s, 0, 0, 208, 720, SURF).name = "Rail"
        T(s, 22, 38, 166, 16, f"PART {i + 1:02d}", 10.5, mix(SURF, ONSURF3, .7), 700, spc=2.1)
        T(s, 22, 57, 166, 48, self.chapters[i][1], 21, ONSURF, 800, spc=-0.63, lh=1.28, name="Section tag")
        rect(s, 22, 107, 166, 1, mix(SURF, ONSURF, .2))
        y = 135
        for j, ch in enumerate(self.chapters):
            if j == i:
                T(s, 22, y + 2, 22, 21, f"{j + 1:02d}", 12, mix(SURF, ONSURF2, .85), 700)
                T(s, 46, y, 142, 21, ch[1], 14.5, ONSURF, 800, spc=-0.22)
                rect(s, 22, y + 29, 166, 1, mix(SURF, ONSURF, .32))
                y += 30
                subs = list(ch[2]) if len(ch) > 2 else []
                if subs:
                    sy = y + 11; y0 = sy
                    for t in subs:
                        lines = 2 if len(t) * 11.2 > 140 else 1
                        T(s, 44, sy, 144, 16 * lines, t, 11.5, mix(SURF, ONSURF3, .56), 400, spc=-0.23, lh=1.38)
                        sy += 16 * lines + 8
                    rect(s, 29, y0 - 2, 1, sy - y0 - 4, mix(SURF, ONSURF, .24))
                    y = sy - 4
                y += 22
            else:
                c = mix(SURF, ONSURF3, .48)
                T(s, 22, y + 1, 22, 19, f"{j + 1:02d}", 11, c, 700)
                T(s, 46, y, 142, 19, ch[1], 13, c, 600, spc=-0.2)
                y += 35
        rect(s, 22, 609, 166, 1, mix(SURF, ONSURF, .16))
        if self.doc: T(s, 22, 625, 166, 34, self.doc, 11, mix(SURF, ONSURF2, .75), 400, lh=1.45, name="Document name")
        logo_block(s, 22, 668, 166, "light" if LIGHT else "dark", size=14, color=ONSURF, sub=ONSURF3, align=PP_ALIGN.LEFT, slot_h=24)

    def d_body(self, s):
        pnum(s, 1124, 685, 100, 18, 12.5, MUTED, spc=0.6)

    def d_bar(self, s):
        rect(s, 260, 626, 964, 1.5, DEEP).name = "Key message rule"
        rect(s, 260, 673, 964, 1, LINE).name = "Key message rule (bottom)"
        T(s, 262, 626, 90, 48, "SUMMARY", 10.5, TEAL, 800, spc=1.68, anchor=MSO_ANCHOR.MIDDLE, name="Key message label")
        pnum(s, 1124, 685, 100, 18, 12.5, MUTED, spc=0.6)

    def d_cover(self, s):
        picture(s, self.TH + "-cover.jpg", 836, 0, 444, 720, name="Theme cover")
        shade(s, 836, 660, 444, 60, ((0, 0), (100, 70)), ang=5400000, col=CVG0)

    def d_agenda(self, s):
        T(s, 88, 52, 300, 18, "CONTENTS", 12, TEAL, 800, spc=2.16)
        T(s, 88, 70, 600, 44, "발표 순서", 36, DEEP, 800, spc=-0.65)
        logo_block(s, 1072, 56, 152, "light", color=DEEP, sub=MUTED)
        rect(s, 88, 150, 1136, 1.5, DEEP).name = "Agenda rule"
        pnum(s, 1124, 685, 100, 18, 12.5, MUTED, spc=0.6)

    def d_divider(self, s):
        picture(s, self.TH + "-divider.jpg", 836, 0, 444, 720, name="Theme divider")
        T(s, 88, 140, 300, 18, "PART {NUM}", 12, TEAL, 800, spc=2.16, name="Chapter label")
        T(s, 80, 188, 700, 175, "{NUM}", 180, EMW, 800, spc=-8, lh=.9, name="Chapter number")
        rect(s, 88, 455, 640, 1.5, DEEP).name = "Divider rule"
        pnum(s, 1124, 685, 100, 18, 12.5, MUTED, spc=0.6)

    def cover(self, s, info, slots=None):
        b = rect(s, 88, 165, 66, 27, DEEP)
        T(s, 0, 0, 0, 0, info["badge"], 12, W_, 800, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=b)
        T(s, 168, 165, 500, 27, info["eye"], 12, TEAL, 800, spc=1.68, anchor=MSO_ANCHOR.MIDDLE)
        rect(s, 88, 221, 640, 1.5, DEEP)
        T(s, 88, 244, 680, 125, list(info["title"]), 50, DEEP, 800, spc=-1.2, lh=1.22, name="Cover title")
        T(s, 88, 386, 640, 30, info["sub"], 21, "333333", 600)
        rect(s, 88, 480, 640, 1, LINE); rect(s, 88, 554, 640, 1, LINE)
        xs = (88, 318, 532)
        for j, (k, v) in enumerate(info["meta"][:3]):
            if j: rect(s, xs[j] - 17, 481, 1, 73, LINE)
            T(s, xs[j], 494, 190, 16, k, 11, MUTED, 800, spc=1.54)
            T(s, xs[j], 514, 190, 26, v, 17, DEEP, 700)
        if self.doc_name(info): T(s, 88, 666, 480, 18, self.doc_name(info), 12, MUTED, 400)
        logo_block(s, 576, 656, 152, "light", color=DEEP, sub=MUTED)
        T(s, 856, 688, 404, 18, info.get("caption", "Fig. 00 · 사업 대상지 개념 이미지"), 12, CVT, 600)

    @staticmethod
    def doc_name(info): return info.get("doc", "")

    def agenda(self, s, chapters, slots=None):
        n = len(chapters); top, bot = 151, 636
        h = (bot - top) / n
        for i, (r, t, subs) in enumerate(chapters):
            y = top + i * h; cy = y + h / 2
            T(s, 88, cy - 38, 150, 74, f"{i + 1:02d}", 72, DEEP, 800, spc=-2, lh=1.0)
            T(s, 238, cy - 25, 560, 16, f"PART {i + 1:02d}", 11, TEAL, 800, spc=1.76)
            T(s, 238, cy - 7, 560, 36, t, 27, DEEP, 800, spc=-0.6)
            L = len(subs) * 28 - 6
            rect(s, 804, cy - L / 2, 1, L, LINE)
            for k, x in enumerate(subs):
                iy = cy - L / 2 + k * 28
                rect(s, 829, iy + 10, 7, 1.5, TEAL)
                T(s, 843, iy, 380, 22, x, 15, "333333", 400)
            rect(s, 88, y + h - 1, 1136, 1, LINE)

    def divider(self, s, items):
        for k, (n, t) in enumerate(items):
            y = 456 + k * 52
            T(s, 88, y + 12, 44, 26, n, 18, TEAL, 800)
            T(s, 135, y + 12, 590, 26, t, 18, "222222", 600)
            rect(s, 88, y + 51, 640, 1, LINE)


# ======================================================== 기하학 프레임 (Q)
class Geometric(Base):
    id = "geometric"
    TITLE = (48, 46, 1060, 48, 40, W_, -1.48)
    KEY = (220, 654, 945, 66, 22, DEEP)
    KEYBG = GLIGHT
    GROUND = {"표지": W_, "간지": DEEP, "목차": W_}
    DIV_TITLE = (72, 380, 600, 66, 48, W_)
    DIV_SPC = -1.78

    def _band(self, s, label, title=None):
        rect(s, 0, 0, 1280, 116, DEEP).name = "Header band"
        fx, fw, fh = 734, 546, 116
        for pts, col, op, nm in zip(FACETS, FACET_COLS, (100, 100, 74, 80), ("base", "f1", "f2", "f3")):
            poly(s, [(fx + fw * u / 100, fh * v / 100) for u, v in pts], col, op, name=f"Facet {nm}")
        T(s, 48, 22, 800, 20, label, 16, W_, 600, spc=0.08, name="Section tag")
        if title: T(s, 48, 46, 1060, 48, title, 40, W_, 800, spc=-1.48, lh=1.16)
        logo_block(s, 1080, 29, 152, "dark", size=17, color=W_, conf=False, slot_h=25, wt=700)

    def _footer(self, s, label):
        rect(s, 0, 654, 1280, 66, GLIGHT).name = "Key message band"
        rect(s, 0, 654, 1280, 1, GLINE)
        rect(s, 48, 653, 67, 3, DEEP)
        poly(s, [(48, 682), (60, 688.5), (48, 695)], TEAL1, name="Key message mark")
        T(s, 69, 676, 130, 24, label, 14, DEEP, 700, spc=0.35, anchor=MSO_ANCHOR.MIDDLE, name="Key message label")
        rect(s, 198, 676, 1, 24, GLINE)
        pnum(s, 1132, 676, 100, 23, 16, DEEP, anchor=MSO_ANCHOR.MIDDLE)

    def head(self, s, i):
        self._band(s, f"{self.chapters[i][0]} {self.chapters[i][1]}")

    def d_body(self, s):
        pnum(s, 1132, 677, 100, 23, 16, DEEP)

    def d_bar(self, s):
        self._footer(s, "KEY MESSAGE")

    def d_cover(self, s):
        s.shapes.add_picture(geo_art(self.TH + "-cover.jpg", 1280, 480, 520, (.22, .34, .34, .34), "geo-cover"),
                             0, 0, px(1280), px(480)).name = "Cover band"
        T(s, 1032, 680, 200, 19, "CONFIDENTIAL", 13, MUTED, 400, align=PP_ALIGN.RIGHT)

    def d_agenda(self, s):
        self._band(s, "목차", "발표 순서")
        self._footer(s, "CONTENTS")

    def d_divider(self, s):
        s.shapes.add_picture(geo_art(self.TH + "-divider.jpg", 1280, 720, 460, (.22, .34, .74, .8), "geo-divider"),
                             0, 0, px(1280), px(720)).name = "Divider art"
        T(s, 72, 160, 300, 18, "CHAPTER", 14, mix(DEEP, W_, .7), 800, spc=2.24)
        T(s, 66, 208, 700, 165, "{NUM}", 168, QA, 800, spc=-6, lh=.92, name="Chapter number")
        rect(s, 72, 468, 600, 1, mix(DEEP, W_, .3)).name = "Divider rule"
        logo_block(s, 1080, 29, 152, "dark", size=17, color=W_, conf=False, slot_h=25, wt=700)
        pnum(s, 1132, 676, 100, 20, 14, mix(DEEP, W_, .7))

    def ring(self, s, x, y, d, icon, slots, focus=False, bw=2, fill=None, icon_d=None):
        r = rect(s, x, y, d, d, (ATINT if focus else (fill or W_)), MSO_SHAPE.OVAL)
        line(r, ACCBAR if focus else TEAL1, bw); r.name = f"Ring · {icon}"
        if slots is not None:
            k = icon_d or round(d * .46)
            slots.append((slide_no(s), icon, x + (d - k) / 2, y + (d - k) / 2, k, False))
        return r

    def cover(self, s, info, slots=None):
        b = rect(s, 64, 84, 76, 28, ACCBAR)
        T(s, 0, 0, 0, 0, info["badge"], 14, ONACCBAR, 700, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=b)
        T(s, 154, 84, 500, 28, info["eye"], 14, QA, 700, spc=0.84, anchor=MSO_ANCHOR.MIDDLE)
        T(s, 64, 146, 720, 130, list(info["title"]), 52, W_, 800, spc=-1.92, lh=1.2, name="Cover title")
        rect(s, 64, 299, 420, 1, mix(DEEP, W_, .3))
        T(s, 64, 320, 640, 32, info["sub"], 22, mix(DEEP, W_, .9), 600)
        for j, ((k, v), ic) in enumerate(zip(info["meta"][:3], ("calendar-days", "map-pin", "file-text"))):
            x = 64 + j * 384 + (29 if j else 0)
            if j: rect(s, 64 + j * 384, 528, 1, 54, GLINE)
            self.ring(s, x, 528, 54, ic, slots, fill=GLIGHT, icon_d=26)
            T(s, x + 70, 531, 290, 18, k, 12, TEAL, 800, spc=1.44)
            T(s, x + 70, 548, 290, 30, v, 20, DEEP, 700)
        logo_block(s, 1080, 29, 152, "dark", size=17, color=W_, conf=False, slot_h=25, wt=700)

    def agenda(self, s, chapters, slots=None):
        n = len(chapters); top, bot, gap = 140, 634, 14
        h = (bot - top - gap * (n - 1)) / n
        icons = ("file-text", "clipboard-check", "triangle-alert", "layers", "map", "users")
        for i, (r, t, subs) in enumerate(chapters):
            y = top + i * (h + gap); cy = y + h / 2; foc = False      # agenda: no amber focus row
            row = rect(s, 48, y, 1184, h, mix(W_, ATINT, .25) if foc else GLIGHT, MSO_SHAPE.ROUNDED_RECTANGLE, radius=4)
            line(row, mix(W_, ACCBAR, .45) if foc else GLINE, 1); row.name = f"Agenda row {i + 1}"
            self.ring(s, 77, cy - 42, 84, icons[i % len(icons)], slots, focus=foc, bw=3, icon_d=36)
            bd = rect(s, 133, cy - 46, 33, 33, ACCINK if foc else DEEP, MSO_SHAPE.OVAL); line(bd, W_, 3)
            T(s, 0, 0, 0, 0, f"{i + 1:02d}", 14, W_, 700, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=bd)
            T(s, 219, cy - 28, 290, 19, f"PART {i + 1:02d}", 13, TEAL1, 800, spc=1.82)
            rect(s, 205, cy + 1, 4, 23, TEAL1)
            T(s, 219, cy - 4, 300, 32, t, 27, DEEP, 800, spc=-0.81)
            m = len(subs); rh = 38
            sy = cy - (m * rh) / 2
            for k, x in enumerate(subs):
                iy = sy + k * rh
                T(s, 537, iy + 7, 50, 22, f"{i + 1}.{k + 1}", 16, TEAL1, 800)
                T(s, 593, iy + 6, 606, 24, x, 17, INK, 500, spc=-0.3)
                if k < m - 1: rect(s, 537, iy + rh - 1, 662, 1, GLINE)
        tot = sum(len(c[2]) for c in chapters)
        T(s, 220, 654, 945, 66, ((f"{n}개 장 · ", {}), (f"{tot}개 세부 항목", {'color': TEAL1, 'w': 800}), ("으로 보고합니다", {})),
          22, DEEP, 700, spc=-0.53, anchor=MSO_ANCHOR.MIDDLE, name="Agenda summary")

    def divider(self, s, items):
        for k, (n, t) in enumerate(items):
            T(s, 72, 486 + k * 38, 600, 28, ((n + "  ", {'color': QA, 'w': 700}), (t, {})), 19, W_, 600)


SKINS = {"default": Default, "glass": Glass, "editorial": Editorial, "geometric": Geometric}
SK = SKINS[FP.LAYOUT_ID]()

def build(prs, chapters, theme="general", logo=False, doc=""):
    """Masters and layouts of the chosen layout (called by fd_master.build for every layout but 'default')."""
    chapters = [(c[0], c[1], list(c[2]) if len(c) > 2 else []) for c in chapters]
    return SK.build(prs, chapters, theme, logo, doc)

# ---------------------------------------------------------------- stage-2 bridge: body blocks drawn for the default zone
SRC = FP.LAYOUT_BOX["default"]

def fit_body(prs, slots=None):
    """Move and scale every body shape that was laid out on the default zone (x 48–1232, y 128–640/672) into the chosen
    layout's zone (fd_presets.LAYOUT_BOX). Text shrinks with the zone (never below 85 %). Icon slots move with their
    slide. Until each pattern has its own layout version (stage 3) this keeps a deck consistent in any layout."""
    if FP.LAYOUT_ID == "default": return
    x0, x1, top, kb, nb = FP.LAYOUT_BOX[FP.LAYOUT_ID]
    for n, s in enumerate(prs.slides, 1):
        lay = s.slide_layout.name
        if lay not in ("본문", "본문 + 키 메시지") or s.slide_id in NATIVE: continue
        key = lay != "본문"
        sb = SRC[3] if key else SRC[4]; db = kb if key else nb
        sx = (x1 - x0) / (SRC[1] - SRC[0]); sy = (db - top) / (sb - SRC[2])
        f = max(.85, min(1.0, sx, sy))
        mx = lambda v: x0 + (v - SRC[0]) * sx
        my = lambda v: top + (v - SRC[2]) * sy
        for sh in s.shapes:
            if sh.is_placeholder: continue
            t = sh.top / 9525
            if t < 118 or t >= 650: continue
            L, W, Hh = sh.left / 9525, sh.width / 9525, sh.height / 9525
            sh.left, sh.top = px(mx(L)), px(my(t))
            sh.width, sh.height = px(W * sx), px(Hh * sy)
            if f < .995: _scale_text(sh, f)
            if sh.has_table if hasattr(sh, 'has_table') else False:
                tbl = sh.table
                for c in tbl.columns: c.width = px(c.width / 9525 * sx)
                for r in tbl.rows: r.height = px(r.height / 9525 * sy)
        if slots:
            for k, sl in enumerate(slots):
                if sl[0] == n and 118 <= sl[3] < 650:
                    sz = sl[4] * min(sx, sy)
                    cx, cy = mx(sl[2] + sl[4] / 2), my(sl[3] + sl[4] / 2)
                    slots[k] = (sl[0], sl[1], cx - sz / 2, cy - sz / 2, sz, sl[5])
        import fd_bodies; fd_bodies.restyle(s, FP.LAYOUT_ID)      # the layout's material on the shared patterns

def _scale_text(sh, f):
    for tag in ('rPr', 'defRPr', 'endParaRPr'):
        for r in sh._element.iter(A + tag):
            v = r.get('sz')
            if v: r.set('sz', str(max(800, int(round(int(v) * f / 50.0)) * 50)))
