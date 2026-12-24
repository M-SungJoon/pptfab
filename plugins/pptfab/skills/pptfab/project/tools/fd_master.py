"""PPT-Fab slide masters — one master per chapter (brand book §2-1).

    import fd_master as FM
    prs = FM.new()                                         # 16:9, theme colours + Pretendard in every master
    L = FM.build(prs, [("Ⅰ", "과업의 개요"), ("Ⅱ", "과업 수행 계획")], theme="general")
    s = FM.add(prs, L["공통"]["표지"])                       # cover / agenda: theme art lives on the layout
    s = FM.add(prs, L[0]["간지"], title="과업의 개요")      # chapter number + art on the layout
    s = FM.add(prs, L[0]["본문"], title="1. 과업의 내용")    # header, rule, logo, page number on master/layout
    s = FM.add(prs, L[0]["본문 + 키 메시지"], title="…", message=("앞 ", "강조 구절", " 뒤"))

Masters, in order: `PPT-Fab · 공통` (layouts 표지 · 표지 사진 · 목차), then one per chapter named after its
section tag ("Ⅰ 과업의 개요") with layouts 간지 · 본문 · 본문 + 키 메시지. Slides carry only their title, message
sentence and body shapes — never the header, footer or page number (those are fields on the layout).
Use the key-message layout only on slides the user has confirmed (brand book §1, §10).
"""
import copy, os
from pathlib import Path
from lxml import etree
from pptx import Presentation
from pptx.util import Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.parts.slide import SlideMasterPart, SlideLayoutPart

import fd_presets as FP                                   # colour theme + font set (FD_PALETTE / FD_FONT)
_c = FP.C
DEEP, TEAL, AMBER, CREAM = _c["DEEP"], _c["TEAL"], _c["AMBER"], _c["CREAM"]
INK, SUB, MUTED, LINE, S200, TINT, SAGE, SAND, RISK, RTINT, NIGHT, ACCINK, ATINT, TRACK = "1E1E1E", "4D4D4D", _c["MUTED"], _c["LINE"], _c["S200"], _c["TINT"], _c["SAGE"], _c["SAND"], "C2410C", "FBE5DA", _c["NIGHT"], _c["ACCINK"], _c["ATINT"], _c["TRACK"]
NOTEBG = _c["NOTEBG"]
DEEP2, TEAL1, TEAL2, MIST, TINT2 = _c["DEEP2"], _c["TEAL1"], _c["TEAL2"], _c["MIST"], _c["TINT2"]
ONACC, ROWLINE, SOFT1, SOFT2, LABEL, PNUM = _c["ONACC"], _c["ROWLINE"], _c["SOFT1"], _c["SOFT2"], _c["LABEL"], _c["PNUM"]
# surfaces (cover, agenda strip, divider, key-message bar) follow the palette's mode — dark or light (fd_presets.surfaces)
MODE = FP.MODE
SURF, SHADE, PHOTOSH, ONSURF, ONSURF2, ONSURF3, HILITE, SLABEL = (_c[k] for k in ("SURF", "SHADE", "PHOTOSH", "ONSURF", "ONSURF2", "ONSURF3", "HILITE", "SLABEL"))
ACCBAR, ONACCBAR, BAR1, BAR2, ONBAR, BARHI, BARNUM = (_c[k] for k in ("ACCBAR", "ONACCBAR", "BAR1", "BAR2", "ONBAR", "BARHI", "BARNUM"))
# one hue, tones by meaning group (brand book §3-1): stops = ((pos %, hex[, alpha %]), ...), linear 0°
TONE = {1: ((0, DEEP), (55, DEEP2), (100, TEAL1)), 2: ((0, TEAL1), (100, TEAL2))}          # fills: tab, tag, icon box, chip
LTONE = {1: ((0, DEEP), (35, DEEP2), (70, TEAL2), (100, MIST)), 2: ((0, TEAL2), (70, MIST), (100, MIST, 35))}   # rule under a tab
RULE = ((0, DEEP), (25, TEAL2), (55, MIST), (100, LINE))                                 # header rule
BARG = ((0, BAR1), (35, BAR1), (100, BAR2))                                                  # key-message bar
RAMP = (DEEP, DEEP2, TEAL1, TEAL2)                                                            # ordered steps, cream text on all
RAMP5 = (DEEP, DEEP2, TEAL1, FP.mix(TEAL1, TEAL2, .5), TEAL2)                               # five ordered steps — never amber
FONT = FP.WEIGHT[400][0]
GLYPH = "Pretendard"   # bullets, marks and square numbers are Pretendard private-use glyphs in every font set
# weight → (typeface, bold flag). PowerPoint only toggles bold, so 500/600/800 are chosen by family name (brand book §4).
WEIGHT = FP.WEIGHT
BULLET = {1: ("\uF055", DEEP, 100), 2: ("\uF045", TEAL2, 100), 3: ("\uF056", MIST, 100)}   # size 100% of the text   # Pretendard private-use glyphs
MARK = {"done": ("\uF03C", TEAL), "next": ("\uF03B", DEEP), "risk": ("\uF031", RISK), "ask": ("\uF032", ACCINK)}
NUM = lambda n: chr(0xF01C + n) if n <= 9 else chr(0xF026 + n - 10)   # filled square numbers 1–20

def weight(font_or_rpr, w):
    """Apply a Pretendard weight to a python-pptx Font, or to an a:rPr / a:defRPr element."""
    face, b = WEIGHT[w]
    if hasattr(font_or_rpr, 'name'):
        font_or_rpr.name = face; font_or_rpr.bold = b; rpr = font_or_rpr._rPr
    else:
        rpr = font_or_rpr; rpr.set('b', '1' if b else '0')
        for tag in ('latin', 'ea'):
            for el in rpr.findall(A + tag): rpr.remove(el)
        etree.SubElement(rpr, A + 'latin', typeface=face)
    for el in rpr.findall(A + 'ea'): rpr.remove(el)
    etree.SubElement(rpr, A + 'ea', typeface=face)
    return font_or_rpr

def auto_weight(size, bold):
    """Default mapping when a caller only says bold or not: body 500, bold 700, bold headings (16pt+) 800."""
    return (800 if size >= 16 else 700) if bold else 500
ns = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
A, P, R = ('{%s}' % ns[k] for k in ('a', 'p', 'r'))
H = lambda h: RGBColor.from_string(h.lstrip('#'))
px = lambda v: Emu(int(round(v * 9525)))            # 1280x720 px grid -> EMU (13.333in)
# theme images {theme}-cover|agenda|divider.jpg: the kit keeps them in project/assets/Themes (fd_make_kit.py);
# the authoring folder keeps them in field-deck/images/themes. The first folder that has the theme wins.
THEME_DIRS = ([Path(os.environ["FD_THEME_DIR"])] if os.environ.get("FD_THEME_DIR") else []) + [Path(__file__).resolve().parents[1] / "assets" / "Themes", Path(__file__).resolve().parents[2] / "images" / "themes"]
def forest_theme_dir(theme):
    """Folder holding the published (forest-coloured) images of a theme."""
    for d in THEME_DIRS:
        if (d / f"{theme}-cover.jpg").exists(): return d
    raise FileNotFoundError(f"theme '{theme}' images not found in " + " or ".join(map(str, THEME_DIRS)) + " — run tools/fd_check_setup.py")

def theme_dir(theme):
    """Theme images in the chosen colour theme. Forest (or FD_THEME_DIR) uses the published images as they are;
    any other palette gets them recoloured once by fd_theme_recolor into a cache keyed by the palette's colours."""
    src = forest_theme_dir(theme)
    if FP.PALETTE_ID == "forest" or os.environ.get("FD_THEME_DIR"): return src
    import hashlib, json, tempfile
    # key: palette colours + the source images, so a replaced cover design never hits an old cache
    stamp = [FP.C] + [int((src / f"{theme}-{p}.jpg").stat().st_mtime) for p in ("cover", "agenda", "divider")]
    key = hashlib.sha1(json.dumps(stamp, sort_keys=True).encode()).hexdigest()[:8]
    out = Path(tempfile.gettempdir()) / "ppt-fab-themes" / f"{FP.PALETTE_ID}-{theme}-{key}"
    if not all((out / f"{theme}-{p}.jpg").exists() for p in ("cover", "agenda", "divider")):
        import fd_theme_recolor as TR
        out.mkdir(parents=True, exist_ok=True)
        for p in ("cover", "agenda", "divider"):            # write aside, then swap in: parallel builds never read half a file
            tmp = out / f"{theme}-{p}.{os.getpid()}.tmp.jpg"
            TR.recolor(src / f"{theme}-{p}.jpg", tmp, FP.C, light=FP.MODE == "light")
            os.replace(tmp, out / f"{theme}-{p}.jpg")
    return out
THEMES = THEME_DIRS[-1]   # kept for older scripts

# ---------------------------------------------------------------- drawing helpers (shared with the deck builders)
def rect(s, x, y, w, h, fill, shape=MSO_SHAPE.RECTANGLE, line=None, radius=None):
    sh = s.shapes.add_shape(shape, px(x), px(y), px(w), px(h))
    if fill: sh.fill.solid(); sh.fill.fore_color.rgb = H(fill)
    else: sh.fill.background()
    if line: sh.line.color.rgb = H(line); sh.line.width = Pt(0.75)
    else: sh.line.fill.background()
    sh.shadow.inherit = False
    if radius is not None and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        sh.adjustments[0] = radius / min(w, h)
    return sh

def text(s, x, y, w, h, runs, size=14, color=INK, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, spacing=1.2, shape=None, wt=None):
    """runs: str | (text, opts) | ((text, opts), ...) | list of those (paragraphs). opts: size, bold, color, w (400–800).
    Weight: opts['w'] > wt > auto (500 plain, 700 bold, 800 bold at 16pt+)."""
    tb = shape or s.shapes.add_textbox(px(x), px(y), px(w), px(h))
    tf = tb.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    paras = runs if isinstance(runs, list) else [runs]
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align; para.line_spacing = spacing
        segs = p if isinstance(p, tuple) and isinstance(p[0], tuple) else ((p,) if isinstance(p, tuple) else ((p, {}),))
        if isinstance(p, str): segs = ((p, {}),)
        for seg in segs:
            t, o = seg if isinstance(seg, tuple) else (seg, {})
            r = para.add_run(); r.text = t
            f = r.font; sz = o.get('size', size); f.size = Pt(sz)
            weight(f, o.get('w') or (wt if wt and 'bold' not in o else auto_weight(sz, o.get('bold', bold))))
            f.color.rgb = H(o.get('color', color))
    return tb

def _gradfill(stops, ang=0):
    gf = etree.Element(A + 'gradFill'); gf.set('rotWithShape', '1')
    gl = etree.SubElement(gf, A + 'gsLst')
    for st in stops:
        gs = etree.SubElement(gl, A + 'gs'); gs.set('pos', str(int(st[0] * 1000)))
        c = etree.SubElement(gs, A + 'srgbClr'); c.set('val', st[1])
        if len(st) > 2: etree.SubElement(c, A + 'alpha').set('val', str(int(st[2] * 1000)))
    lin = etree.SubElement(gf, A + 'lin'); lin.set('ang', str(ang)); lin.set('scaled', '0')
    return gf

def grad(sh, stops, ang=0):
    """Replace a shape's fill with a linear gradient (Format Shape › Fill › Gradient fill, Linear 0°)."""
    spPr = sh._element.spPr
    for tag in ('solidFill', 'noFill', 'gradFill'):
        for el in spPr.findall(A + tag): spPr.remove(el)
    ln_el = spPr.find(A + 'ln')
    spPr.insert(list(spPr).index(ln_el) if ln_el is not None else len(spPr), _gradfill(stops, ang))
    return sh

def grad_line(sh, stops, width=1.5):
    """Gradient line (Format Shape › Line › Gradient line) with no effects — it must never cast a shadow."""
    spPr = sh._element.spPr
    for el in spPr.findall(A + 'ln'): spPr.remove(el)
    ln = etree.Element(A + 'ln', w=str(int(Pt(width)))); ln.append(_gradfill(stops))
    geom = spPr.find(A + 'prstGeom'); spPr.insert(list(spPr).index(geom) + 1, ln)
    no_effect(sh)
    return sh

def no_effect(sh):
    """Explicit empty effect list: the shape ignores the theme's effect style (python-pptx connectors point at idx 1)."""
    spPr = sh._element.spPr
    for e in spPr.findall(A + 'effectLst'): spPr.remove(e)
    eff = etree.Element(A + 'effectLst'); ln = spPr.find(A + 'ln')
    spPr.insert(list(spPr).index(ln) + 1 if ln is not None else len(spPr), eff)
    return sh

def subtitle(s, x, y, w, label, icon=None, tone=1, slots=None, note=None, glyph="!"):
    """Sub-heading inside the body (brand book §5): 30px tone box + cream line icon (Assets › Icons, or a new one drawn
    to the same spec). Only when no icon can carry the meaning: icon=None and the box holds one plain symbol typed as
    its own text (glyph: ! ? # + − ※ ›) — never a boxed glyph. The icon picture is placed by fd_finish.ps1 from
    `slots` ([slide, icon, x, y, size, "cream"]). Returns the bottom y."""
    b = rect(s, x, y, 30, 30, DEEP, MSO_SHAPE.ROUNDED_RECTANGLE, radius=8); grad(b, TONE[tone])
    if icon:
        b.name = f"Subtitle icon box · {label}"
        if slots is not None:
            sl = s.part.package.presentation_part.presentation.slides
            slots.append(([x_.slide_id for x_ in sl].index(s.slide_id) + 1, icon, x + 6, y + 6, 18, "cream"))
    else:
        text(s, 0, 0, 0, 0, glyph, size=13, color=CREAM, wt=800, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=b)
        b.name = f"Subtitle symbol box · {label}"
    tx = x + 40
    runs = [((label, {'size': 16, 'w': 800, 'color': DEEP}),) + (((("   " + note), {'size': 10.5, 'color': MUTED}),) if note else ())]
    text(s, tx, y, w - (tx - x), 30, runs, anchor=MSO_ANCHOR.MIDDLE).name = f"Subtitle · {label}"
    return y + 30

def shade(s, x, y, w, h, stops, ang=0, col=None):
    """Deep-green gradient overlay that keeps text readable over a theme image. stops = ((pos%, opacity%), ...)."""
    col = col or SHADE
    ov = rect(s, x, y, w, h, DEEP)
    spPr = ov._element.spPr
    for el in spPr.findall(A + 'solidFill'): spPr.remove(el)
    gf = etree.Element(A + 'gradFill'); gf.set('rotWithShape', '1')
    gl = etree.SubElement(gf, A + 'gsLst')
    for pos, op in stops:
        gs = etree.SubElement(gl, A + 'gs'); gs.set('pos', str(int(pos * 1000)))
        c = etree.SubElement(gs, A + 'srgbClr'); c.set('val', col)
        etree.SubElement(c, A + 'alpha').set('val', str(int(op * 1000)))
    lin = etree.SubElement(gf, A + 'lin'); lin.set('ang', str(ang)); lin.set('scaled', '0')
    ln_el = spPr.find(A + 'ln'); spPr.insert(list(spPr).index(ln_el) if ln_el is not None else len(spPr), gf)
    ov.name = "Theme shade"
    return ov

PIC_SHADOW = dict(alpha=40, blur=3, dist=2, dir=45)   # picture shadow (brand book §5): transparency 60%, blur 3pt, 45°, distance 2pt

def pic_shadow(sh):
    """Outer shadow for pictures — lighter and tighter than the card shadow (shadow-picture token)."""
    spPr = sh._element.spPr
    for e in spPr.findall(A + 'effectLst'): spPr.remove(e)
    el = etree.SubElement(spPr, A + 'effectLst')
    o = etree.SubElement(el, A + 'outerShdw', blurRad=str(int(Pt(PIC_SHADOW['blur']))), dist=str(int(Pt(PIC_SHADOW['dist']))),
                         dir=str(PIC_SHADOW['dir'] * 60000), algn='tl', rotWithShape='0')
    etree.SubElement(etree.SubElement(o, A + 'srgbClr', val='000000'), A + 'alpha', val=str(PIC_SHADOW['alpha'] * 1000))
    return sh

def pic_fill(s, x, y, w, h, path, radius=12, name="Picture card", shadow=True):
    """A picture card (brand book §8): a real picture shape (p:pic) with rounded-rectangle geometry, cropped to cover,
    never stretched. Being a picture, Format Picture › Crop keeps both 'Picture position' and 'Crop position' editable,
    and Picture Format › Crop › Fill / Fit / Change Picture all work."""
    from PIL import Image
    iw, ih = Image.open(path).size
    sh = s.shapes.add_picture(str(path), px(x), px(y), px(w), px(h))
    sa, ia = w / h, iw / ih
    if ia > sa: c = (1 - sa / ia) / 2; sh.crop_left = sh.crop_right = c
    else: c = (1 - ia / sa) / 2; sh.crop_top = sh.crop_bottom = c
    geom = sh._element.spPr.find(A + 'prstGeom'); geom.set('prst', 'roundRect')
    av = geom.find(A + 'avLst')
    if av is None: av = etree.SubElement(geom, A + 'avLst')
    for g in list(av): av.remove(g)
    etree.SubElement(av, A + 'gd', name='adj', fmla=f"val {int(radius / min(w, h) * 100000)}")
    if shadow: pic_shadow(sh)
    sh.name = name
    return sh

def page_number(s, x, y, w, h, color=MUTED, size=10.5, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.TOP):
    """Text box holding the slide-number field: placed on a layout it shows each slide's own number."""
    tb = text(s, x, y, w, h, "#", size=size, color=color, align=align, anchor=anchor)
    r = tb.text_frame.paragraphs[0].runs[0]._r
    fld = etree.Element(A + 'fld', id='{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}', type='slidenum')
    fld.append(copy.deepcopy(r.find(A + 'rPr'))); etree.SubElement(fld, A + 't').text = '‹#›'
    r.addprevious(fld); r.getparent().remove(r)
    tb.name = "Page number"
    return tb

# ---------------------------------------------------------------- presentation + theme
def new():
    prs = Presentation()
    prs.slide_width, prs.slide_height = px(1280), px(720)
    # embed the fonts used (subset) whenever PowerPoint saves this file, so a PC without Pretendard/Freesentation/나눔고딕
    # shows the same type; fd_finish.ps1 does the embedding save itself
    prs.part._element.set('embedTrueTypeFonts', '1'); prs.part._element.set('saveSubsetFonts', '1')
    tp = next(r.target_part for r in prs.slide_master.part.rels.values() if r.reltype == RT.THEME)
    root = etree.fromstring(tp.blob)
    cs = root.find('.//a:clrScheme', ns); cs.set('name', 'PPT-Fab')
    slots = {'dk1': INK, 'lt1': 'FFFFFF', 'dk2': DEEP, 'lt2': CREAM, 'accent1': DEEP, 'accent2': TEAL, 'accent3': AMBER,
             'accent4': SAGE, 'accent5': SAND, 'accent6': RISK, 'hlink': TEAL, 'folHlink': MUTED}
    for k, v in slots.items():
        el = cs.find('a:' + k, ns)
        for c in list(el): el.remove(c)
        etree.SubElement(el, A + 'srgbClr').set('val', v)
    fs = root.find('.//a:fontScheme', ns); fs.set('name', 'PPT-Fab')
    for tag, face in (('a:majorFont', WEIGHT[800][0]), ('a:minorFont', WEIGHT[500][0])):   # headings 800, body 500
        f = fs.find(tag, ns)
        f.find('a:latin', ns).set('typeface', face); f.find('a:ea', ns).set('typeface', face)
        for s in f.findall('a:font', ns):
            if s.get('script') == 'Hang': s.set('typeface', face)
    for es in root.iter(A + 'effectStyle'):                  # no theme shadows: shapes carry their own effects
        for c in list(es): es.remove(c)
        etree.SubElement(es, A + 'effectLst')
    root.set('name', 'PPT-Fab')
    tp._blob = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
    if FP.SIZE_ID != "small":                                # text size (FD_SIZE): grown once, when the finished deck is saved
        save = prs.save
        def save_sized(out):
            import fd_textsize; fd_textsize.grow(prs); save(out)
        prs.save = save_sized
    return prs

# ---------------------------------------------------------------- low-level master / layout plumbing
def _scratch(prs):
    s = prs.slides.add_slide(prs.slide_layouts[0])
    for ph in list(s.placeholders): ph._element.getparent().remove(ph._element)   # draw on an empty tree
    return s

def _drop_slide(prs, s):
    lst = prs.slides._sldIdLst
    for sid in list(lst):
        if prs.part.related_part(sid.get(R + 'id')) is s.part:
            rid = sid.get(R + 'id'); lst.remove(sid); prs.part.drop_rel(rid); return

def _move(prs, s, target):
    """Move every shape drawn on scratch slide s into target (a master or layout), re-pointing picture rels."""
    tree = target.shapes._spTree
    for el in list(s.shapes._spTree)[2:]:
        for node in el.iter():
            for att in (R + 'embed', R + 'link', R + 'id'):
                rid = node.get(att)
                if rid and rid in s.part.rels:
                    node.set(att, target.part.relate_to(s.part.related_part(rid), s.part.rels[rid].reltype))
        tree.append(el)
    _drop_slide(prs, s)
    _renumber(tree)

def _renumber(tree):
    for i, c in enumerate(tree.iter(P + 'cNvPr'), start=2): c.set('id', str(i))

def _draw(prs, target, fn):
    s = _scratch(prs); fn(s); _move(prs, s, target)

def _ph(tree, kind, name, idx=None, xywh=None, lst=None, prompt=None, anchor=None):
    """Append a placeholder <p:sp>. Without xywh it inherits the master's position."""
    sp = etree.SubElement(tree, P + 'sp')
    nv = etree.SubElement(sp, P + 'nvSpPr')
    etree.SubElement(nv, P + 'cNvPr', id='99', name=name)
    etree.SubElement(etree.SubElement(nv, P + 'cNvSpPr'), A + 'spLocks', noGrp='1')
    ph = etree.SubElement(etree.SubElement(nv, P + 'nvPr'), P + 'ph', type=kind)
    if idx is not None: ph.set('idx', str(idx))
    if prompt: ph.set('hasCustomPrompt', '1')
    spPr = etree.SubElement(sp, P + 'spPr')
    if xywh:
        xf = etree.SubElement(spPr, A + 'xfrm'); x, y, w, h = xywh
        etree.SubElement(xf, A + 'off', x=str(px(x)), y=str(px(y))); etree.SubElement(xf, A + 'ext', cx=str(px(w)), cy=str(px(h)))
    tx = etree.SubElement(sp, P + 'txBody')
    bp = etree.SubElement(tx, A + 'bodyPr', lIns='0', tIns='0', rIns='0', bIns='0')
    if anchor: bp.set('anchor', anchor)
    ls = etree.SubElement(tx, A + 'lstStyle')
    if lst is not None: ls.append(lst)
    p = etree.SubElement(tx, A + 'p')
    if prompt: etree.SubElement(etree.SubElement(p, A + 'r'), A + 't').text = prompt
    else: etree.SubElement(p, A + 'endParaRPr', lang='ko-KR')
    return sp

def _lvl1(sz, col, w=800, algn='l', spc=None):
    pp = etree.Element(A + 'lvl1pPr', marL='0', indent='0', algn=algn)
    etree.SubElement(pp, A + 'buNone')
    d = etree.SubElement(pp, A + 'defRPr', sz=str(int(sz * 100)))
    if spc: d.set('spc', str(spc))
    etree.SubElement(etree.SubElement(d, A + 'solidFill'), A + 'srgbClr', val=col)
    weight(d, w)
    return pp

def _clear(tree, keep_title=False):
    for el in list(tree)[2:]:
        ph = el.find('.//' + P + 'ph')
        if keep_title and ph is not None and ph.get('type') == 'title': continue
        tree.remove(el)

def _name(layout_or_master, name):
    layout_or_master._element.cSld.set('name', name)

def _clone_master(prs, src):
    """Deep-copy a master with its theme and layouts; returns the new SlideMaster."""
    pkg = prs.part.package
    def part_copy(old, tmpl, cls=None):
        pn = pkg.next_partname(tmpl)
        return cls(pn, old.content_type, pkg, copy.deepcopy(old._element)) if cls else Part(pn, old.content_type, pkg, old.blob)
    mp = part_copy(src.part, '/ppt/slideMasters/slideMaster%d.xml', SlideMasterPart)
    mrid = prs.part.relate_to(mp, RT.SLIDE_MASTER)
    lst = prs.part._element.find(P + 'sldMasterIdLst')
    etree.SubElement(lst, P + 'sldMasterId', id=str(2147483648 + 1000 + len(lst)), **{R + 'id': mrid})
    remap = {}
    for rid, rel in list(src.part.rels.items()):
        if rel.reltype == RT.THEME:
            remap[rid] = mp.relate_to(part_copy(rel.target_part, '/ppt/theme/theme%d.xml'), RT.THEME)
        elif rel.reltype == RT.SLIDE_LAYOUT:
            lp = part_copy(rel.target_part, '/ppt/slideLayouts/slideLayout%d.xml', SlideLayoutPart)
            remap[rid] = mp.relate_to(lp, RT.SLIDE_LAYOUT)
            for lrid, lrel in list(rel.target_part.rels.items()):
                tgt = mp if lrel.reltype == RT.SLIDE_MASTER else lrel.target_part
                new = lp.relate_to(tgt, lrel.reltype)
                if new != lrid:
                    for n in lp._element.iter():
                        for att in (R + 'embed', R + 'link', R + 'id'):
                            if n.get(att) == lrid: n.set(att, new)
        else:
            remap[rid] = mp.relate_to(rel.target_part, rel.reltype)
    for n in mp._element.iter():
        v = n.get(R + 'id')
        if v in remap: n.set(R + 'id', remap[v])
    return prs.slide_masters[len(prs.slide_masters) - 1]

def _renumber_ids(prs):
    """sldMasterId / sldLayoutId share one id space (>= 2^31) and must be unique."""
    n = 2147483648
    for sm in prs.part._element.find(P + 'sldMasterIdLst'):
        sm.set('id', str(n)); n += 1
        m = prs.part.related_part(sm.get(R + 'id'))
        for sl in m._element.find(P + 'sldLayoutIdLst'):
            sl.set('id', str(n)); n += 1

def _theme_name(m, name):
    """PowerPoint shows a master's design name from its theme, so name the theme after the chapter."""
    tp = next(r.target_part for r in m.part.rels.values() if r.reltype == RT.THEME)
    root = etree.fromstring(tp.blob); root.set('name', name)
    tp._blob = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)

def _layout(m, name):
    return next(l for l in m.slide_layouts if l.name == name)

def _set_text(tree, shape_name, value):
    for sp in tree.iter(P + 'sp'):
        if sp.find('.//' + P + 'cNvPr').get('name') == shape_name:
            ts = list(sp.iter(A + 't')); ts[0].text = value
            for t in ts[1:]: t.text = ''

# ---------------------------------------------------------------- the PPT-Fab masters
def logo_slot(s, x, y, w, h, name="Logo slot"):
    """Empty frame that fd_finish.ps1 replaces with the client CI (fitted: height ≤ 28px, width ≤ w, right-aligned)."""
    r = rect(s, x, y, w, h, None); r.name = name; return r

KEYHI = BARHI   # colour of the emphasis run in the key-message sentence; a layout with a light bar sets its own (fd_layouts)

def build(prs, chapters, theme="general", logo=False, doc=""):
    """chapters: [(numeral, name[, [sub-items]]), ...] e.g. ("Ⅱ", "과업 수행 계획"). Returns {"공통": {layout name: layout}, 0: {...}, 1: {...}}.
    logo=True leaves an empty 'Logo slot' frame for the client CI (placed by fd_finish.ps1); otherwise the 'CI·Logo' text placeholder.
    doc = document name shown by layouts that carry it (글래스 · 에디토리얼 footers); sub-items feed the editorial rail.
    The layout (FD_LAYOUT, brand book §2-2) picks the frame: 'default' is drawn here, the others in fd_layouts.py."""
    if FP.LAYOUT_ID != "default":
        import fd_layouts as FL
        return FL.build(prs, chapters, theme=theme, logo=logo, doc=doc)
    chapters = [c[:2] for c in chapters]
    TH = str(theme_dir(theme)) + "/" + theme
    T = prs.slide_master
    # master: tag pill, logo, hairline, title placeholder (position + title style)
    tree = T.shapes._spTree
    _clear(tree, keep_title=True)
    title = next(sp for sp in tree.iter(P + 'sp') if sp.find('.//' + P + 'ph') is not None)
    spPr = title.find(P + 'spPr')
    for c in list(spPr): spPr.remove(c)
    xf = etree.SubElement(spPr, A + 'xfrm')
    etree.SubElement(xf, A + 'off', x=str(px(48)), y=str(px(58))); etree.SubElement(xf, A + 'ext', cx=str(px(1000)), cy=str(px(44)))
    bp = title.find('.//' + A + 'bodyPr')
    for k in list(bp.attrib): del bp.attrib[k]
    for c in list(bp): bp.remove(c)
    bp.attrib.update({'lIns': '0', 'tIns': '0', 'rIns': '0', 'bIns': '0', 'anchor': 't'}); etree.SubElement(bp, A + 'noAutofit')
    ts = T._element.find(P + 'txStyles').find(P + 'titleStyle')
    for c in list(ts): ts.remove(c)
    ts.append(_lvl1(24, DEEP, spc=-50))
    def head(s):
        t = rect(s, 48, 22, 24, 24, DEEP, MSO_SHAPE.ROUNDED_RECTANGLE, radius=12); grad(t, TONE[1])
        text(s, 0, 0, 0, 0, "{TAG}", size=10.5, color=CREAM, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=t)
        t.name = "Section tag"
        if logo: logo_slot(s, 1080, 34, 152, 40)
        else: text(s, 1080, 34, 152, 40, [(("CI·Logo", {'size': 15, 'bold': True, 'color': DEEP}),), (("CONFIDENTIAL", {'size': 6.5, 'color': MUTED}),)], align=PP_ALIGN.RIGHT, spacing=1.0).name = "Logo slot"
        grad(rect(s, 48, 107, 1184, 2, DEEP), RULE).name = "Header rule"      # 2px deep → mist → line
    _draw(prs, T, head)

    # six layouts on the template master, re-using the default layout parts
    names = ["표지", "표지 사진", "목차", "간지", "본문", "본문 + 키 메시지"]
    lays = list(T.slide_layouts)
    for l in lays[len(names):]: T.slide_layouts.remove(l)
    lays = list(T.slide_layouts)
    for l, n in zip(lays, names):
        _name(l, n); _clear(l.shapes._spTree)
    cover, photo, agenda, divider, body, barl = lays
    for l in (cover, photo, agenda, divider): l._element.set('showMasterSp', '0')

    def bg(l, col):
        bgx = l._element.cSld.find(P + 'bg')
        if bgx is not None: l._element.cSld.remove(bgx)
        b = etree.Element(P + 'bg'); bpr = etree.SubElement(b, P + 'bgPr')
        etree.SubElement(etree.SubElement(bpr, A + 'solidFill'), A + 'srgbClr', val=col); etree.SubElement(bpr, A + 'effectLst')
        l._element.cSld.insert(0, b)
    for l in (cover, photo, divider): bg(l, SURF)

    def d_cover(s):
        s.shapes.add_picture(TH + "-cover.jpg", 0, 0, px(1280), px(720)).name = "Theme cover"
        shade(s, 0, 0, 1280, 720, ((0, 92), (40, 74), (66, 0)))
    _draw(prs, cover, d_cover)
    def d_agenda(s):
        s.shapes.add_picture(TH + "-agenda.jpg", 0, 0, px(400), px(720)).name = "Theme agenda"
        shade(s, 0, 0, 400, 720, ((0, 96), (34, 72), (70, 15), (100, 55)), ang=5400000)
        text(s, 64, 80, 300, 60, "Contents", size=33, color=ONSURF, bold=True)
        text(s, 64, 146, 300, 24, "발표 순서", size=14, color=HILITE, bold=True)
        rect(s, 64, 640, 64, 8, ACCBAR, MSO_SHAPE.ROUNDED_RECTANGLE, radius=4)
        rect(s, 480, 120, 736, 2, DEEP)
    _draw(prs, agenda, d_agenda)
    def d_divider(s):
        s.shapes.add_picture(TH + "-divider.jpg", 0, 0, px(1280), px(720)).name = "Theme divider"
        text(s, 72, 104, 300, 20, "CHAPTER", size=10.5, color=SLABEL, bold=True)
        text(s, 60, 130, 600, 220, "{NUM}", size=150, color=HILITE, bold=True, spacing=0.9).name = "Chapter number"
    _draw(prs, divider, d_divider)
    _ph(divider.shapes._spTree, "title", "Chapter title", xywh=(64, 380, 900, 70), lst=_lvl1(39, ONSURF))
    for l in (body, barl): _ph(l.shapes._spTree, "title", "Title")
    _draw(prs, body, lambda s: page_number(s, 1132, 690, 100, 18))
    def d_bar(s):
        grad(rect(s, 0, 656, 1280, 64, DEEP), BARG).name = "Key message bar"
        text(s, 48, 656, 140, 64, "KEY MESSAGE", size=10.5, color=ONBAR, bold=True, anchor=MSO_ANCHOR.MIDDLE).name = "Key message label"
        rect(s, 176, 676, 1, 24, TEAL).name = "Key message rule"
        page_number(s, 1132, 690, 100, 18, color=BARNUM)   # same place as on '본문' (only the colour changes on the bar)
    _draw(prs, barl, d_bar)
    _ph(barl.shapes._spTree, "body", "Key message", idx=13, xywh=(200, 656, 936, 64), lst=_lvl1(16, ONBAR, w=700, algn='ctr'),
        prompt="결론 문장 — 강조 구절 하나만 #EAA700", anchor='ctr')
    for l in lays: _renumber(l.shapes._spTree)

    # one master per chapter, then strip the template down to the common master
    out = {}
    for i, (num, name) in enumerate(chapters):
        m = _clone_master(prs, T)
        tag = f"{num} {name}"
        _name(m, tag); _theme_name(m, tag)
        _set_text(m.shapes._spTree, "Section tag", tag)
        pill = next(sh for sh in m.shapes if sh.name == "Section tag")
        pill.width = px(24 + len(tag) * 12.5)
        for l in list(m.slide_layouts):
            if l.name in ("표지", "표지 사진", "목차"): m.slide_layouts.remove(l)
        _set_text(_layout(m, "간지").shapes._spTree, "Chapter number", f"{i + 1:02d}")
        out[i] = {l.name: l for l in m.slide_layouts}
    for l in list(T.slide_layouts):
        if l.name in ("간지", "본문", "본문 + 키 메시지"): T.slide_layouts.remove(l)
    for el in list(tree)[2:]:
        if el.find('.//' + P + 'ph') is None: tree.remove(el)      # common master: no header art
    _name(T, "PPT-Fab · 공통"); _theme_name(T, "PPT-Fab · 공통")
    out["공통"] = {l.name: l for l in T.slide_layouts}
    _renumber_ids(prs)
    return out

def add(prs, layout, title=None, message=None, bg=None):
    """Add a slide on a layout. message = (before, emphasis, after) — the emphasis run is amber."""
    s = prs.slides.add_slide(layout)
    for ph in list(s.placeholders):
        t = ph.placeholder_format.type
        if t is not None and ph.placeholder_format.idx == 0:          # title
            if title: ph.text_frame.text = title
            else: ph._element.getparent().remove(ph._element)
        elif ph.placeholder_format.idx == 13:                         # key-message sentence
            if not message: ph._element.getparent().remove(ph._element); continue
            p = ph.text_frame.paragraphs[0]
            for k, seg in enumerate(message):
                if not seg: continue
                r = p.add_run(); r.text = seg
                if k == 1: r.font.color.rgb = H(KEYHI)
    if bg:
        s.background.fill.solid(); s.background.fill.fore_color.rgb = H(bg)
    return s
