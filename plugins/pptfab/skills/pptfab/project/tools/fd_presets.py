"""PPT-Fab presets: colour themes and font sets (brand book §3, §4).

Only colour values and font names change between presets; every layout, size, weight step, component and colour
*rule* stays the same. A colour theme is four Color Hunt roles — deep (brand, the one hue on slides), secondary
(second step of the same hue), accent (the one highlight) and paper (warm panel / text on deep) — and every other
token is derived from them with the same formulas, then pushed darker until the contrast rules hold.

Pick with environment variables (default = forest + pretendard + default layout, identical to the original deck):
    FD_PALETTE=<PALETTES id>   FD_FONT=pretendard|freesentation|nanum   FD_LAYOUT=default|glass|editorial|geometric
    FD_SIZE=small|large   (text size of the body slides, brand book §3-3; default small = the original sizes)
"""
import os

PALETTES = {   # id: (name, deep, secondary, accent, paper, Color Hunt source)
    "forest":   ("포레스트", "004445", "2C786C", "EAA700", "FAF5E4", "004445 2C786C F8B400 FAF5E4 (현재)"),
    "peacock":  ("피콕", "184848", "007878", "A8C030", "E6F2E7", "COLOURlovers 184848 006060 007878 A8C030 F0F0D8 (바탕 E6F2E7은 사용자 지정)"),
    "ocean":    ("오션 블루", "1B365D", "005A9C", "60C1E5", "F4FAFC", "Color Hunt 1B365D 005A9C 60C1E5 A0E0EF (밝은 바탕이 없어 F4FAFC 보충)"),
    "harbor":   ("하버 블루", "22456A", "3368A0", "0C59D1", "EDF7FE", "Color Hunt 3368A0 66A3BF C8DFDB F2EFE7 (파랑을 22456A로 짙게, 보조 3368A0; 강조 0C59D1·바탕 EDF7FE는 사용자 지정)"),
    "midnight": ("미드나잇·틸", "1C2541", "3A506B", "5BC0BE", "F3F4F1", "0B132B 1C2541 3A506B 5BC0BE"),
    "darkyellow": ("다크·옐로", "222831", "4F5966", "FFD369", "EEEEEE", "Color Hunt 222831 393E46 FFD369 EEEEEE (보조 393E46은 칸 바탕이 탁해져 4F5966으로 밝힘)"),
    "blush":    ("블러시·차콜", "4A4A4A", "A8737F", "440E14", "FFF5F5", "FFF5F5 F7D6D0 E2B4BD 4A4A4A (Pastel; 장밋빛 E2B4BD는 A8737F로 진하게; 강조 440E14는 사용자 지정)"),
    "charcoal": ("차콜·오렌지", "303841", "4F7F86", "FF7B52", "EFE8DD", "EFE8DD 76ABAE 303841 FF5722 (주황은 짙은 바탕 대비 4.5:1에 맞춰 밝힘)"),
}

# Surface mode (brand book §3): which colour the big surfaces — cover, agenda strip, divider, key-message bar — take.
#   dark  = deep/night ground, paper text, accent highlight (the original rule)
#   light = paper ground, deep text, accent-ink highlight; a pale accent is a fill, never text
# Layout, sizes, components and every contrast threshold are the same in both modes; only the side of each pair flips.
LIGHT = {"harbor"}
def mode(pid): return "light" if pid in LIGHT else "dark"

FONTS = {      # id: (name, {weight: (typeface, bold flag)}, note)
    "pretendard": ("Pretendard", {400: ("Pretendard", False), 500: ("Pretendard Medium", False),
                   600: ("Pretendard SemiBold", False), 700: ("Pretendard", True), 800: ("Pretendard ExtraBold", False)}, ""),
    "freesentation": ("Freesentation", {400: ("Freesentation 4 Regular", False), 500: ("Freesentation 5 Medium", False),
                      600: ("Freesentation 6 SemiBold", False), 700: ("Freesentation 7 Bold", False),
                      800: ("Freesentation 8 ExtraBold", False)}, ""),
    "nanum": ("나눔고딕", {400: ("NanumGothic", False), 500: ("NanumGothic", False), 600: ("NanumGothic", True),
              700: ("NanumGothic", True), 800: ("NanumGothicExtraBold", False)},
              "굵기가 4단계(Light·Regular·Bold·ExtraBold)뿐이라 500→Regular, 600→Bold로 묶임"),
}
# the desktop font files each set needs (brand book §11): fd_make_kit.py bundles them in the kit, SETUP.cmd installs
# the missing ones for the current user, fd_check_setup.py looks for them by file name
FONT_FILES = {
    "pretendard": ["Pretendard-Regular.ttf", "Pretendard-Medium.ttf", "Pretendard-SemiBold.ttf", "Pretendard-Bold.ttf",
                   "Pretendard-ExtraBold.ttf"],
    "freesentation": ["Freesentation-4Regular.ttf", "Freesentation-5Medium.ttf", "Freesentation-6SemiBold.ttf",
                      "Freesentation-7Bold.ttf", "Freesentation-8ExtraBold.ttf"],
    "nanum": ["NanumGothic.ttf", "NanumGothicBold.ttf", "NanumGothicExtraBold.ttf"],
}

# text size (brand book §3-3): id: (name, step on body-slide text under 20pt, note). Applied by fd_textsize.py on save.
SIZES = {
    "small": ("작게", 1.0, "본문 14pt · 세부 12pt · 캡션 10.5pt (처음 크기)"),
    "large": ("크게", 1.15, "본문 16pt · 세부 14pt · 캡션 12pt"),
}

# ---------------------------------------------------------------- colour maths
def _rgb(h): return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))
def _hex(c): return "".join(f"{max(0, min(255, round(v))):02X}" for v in c)
def mix(a, b, t): return _hex(x * (1 - t) + y * t for x, y in zip(_rgb(a), _rgb(b)))
def lum(h):
    def ch(v):
        v /= 255; return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    r, g, b = (ch(v) for v in _rgb(h)); return 0.2126 * r + 0.7152 * g + 0.0722 * b
def contrast(a, b):
    la, lb = sorted((lum(a), lum(b)), reverse=True); return (la + 0.05) / (lb + 0.05)
def _lift_until(c, against, ratio):
    """Raise lightness (HLS, hue and saturation kept) until c reaches ratio against a dark colour."""
    import colorsys
    h, l, sat = colorsys.rgb_to_hls(*(v / 255 for v in _rgb(c)))
    for _ in range(60):
        if contrast(c, against) >= ratio: return c
        l = min(1.0, l + 0.015); c = _hex(v * 255 for v in colorsys.hls_to_rgb(h, l, sat))
    return c
def _darken_until(c, against, ratio, toward="000000"):
    for i in range(41):
        if contrast(c, against) >= ratio: return c
        c = mix(c, toward, 0.04)
    return c

FOREST = {   # the hand-tuned original values; forest uses these exactly
    "DEEP": "004445", "TEAL": "2C786C", "AMBER": "EAA700", "CREAM": "FAF5E4", "DEEP2": "0D5054", "TEAL1": "206664",
    "TEAL2": "347C73", "MIST": "769E9F", "TINT": "DCEBE6", "TINT2": "EEF4F1", "SAGE": "8FB9A8", "NIGHT": "00302F",
    "ACCINK": "8A5F00", "ATINT": "FDEFC2", "ONACC": "10231F", "S200": "F2EDD9", "TRACK": "ECE6D0", "LINE": "E3DCC4",
    "SAND": "C9C0A3", "ROWLINE": "EEE9DA", "MUTED": "5F6E6A", "SOFT1": "E8EFEA", "SOFT2": "C9D6D0", "LABEL": "93A8A2",
    "PNUM": "B3C7C0",
}

def derive(deep, sec, acc, paper):
    W, K = "FFFFFF", "000000"
    c = {"DEEP": deep, "TEAL": sec, "AMBER": acc, "CREAM": paper}
    c["DEEP2"] = _darken_until(mix(deep, sec, .25), paper, 8.0, deep)
    c["TEAL1"] = _darken_until(mix(deep, sec, .60), paper, 6.0, deep)
    c["TEAL2"] = _darken_until(mix(sec, W, .05), paper, 4.5, deep)   # lightest fill that carries paper text
    c["MIST"] = mix(sec, W, .38)
    c["TINT"], c["TINT2"], c["SAGE"] = mix(sec, W, .84), mix(sec, W, .92), mix(sec, W, .50)
    c["NIGHT"] = mix(deep, K, .25)
    c["ATINT"] = mix(acc, W, .75)
    # accent text on white / tint: a dark accent is its own ink; a light one is darkened
    c["ACCINK"] = acc if contrast(acc, c["ATINT"]) >= 4.5 else _darken_until(mix(acc, K, .25), c["ATINT"], 4.5)
    c["ONACC"] = _darken_until(mix(deep, K, .45), acc, 4.5)
    c["INKD"] = c["ONACC"]   # dark body ink (procedure diagrams); stays dark even when text on a dark accent turns light
    if contrast(c["ONACC"], acc) < 4.5: c["ONACC"] = paper if contrast(paper, acc) >= contrast(W, acc) else W   # dark accent: light text
    for k, t in (("S200", .035), ("ROWLINE", .045), ("TRACK", .055), ("LINE", .09), ("SAND", .20)):
        c[k] = mix(paper, K, t)
    c["MUTED"] = _darken_until(mix("6B6B6B", deep, .15), W, 4.5)
    for k, t, r in (("SOFT1", .08, 9.0), ("SOFT2", .22, 7.0), ("PNUM", .32, 4.5), ("LABEL", .45, 3.0)):
        c[k] = mix(paper, sec, t)
        for _ in range(40):
            if contrast(c[k], deep) >= r: break
            c[k] = mix(c[k], W, .1)
    return c

def surfaces(c, m):
    """Add the surface tokens of mode m to a token dict c (in place) and return it."""
    if m == "dark":
        W = "FFFFFF"   # a dark accent is lifted toward white until it reads on the dark surfaces
        c.update(SURF=c["NIGHT"], SHADE=c["NIGHT"], PHOTOSH=c["DEEP"], ONSURF=c["CREAM"], ONSURF2=c["SOFT1"], ONSURF3=c["SOFT2"],
                 HILITE=_lift_until(c["AMBER"], c["NIGHT"], 4.5), SLABEL=c["LABEL"],
                 BAR1=c["DEEP"], BAR2=c["DEEP2"], ONBAR=c["CREAM"], BARNUM=c["PNUM"])
        c["BARHI"] = _lift_until(c["AMBER"], c["DEEP"], 4.5)
        if contrast(c["AMBER"], c["DEEP"]) < 4.5 and contrast(c["ACCINK"], c["TINT"]) >= 4.5:
            # dark accent (e.g. burgundy on charcoal): the key-message bar turns light so the phrase keeps the accent itself
            c.update(BAR1=c["TINT"], BAR2=c["TINT2"], ONBAR=c["DEEP"], BARHI=c["ACCINK"],
                     BARNUM=_darken_until(c["MUTED"], c["TINT"], 3.0))
        c["ACCBAR"] = c["HILITE"]
        c["ONACCBAR"] = "1E1E1E" if contrast("1E1E1E", c["ACCBAR"]) >= contrast(W, c["ACCBAR"]) else W
    else:
        p = c["CREAM"]
        c.update(SURF=p, SHADE=p, PHOTOSH=p, ONSURF=c["DEEP"],
                 ONSURF2=_darken_until(mix(c["TEAL"], c["DEEP"], .35), p, 6.0, c["DEEP"]),
                 ONSURF3=_darken_until(c["TEAL"], p, 4.5, c["DEEP"]),
                 HILITE=_darken_until(c["ACCINK"], p, 4.5), ACCBAR=_darken_until(c["AMBER"], p, 1.6),
                 BAR1=c["TINT"], BAR2=c["TINT2"], ONBAR=c["DEEP"])
        c["SLABEL"] = c["ONSURF3"]
        c["ONACCBAR"] = "1E1E1E" if contrast("1E1E1E", c["ACCBAR"]) >= contrast("FFFFFF", c["ACCBAR"]) else "FFFFFF"
        c["BARHI"] = _darken_until(c["ACCINK"], c["TINT"], 4.5)
        c["BARNUM"] = _darken_until(c["MUTED"], c["TINT"], 3.0)
    return c

SWAP_NOTE_BAR = {"harbor"}   # user choice: note card and key-message bar trade fills

def tokens(pid):
    c = dict(FOREST) if pid == "forest" else derive(*PALETTES[pid][1:5])
    c = surfaces(c, mode(pid))
    c["NOTEBG"] = c["ATINT"]
    if pid in SWAP_NOTE_BAR:
        c["NOTEBG"] = c["BAR1"]
        c.update(BAR1=c["ATINT"], BAR2=c["ATINT"])
        c["ONBAR"] = _darken_until(c["ONBAR"], c["BAR1"], 7.0)
        c["BARHI"] = _darken_until(c["BARHI"], c["BAR1"], 4.5)
        c["BARNUM"] = _darken_until(c["BARNUM"], c["BAR1"], 3.0)
    return c

# Layout (brand book §2-2) — the fourth deck choice: the frame of every slide (cover, agenda, divider, header, key
# message bar, page number) and where the body sits. Colours and fonts above stay the same in every layout.
# id: (name, description). Drawing lives in fd_layouts.py; 'default' is the original PPT-Fab frame.
LAYOUTS = {
    "default":   ("기본", "흰 바탕 + 장 꼬리표 · 그라데이션 머리 선 · 짙은 키 메시지 띠 (처음 디자인)"),
    "glass":     ("글래스", "빛 번짐 바탕 위 반투명 유리판 · 표지와 간지도 유리 패널 · 키 메시지는 유리 막대"),
    "editorial": ("에디토리얼·레일", "왼쪽 짙은 목차 레일 + 직각 편집 그리드 · 선으로 나눔 · 키 메시지는 SUMMARY 한 줄"),
    "geometric": ("기하학 프레임", "짙은 머리띠 + 다면 삼각형(파셋) · 원형 아이콘 링 · 키 메시지는 아래 옅은 띠"),
}
# body zone of each layout in px (brand book §7-2): x0, x1, top, bottom with a key-message bar, bottom without one.
# fd_fill_check.py judges against these; fd_layouts.fit_body() maps the default zone onto them.
LAYOUT_BOX = {
    "default":   (48, 1232, 128, 640, 672),
    "glass":     (56, 1224, 140, 608, 672),
    "editorial": (260, 1224, 98, 610, 670),
    "geometric": (48, 1232, 145, 642, 672),
}

PALETTE_ID = os.environ.get("FD_PALETTE", "forest")
FONT_ID = os.environ.get("FD_FONT", "pretendard")
LAYOUT_ID = os.environ.get("FD_LAYOUT", "default")
SIZE_ID = os.environ.get("FD_SIZE", "small")
if SIZE_ID not in SIZES: raise SystemExit(f"FD_SIZE='{SIZE_ID}' — choose one of: {', '.join(SIZES)}")
if LAYOUT_ID not in LAYOUTS: raise SystemExit(f"FD_LAYOUT='{LAYOUT_ID}' — choose one of: {', '.join(LAYOUTS)}")
MODE = mode(PALETTE_ID)
C = tokens(PALETTE_ID)
WEIGHT = FONTS[FONT_ID][1]

def report(pid):
    """Contrast checks of one palette against the brand-book rules."""
    c = tokens(pid)
    rows = [("paper on deep", c["CREAM"], c["DEEP"], 7.0), ("paper on deep-2", c["CREAM"], c["DEEP2"], 7.0),
            ("paper on teal-1", c["CREAM"], c["TEAL1"], 4.5), ("paper on teal-2", c["CREAM"], c["TEAL2"], 4.5),
            ("on-accent on accent", c["ONACC"], c["AMBER"], 4.5),
            ("accent-ink on white", c["ACCINK"], "FFFFFF", 4.5), ("deep on tint (표 머리)", c["DEEP"], c["TINT"], 7.0),
            ("muted on white", c["MUTED"], "FFFFFF", 4.5), ("ink on paper", "1E1E1E", c["CREAM"], 7.0),
            # surfaces (mode-dependent pairs, same thresholds)
            ("title on surface (표지·간지)", c["ONSURF"], c["SURF"], 7.0), ("sub-text on surface", c["ONSURF2"], c["SURF"], 4.5),
            ("highlight on surface (장 번호)", c["HILITE"], c["SURF"], 4.5), ("text on key bar", c["ONBAR"], c["BAR1"], 7.0),
            ("highlight on key bar (강조 구절)", c["BARHI"], c["BAR1"], 4.5), ("chip text on accent bar", c["ONACCBAR"], c["ACCBAR"], 4.5)]
    return c, [(n, round(contrast(a, b), 2), r) for n, a, b, r in rows]

if __name__ == "__main__":
    for pid in PALETTES:
        c, rows = report(pid)
        print(pid, mode(pid), " ".join(f"{k}={v}" for k, v in c.items()))
        for n, v, r in rows: print(f"   {'OK ' if v >= r else 'LOW'} {n}: {v} (≥{r})")
