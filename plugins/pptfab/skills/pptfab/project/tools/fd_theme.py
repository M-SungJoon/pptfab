"""Turn two images (generated line drawings, or the user's own) into one cover design set (brand book 8-1).

Usage: python tools/fd_theme.py <theme> <cover.png> <divider.png> [shift_px] [--out DIR]
  -> field-deck/images/themes/<theme>-cover.jpg (1920x1080), -agenda.jpg (600x1080 strip of the cover), -divider.jpg
  shift_px pushes the divider drawing right when it reaches the sub-list.
  --out DIR writes the set elsewhere (e.g. the deck folder). Build with FD_THEME_DIR=DIR to use it as it is,
  without recolouring: the way to use the user's own image (brand book 8-1, option 3). One image may serve as both cover and divider.
Without arguments it rebuilds every bundled theme (general + 16 business types, brand book 8-1).
"""
import sys
from PIL import Image
from pathlib import Path
ROOT = Path(__file__).resolve().parents[2]
G = str(ROOT / "images" / "generated") + "/"
T = str(ROOT / "images" / "themes") + "/"
src = {
 "general": (G+"brand/general-glass-cover.png", G+"brand/general-glass-divider.png", 0),   # 2026-12-16: translucent glass squares (was contour lines)
 "road":    (G+"types/road-2-line.png",      G+"types/road-2-line-divider.png", 140),
 "estate":  (G+"types/estate-2-line.png",    G+"types/estate-2-line-divider.png", 0),
 "urban":   (G+"types/v2/urban-cover.png", G+"types/v2/urban-divider.png", 0),
 "energy":  (G+"types/v2/energy-cover.png", G+"types/v2/energy-divider.png", 0),
 "port":    (G+"types/v2/port-cover.png", G+"types/v2/port-divider.png", 257),
 "water":   (G+"types/v2/water-cover.png", G+"types/v2/water-divider.png", 0),
 "rail":    (G+"types/v2/rail-cover.png", G+"types/v2/rail-divider.png", 181),
 "airport": (G+"types/v2/airport-cover.png", G+"types/v2/airport-divider.png", 0),
 "river":   (G+"types/v2/river-cover.png", G+"types/v2/river-divider.png", 70),
 "reclaim": (G+"types/v2/reclaim-cover.png", G+"types/v2/reclaim-divider.png", 260),
 "tourism": (G+"types/v2/tourism-cover.png", G+"types/v2/tourism-divider.png", 54),
 "mountain":(G+"types/v2/mountain-cover.png", G+"types/v2/mountain-divider.png", 165),
 "sports":  (G+"types/v2/sports-cover.png", G+"types/v2/sports-divider.png", 184),
 "waste":   (G+"types/v2/waste-cover.png", G+"types/v2/waste-divider.png", 102),
 "defense": (G+"types/v2/defense-cover.png", G+"types/v2/defense-divider.png", 151),
 "quarry":  (G+"types/v2/quarry-cover.png", G+"types/v2/quarry-divider.png", 0),
}
def fit(p):
    im = Image.open(p).convert("RGB"); W, H = im.size; r = 16/9
    if W/H > r: nw = int(H*r); im = im.crop(((W-nw)//2, 0, (W-nw)//2+nw, H))
    else: nh = int(W/r); im = im.crop((0, (H-nh)//2, W, (H-nh)//2+nh))
    return im.resize((1920, 1080), Image.LANCZOS)
args = sys.argv[1:]
if "--out" in args:
    i = args.index("--out"); T = str(Path(args[i+1]).resolve()) + "/"; Path(T).mkdir(parents=True, exist_ok=True); del args[i:i+2]
if len(args) >= 3:
    src = {args[0]: (args[1], args[2], int(args[3]) if len(args) > 3 else 0)}
for k, (cv, dv, shift) in src.items():
    c = fit(cv); c.save(T+f"{k}-cover.jpg", quality=86)
    off = int((1920*720/1080*1.0 - 400) * 0.78 * 1.5)   # same crop as the agenda preview (78% x)
    c.crop((off, 0, off+600, 1080)).save(T+f"{k}-agenda.jpg", quality=86)
    d = fit(dv)
    if shift:                                            # push the drawing right, fill with the ground colour
        bgc = d.getpixel((8, 8)); n = Image.new("RGB", d.size, bgc); n.paste(d.crop((0, 0, 1920-shift, 1080)), (shift, 0)); d = n
    d.save(T+f"{k}-divider.jpg", quality=86)
    print(k, "ok")
