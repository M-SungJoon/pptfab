"""Recolour a cover design's images (cover, agenda, divider) from the forest palette to another colour palette.

Usage: python tools/fd_theme_recolor.py <theme> <palette> <out_dir>
  e.g. python tools/fd_theme_recolor.py general charcoal %TEMP%/themes-charcoal
  then build with FD_PALETTE=charcoal FD_THEME_DIR=<out_dir>.
  (fd_master.theme_dir() does this on its own for any palette but forest, into a temp cache.)

Gradient map on luminance: the forest ground (night → deep → teal → cream lines) is mapped onto the same roles of
the new palette, and the one amber point keeps its role as the new accent. The drawing itself is not changed.
"""
import sys
from pathlib import Path
import numpy as np
from PIL import Image
sys.path.insert(0, str(Path(__file__).resolve().parent))
import fd_presets as FP
import fd_master as FM

def _arr(h): return np.array(FP._rgb(h), dtype=np.float32)
def _l(c): return c @ np.array([0.299, 0.587, 0.114], dtype=np.float32)

def recolor(src, dst, new, light=False):
    old = FP.FOREST
    keys = ("NIGHT", "DEEP", "TEAL", "MIST", "CREAM")
    lo = np.array([_l(_arr(old[k])) for k in keys]); lo[0] = 0.0; lo[-1] = max(lo[-1], 250.0)
    order = np.argsort(lo); lo = lo[order]
    # light mode: the ground turns to paper and the lines darken toward the brand colour (luminance inverted)
    new_keys = keys if light is False else ("CREAM", "TINT2", "SAGE", "TEAL", "DEEP")
    cols = np.stack([_arr(new[k]) for k in new_keys])[order]
    im = np.asarray(Image.open(src).convert("RGB"), dtype=np.float32)
    L = _l(im)
    out = np.stack([np.interp(L, lo, cols[:, i]) for i in range(3)], axis=-1)
    r, g, b = im[..., 0], im[..., 1], im[..., 2]
    w = np.clip((r - b - 70) / 90, 0, 1) * np.clip((r - g + 10) / 40, 0, 1)   # amber: red well above blue and green
    acc = _arr(new["ACCBAR" if light else "HILITE"]) * np.clip(L / _l(_arr(old["AMBER"])), 0, 1.2)[..., None]
    out = out * (1 - w[..., None]) + np.clip(acc, 0, 255) * w[..., None]
    Image.fromarray(out.clip(0, 255).astype(np.uint8)).save(dst, quality=88)

if __name__ == "__main__":
    theme, pid, out = sys.argv[1], sys.argv[2], Path(sys.argv[3])
    out.mkdir(parents=True, exist_ok=True)
    new = FP.tokens(pid)
    src = FM.forest_theme_dir(theme)
    for part in ("cover", "agenda", "divider"):
        recolor(src / f"{theme}-{part}.jpg", out / f"{theme}-{part}.jpg", new, light=FP.mode(pid) == "light")
    print(theme, pid, "->", out)
