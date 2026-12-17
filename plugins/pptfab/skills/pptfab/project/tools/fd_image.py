"""PPT-Fab image helper — build a slot prompt, then grade the result to the palette.

  python fd_image.py prompt --slot cover --subject "a narrow natural stream curving through a rural valley with rice paddies" --cue "a silt fence along the stream bank"
  python fd_image.py grade generated.png --slot cover --strength 0.2 -o cover.jpg

Needs Pillow and numpy for `grade`. See image-generation.md for the rules.
"""
import argparse
import sys

SLOTS = {
    #        frame                                              size        ratio
    "cover":   ("High drone photograph looking down at",          (1920, 1080), 16 / 9),
    "divider": ("Minimal abstract background of",                 (1920, 1080), 16 / 9),
    "concept": ("Clean documentary photograph of",                (1440, 1080), 4 / 3),
    "spot":    ("Flat vector-style illustration of a single",     (1024, 1024), 1.0),
}
STYLE_PHOTO = ("soft overcast light, slightly desaturated, cool dark green and deep teal tones, "
               "warm cream highlights, one tiny amber accent, calm and documentary")
STYLE_SPOT = ("flat 2D, deep teal and sage with cream, one small amber detail, "
              "transparent background, generous padding")
SPACE = {"cover": "large calm dark negative space on the left half",
         "divider": "large empty calm area on the left",
         "concept": "", "spot": ""}
BAN = "no text, no letters, no logos, no people, no watermark"
STOPS = [(0.0, (0x00, 0x30, 0x2F)), (0.35, (0x00, 0x44, 0x45)), (0.62, (0x2C, 0x78, 0x6C)),
         (0.82, (0x8F, 0xB9, 0xA8)), (1.0, (0xFA, 0xF5, 0xE4))]


def build_prompt(slot, subject, cue=""):
    frame = SLOTS[slot][0]
    style = STYLE_SPOT if slot == "spot" else STYLE_PHOTO
    parts = [f"{frame} {subject.strip()}" + (f", {cue.strip()}" if cue else ""), style]
    if SPACE[slot]:
        parts.append(SPACE[slot])
    parts.append(BAN)
    return ". ".join(parts) + "."


def grade(src, out, slot, strength):
    import numpy as np
    from PIL import Image
    w, h = SLOTS[slot][1]
    ratio = SLOTS[slot][2]
    im = Image.open(src)
    if slot == "spot":
        im.convert("RGBA").resize((w, h), Image.LANCZOS).save(out)
        return
    im = im.convert("RGB")
    W, H = im.size
    if W / H > ratio:
        nw = int(H * ratio); im = im.crop(((W - nw) // 2, 0, (W - nw) // 2 + nw, H))
    else:
        nh = int(W / ratio); im = im.crop((0, (H - nh) // 2, W, (H - nh) // 2 + nh))
    im = im.resize((w, h), Image.LANCZOS)
    if strength > 0:
        lum = np.asarray(im.convert("L")).astype(float) / 255
        span = lum.max() - lum.min() or 1
        lum = (lum - lum.min()) / span
        gm = np.zeros(lum.shape + (3,))
        for (p0, c0), (p1, c1) in zip(STOPS, STOPS[1:]):
            m = (lum >= p0) & (lum <= p1)
            t = ((lum - p0) / (p1 - p0))[..., None]
            gm[m] = (np.array(c0) * (1 - t) + np.array(c1) * t)[m]
        mixed = np.asarray(im).astype(float) * (1 - strength) + gm * strength
        im = Image.fromarray(mixed.clip(0, 255).astype("uint8"))
    im.save(out, quality=86, optimize=True)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("prompt"); p.add_argument("--slot", choices=SLOTS, required=True)
    p.add_argument("--subject", required=True); p.add_argument("--cue", default="")
    g = sub.add_parser("grade"); g.add_argument("src"); g.add_argument("-o", "--out", required=True)
    g.add_argument("--slot", choices=SLOTS, required=True)
    g.add_argument("--strength", type=float, default=0.2)
    a = ap.parse_args(argv)
    if a.cmd == "prompt":
        print(build_prompt(a.slot, a.subject, a.cue))
    else:
        grade(a.src, a.out, a.slot, max(0.0, min(1.0, a.strength)))
        print(a.out)


if __name__ == "__main__":
    sys.exit(main())
