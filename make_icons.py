"""Builds the ip-functions add-on icons and Marketplace card banner into ./listing/."""
import os
from PIL import Image, ImageDraw, ImageFont

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "listing")
os.makedirs(OUT, exist_ok=True)
FONT_B = "C:/Windows/Fonts/segoeuib.ttf"
FONT_R = "C:/Windows/Fonts/segoeui.ttf"
TEAL = (14, 116, 144)      # #0E7490
TEAL_D = (21, 94, 117)     # #155E75
WHITE = (255, 255, 255)
SS = 8                     # supersampling factor


def centered(d, cx, cy, text, font, fill):
    l, t, r, b = d.textbbox((0, 0), text, font=font)
    d.text((cx - (l + r) / 2, cy - (t + b) / 2), text, font=font, fill=fill)


def icon(size, detail=True):
    S = size * SS
    im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    pad = S * 0.04
    d.rounded_rectangle([pad, pad, S - pad, S - pad], radius=S * 0.2, fill=TEAL)
    if detail:
        # "IP" with a subnet tree underneath: one network node feeding three hosts.
        centered(d, S / 2, S * 0.36, "IP", ImageFont.truetype(FONT_B, int(S * 0.40)), WHITE)
        lw = max(1, int(S * 0.028))
        top = (S * 0.5, S * 0.62)
        hosts = [(S * 0.28, S * 0.80), (S * 0.5, S * 0.80), (S * 0.72, S * 0.80)]
        d.line([top, (S * 0.5, S * 0.71)], fill=WHITE, width=lw)
        d.line([(S * 0.28, S * 0.71), (S * 0.72, S * 0.71)], fill=WHITE, width=lw)
        for x, y in hosts:
            d.line([(x, S * 0.71), (x, y)], fill=WHITE, width=lw)
        r = S * 0.045
        d.ellipse([top[0] - r * 1.2, top[1] - r * 1.2, top[0] + r * 1.2, top[1] + r * 1.2], fill=WHITE)
        for x, y in hosts:
            d.ellipse([x - r, y - r, x + r, y + r], fill=WHITE)
    else:
        centered(d, S / 2, S * 0.47, "IP", ImageFont.truetype(FONT_B, int(S * 0.56)), WHITE)
    return im.resize((size, size), Image.LANCZOS)


for size, detail in [(16, False), (32, False), (48, True), (96, True), (128, True)]:
    icon(size, detail).save(os.path.join(OUT, f"icon-{size}.png"))

# 220x140 card banner
W, H = 220, 140
b = Image.new("RGB", (W * SS, H * SS), WHITE)
ic = icon(64, True).resize((64 * SS, 64 * SS), Image.LANCZOS)
b.paste(ic, (78 * SS, 18 * SS), ic)
d = ImageDraw.Draw(b)
centered(d, W * SS / 2, 100 * SS, "ip-functions", ImageFont.truetype(FONT_B, 22 * SS), TEAL_D)
centered(d, W * SS / 2, 122 * SS, "IPv4 subnet formulas", ImageFont.truetype(FONT_R, 12 * SS), (71, 85, 105))
b.resize((W, H), Image.LANCZOS).save(os.path.join(OUT, "banner-220x140.png"))
print("wrote", sorted(os.listdir(OUT)))
