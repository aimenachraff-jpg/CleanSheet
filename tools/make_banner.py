"""Render the CleanSheet banner (1200x627) used in the README and on LinkedIn.

Design: dark, high-contrast image. Left side carries the claim and the
differentiator; right side shows a stylised before/after card with one
deliberately yellow, unresolved cell ("flagged, not guessed").

Run:  python tools/make_banner.py
Out:  docs/assets/banner.png
"""
import os
from PIL import Image, ImageDraw, ImageFilter, ImageFont

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "docs", "assets")
os.makedirs(OUT, exist_ok=True)

W, H = 1200, 627
S = 2  # supersample factor

BG_TOP = (7, 17, 12)
BG_BOT = (4, 10, 7)
INK = (242, 247, 244)
MUTED = (148, 168, 156)
DIM = (96, 116, 104)
CARD = (12, 23, 18)
CARD_EDGE = (30, 48, 38)
LINE = (26, 42, 33)
MINT = (110, 231, 165)
GREEN = (52, 211, 153)
GREEN_DARK = (5, 150, 105)
YELLOW = (250, 204, 21)
YELLOW_SOFT = (250, 204, 21, 26)

FONT_DIR = r"C:\Windows\Fonts"


def font(name, size, variation=None):
    f = ImageFont.truetype(os.path.join(FONT_DIR, name), size * S)
    if variation:
        f.set_variation_by_name(variation)
    return f


HEAD = font("bahnschrift.ttf", 76, "Bold")
SUB = font("segoeui.ttf", 25)
SUB_B = font("segoeuib.ttf", 25)
SMALL = font("segoeui.ttf", 16)
SMALL_B = font("segoeuib.ttf", 16)
TINY = font("segoeuib.ttf", 11)
MONO = font("CascadiaMono.ttf", 15)
MONO_S = font("CascadiaMono.ttf", 13)
ROW = font("segoeui.ttf", 17)
ROW_MONO = font("CascadiaMono.ttf", 16)
ROW_AR = font("segoeui.ttf", 17)

canvas = Image.new("RGB", (W * S, H * S), BG_TOP)
draw = ImageDraw.Draw(canvas, "RGBA")


def px(v):
    return int(round(v * S))


# ---------------------------------------------------------------- background
# vertical gradient
grad = Image.new("RGB", (1, H * S))
for y in range(H * S):
    t = y / (H * S - 1)
    grad.putpixel((0, y), tuple(int(a + (b - a) * t) for a, b in zip(BG_TOP, BG_BOT)))
canvas.paste(grad.resize((W * S, H * S)), (0, 0))

# soft green glow behind the card
glow = Image.new("RGBA", (W * S, H * S), (0, 0, 0, 0))
gd = ImageDraw.Draw(glow)
gd.ellipse([px(690), px(60), px(1260), px(600)], fill=(16, 185, 129, 26))
gd.ellipse([px(800), px(160), px(1150), px(480)], fill=(52, 211, 153, 22))
glow = glow.filter(ImageFilter.GaussianBlur(px(60)))
canvas.paste(glow, (0, 0), glow)

# faint spreadsheet grid
grid = Image.new("RGBA", (W * S, H * S), (0, 0, 0, 0))
gdr = ImageDraw.Draw(grid)
for x in range(0, W + 1, 48):
    gdr.line([px(x), 0, px(x), px(H)], fill=(148, 168, 156, 7), width=1)
for y in range(0, H + 1, 48):
    gdr.line([0, px(y), px(W), px(y)], fill=(148, 168, 156, 7), width=1)
canvas.paste(grid, (0, 0), grid)

# a thin mint rule along the top edge
draw.rectangle([0, 0, px(W), px(2)], fill=(52, 211, 153, 90))


# ------------------------------------------------------------------- helpers
def text(x, y, s, f, fill, anchor="lt"):
    draw.text((px(x), px(y)), s, font=f, fill=fill, anchor=anchor)


def tracked(x, y, s, f, fill, spacing=1.6):
    """Letter-spaced small caps label."""
    cx = x
    for ch in s:
        draw.text((px(cx), px(y)), ch, font=f, fill=fill)
        cx += measure(ch, f) + spacing
    return cx - spacing - x


def measure(s, f):
    return draw.textbbox((0, 0), s, font=f)[2] / S


def rounded(box, r, fill=None, outline=None, width=1):
    draw.rounded_rectangle([px(box[0]), px(box[1]), px(box[2]), px(box[3])],
                           radius=px(r), fill=fill, outline=outline, width=px(width))


def gradient_text(x, y, s, f, top, bottom):
    """Paste vertical-gradient text onto the canvas."""
    mask = Image.new("L", (W * S, H * S), 0)
    ImageDraw.Draw(mask).text((px(x), px(y)), s, font=f, fill=255)
    bbox = mask.getbbox()
    if not bbox:
        return
    g = Image.new("RGBA", (W * S, H * S), (0, 0, 0, 0))
    gd = ImageDraw.Draw(g)
    h = bbox[3] - bbox[1]
    for i in range(h):
        t = i / max(1, h - 1)
        col = tuple(int(a + (b - a) * t) for a, b in zip(top, bottom))
        gd.line([0, bbox[1] + i, W * S, bbox[1] + i], fill=col + (255,))
    canvas.paste(g, (0, 0), mask)


def shadow(box, r, blur=18, alpha=120, dy=10):
    layer = Image.new("RGBA", (W * S, H * S), (0, 0, 0, 0))
    d = ImageDraw.Draw(layer)
    d.rounded_rectangle([px(box[0]), px(box[1] + dy), px(box[2]), px(box[3] + dy)],
                        radius=px(r), fill=(0, 0, 0, alpha))
    layer = layer.filter(ImageFilter.GaussianBlur(px(blur)))
    canvas.paste(layer, (0, 0), layer)


def sparkle(cx, cy, r, fill):
    """Four-point star."""
    draw.polygon([(px(cx), px(cy - r)), (px(cx + r * 0.22), px(cy - r * 0.22)),
                  (px(cx + r), px(cy)), (px(cx + r * 0.22), px(cy + r * 0.22)),
                  (px(cx), px(cy + r)), (px(cx - r * 0.22), px(cy + r * 0.22)),
                  (px(cx - r), px(cy)), (px(cx - r * 0.22), px(cy - r * 0.22))],
                 fill=fill)


# ------------------------------------------------------------------- wordmark
MARK_X, MARK_Y, MARK = 72, 52, 46
shadow([MARK_X, MARK_Y, MARK_X + MARK, MARK_Y + MARK], 13, blur=10, alpha=110, dy=4)
rounded([MARK_X, MARK_Y, MARK_X + MARK, MARK_Y + MARK], 13, fill=(14, 42, 30), outline=(52, 211, 153, 90), width=1)
# little grid glyph
for gx in (0, 1, 2):
    for gy in (0, 1, 2):
        if (gx, gy) == (2, 0):
            continue
        x0 = MARK_X + 10 + gx * 9
        y0 = MARK_Y + 12 + gy * 9
        draw.rectangle([px(x0), px(y0), px(x0 + 7), px(y0 + 7)],
                       fill=(52, 211, 153, 70) if (gx + gy) % 2 else (110, 231, 165, 150))
sparkle(MARK_X + 35, MARK_Y + 13, 7, MINT)

text(MARK_X + MARK + 14, MARK_Y + 6, "CleanSheet", font("bahnschrift.ttf", 27, "SemiBold"), INK)
tracked(MARK_X + MARK + 15, MARK_Y + 36, "EXCEL & CSV CLEANER", font("segoeuib.ttf", 9), (110, 231, 165, 200), 1.4)

# ------------------------------------------------------------------- headline
HY = 148
gradient_text(72, HY, "Messy Excel in.", HEAD, (242, 247, 244), (206, 224, 214))
gradient_text(72, HY + 86, "Clean data out.", HEAD, (167, 243, 208), (16, 185, 129))

# underline accent under the last words
line_y = HY + 86 + 92
draw.rectangle([px(72), px(line_y), px(72 + 138), px(line_y + 3)], fill=(52, 211, 153, 210))

# subline
text(72, 356, "The offline cleaner that fixes what's certain", SUB, MUTED)
text(72, 388, "and flags the rest. It never guesses.", SUB, MUTED)

# ------------------------------------------------------------------- chips
chips = ["Arabic · French · English", "Free · MIT"]
cx, cy, ch = 72, 448, 34
for label in chips:
    f = SMALL_B
    cw = measure(label, f) + 28
    rounded([cx, cy, cx + cw, cy + ch], 17, fill=(20, 35, 28, 220), outline=(52, 211, 153, 60), width=1)
    text(cx + 14, cy + 8, label, f, (196, 216, 204))
    cx += cw + 12

# ------------------------------------------------------------------- footer
fy = 540
rounded([72, fy, 72 + 226, fy + 38], 9, fill=(10, 28, 20), outline=(52, 211, 153, 70), width=1)
text(72 + 14, fy + 10, "pip install cleansheet", MONO, (110, 231, 165))
text(72 + 240, fy + 10, "github.com/aimenachraff-jpg/CleanSheet", MONO_S, (120, 140, 128))

# --------------------------------------------------------------------- card
CX0, CY0, CX1, CY1 = 732, 112, 1130, 516
shadow([CX0, CY0, CX1, CY1], 18, blur=26, alpha=150, dy=14)
rounded([CX0, CY0, CX1, CY1], 18, fill=CARD, outline=CARD_EDGE, width=1)
# top edge highlight
draw.line([px(CX0 + 18), px(CY0 + 1), px(CX1 - 18), px(CY0 + 1)], fill=(110, 231, 165, 70), width=1)

# window dots
for i, col in enumerate([(248, 113, 113, 180), (250, 204, 21, 180), (52, 211, 153, 180)]):
    draw.ellipse([px(CX0 + 18 + i * 16), px(CY0 + 18), px(CX0 + 26 + i * 16), px(CY0 + 26)], fill=col)

# tabs
tab_y = CY0 + 40
text(CX0 + 18, tab_y, "Clean", SMALL_B, INK)
draw.rectangle([px(CX0 + 18), px(tab_y + 26), px(CX0 + 18 + 40), px(tab_y + 28)], fill=GREEN)
review_x = CX0 + 18 + measure("Clean", SMALL_B) + 26
text(review_x, tab_y, "Review", SMALL, DIM)
dot_x = review_x + measure("Review", SMALL) + 9
draw.ellipse([px(dot_x), px(tab_y + 4), px(dot_x + 7), px(tab_y + 11)], fill=YELLOW)
text(dot_x + 10, tab_y + 1, "1", SMALL_B, YELLOW)

# table header
TY = CY0 + 92
tracked(CX0 + 18, TY, "BEFORE", TINY, DIM, 1.3)
tracked(CX0 + 202, TY, "AFTER", TINY, DIM, 1.3)
draw.line([px(CX0 + 18), px(TY + 22), px(CX1 - 18), px(TY + 22)], fill=LINE, width=1)

rows = [
    ("lina haddad", "Lina Haddad", False),
    ("1 450 DA", "1450", False),
    ("٠١٢٣", "0123", False),
    ("02/09/2026", "?", True),
]
row_h = 50
ry = TY + 30
for before, after, flagged in rows:
    if flagged:
        draw.rectangle([px(CX0 + 190), px(ry - 2), px(CX1 - 18), px(ry + row_h - 6)], fill=YELLOW_SOFT)
        draw.rectangle([px(CX0 + 190), px(ry - 2), px(CX0 + 192), px(ry + row_h - 6)], fill=YELLOW)
    text(CX0 + 18, ry + 12, before, ROW_AR if before == "٠١٢٣" else ROW_MONO, (150, 170, 158))
    # arrow
    text(CX0 + 178, ry + 12, "→", SMALL, (60, 82, 68))
    text(CX0 + 202, ry + 12, after, ROW_MONO if not flagged else SMALL_B,
         YELLOW if flagged else (214, 232, 222))
    if not flagged:
        draw.line([px(CX0 + 18), px(ry + row_h - 8), px(CX1 - 18), px(ry + row_h - 8)], fill=(255, 255, 255, 12), width=1)
    ry += row_h

# flagged note inside card
note_y = ry + 2
text(CX0 + 18, note_y, "ambiguous date — your call, not ours", font("segoeui.ttf", 13), (250, 204, 21, 215))

# status strip
SY = CY1 - 54
draw.line([px(CX0 + 18), px(SY), px(CX1 - 18), px(SY)], fill=LINE, width=1)
stats = [("3 fixed", GREEN), ("1 flagged", YELLOW), ("0 guessed", DIM)]
sx = CX0 + 18
for label, col in stats:
    draw.ellipse([px(sx), px(SY + 22), px(sx + 7), px(SY + 29)], fill=col)
    text(sx + 13, SY + 17, label, SMALL, (196, 216, 204))
    sx += measure(label, SMALL) + 34

# corner sparkle outside the card
sparkle(CX1 - 26, CY0 - 18, 9, (110, 231, 165, 220))
sparkle(CX1 - 8, CY0 + 2, 5, (110, 231, 165, 140))

# --------------------------------------------------------------------- save
out = canvas.resize((W * S // S, H * S // S), Image.LANCZOS)
path = os.path.join(OUT, "banner.png")
out.save(path, optimize=True)
print("saved", path, out.size)
