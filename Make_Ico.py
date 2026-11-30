#!/usr/bin/env python3
"""
Generates MTD_to_Excel.ico (multi-size) + MTD_to_Excel_preview.png

    pip install pillow
    python make_icon.py

Design: blue -> lilac rounded tile (the app's brand colours), a white "table"
card with an orange header band and light-blue cells, and a green "X" badge
(Excel) in the corner - i.e. MTD table -> Excel.
"""
from PIL import Image, ImageDraw, ImageFilter

S = 1024                      # master canvas (downscaled for every size)
BLUE, LILAC, ORANGE = (36, 132, 255), (169, 115, 249), (255, 133, 45)
CELL, WHITE, GREEN = (203, 222, 247), (255, 255, 255), (29, 111, 66)
SIZES = [16, 20, 24, 32, 40, 48, 64, 72, 96, 128, 256]


def gradient(size, c1, c2):
    """Diagonal gradient c1 (top-left) -> c2 (bottom-right)."""
    img = Image.new("RGB", (size, size))
    px = img.load()
    for y in range(size):
        for x in range(size):
            t = (x + y) / (2 * (size - 1))
            px[x, y] = tuple(int(c1[i] + (c2[i] - c1[i]) * t) for i in range(3))
    return img


def rounded_mask(size, box, radius):
    m = Image.new("L", (size, size), 0)
    ImageDraw.Draw(m).rounded_rectangle(box, radius=radius, fill=255)
    return m


def build_master():
    # --- background tile ---
    tile = gradient(S, BLUE, LILAC).convert("RGBA")
    bg = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    bg.paste(tile, (0, 0), rounded_mask(S, (0, 0, S - 1, S - 1), 210))

    # --- soft shadow under the card ---
    card = (150, 190, 830, 800)
    shadow = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    ImageDraw.Draw(shadow).rounded_rectangle(
        (card[0], card[1] + 26, card[2], card[3] + 26), radius=70, fill=(10, 30, 90, 120))
    bg = Image.alpha_composite(bg, shadow.filter(ImageFilter.GaussianBlur(26)))

    # --- white table card with orange header band ---
    d = ImageDraw.Draw(bg)
    d.rounded_rectangle(card, radius=70, fill=WHITE)
    hdr = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    ImageDraw.Draw(hdr).rounded_rectangle((card[0], card[1], card[2], card[1] + 170),
                                          radius=70, fill=ORANGE)
    ImageDraw.Draw(hdr).rectangle((card[0], card[1] + 100, card[2], card[1] + 170), fill=ORANGE)
    bg = Image.alpha_composite(bg, hdr)
    d = ImageDraw.Draw(bg)

    # --- 3 x 3 cells ---
    gx, gy, gap = 30, 28, 26
    x0, y0 = card[0] + gx, card[1] + 170 + gy
    cw = (card[2] - card[0] - 2 * gx - 2 * gap) // 3
    ch = (card[3] - y0 - gy - 2 * gap) // 3
    for r in range(3):
        for c in range(3):
            x, y = x0 + c * (cw + gap), y0 + r * (ch + gap)
            d.rounded_rectangle((x, y, x + cw, y + ch), radius=22, fill=CELL)

    # --- green "X" (Excel) badge, bottom-right ---
    b = (560, 560, 960, 960)
    sh = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    ImageDraw.Draw(sh).rounded_rectangle((b[0], b[1] + 20, b[2], b[3] + 20), radius=80,
                                         fill=(0, 40, 20, 140))
    bg = Image.alpha_composite(bg, sh.filter(ImageFilter.GaussianBlur(20)))
    d = ImageDraw.Draw(bg)
    d.rounded_rectangle(b, radius=80, fill=GREEN, outline=WHITE, width=16)
    p, w = 105, 62
    d.line((b[0] + p, b[1] + p, b[2] - p, b[3] - p), fill=WHITE, width=w)
    d.line((b[0] + p, b[3] - p, b[2] - p, b[1] + p), fill=WHITE, width=w)
    for (cx, cy) in ((b[0] + p, b[1] + p), (b[2] - p, b[3] - p),
                     (b[0] + p, b[3] - p), (b[2] - p, b[1] + p)):   # round the stroke ends
        d.ellipse((cx - w // 2, cy - w // 2, cx + w // 2, cy + w // 2), fill=WHITE)
    return bg


def main():
    master = build_master()
    # one crisp, individually downscaled image per size
    frames = [master.resize((s, s), Image.LANCZOS) for s in SIZES]
    frames[-1].save("MTD_to_Excel.ico", format="ICO",
                    sizes=[(s, s) for s in SIZES], append_images=frames[:-1])
    master.resize((256, 256), Image.LANCZOS).save("MTD_to_Excel_preview.png")
    print("Saved MTD_to_Excel.ico (" + ", ".join(f"{s}px" for s in SIZES) + ") and preview PNG")


if __name__ == "__main__":
    main()