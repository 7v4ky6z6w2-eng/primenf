#!/usr/bin/env python3
"""Genere l'icone de l'application (assets/app.ico + assets/app.png).
Relancer apres modification des couleurs :  py outils/generer_icone.py"""
import os
from PIL import Image, ImageDraw

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(os.path.dirname(HERE), "assets")
S = 1024  # dessin en haute resolution puis reduction (bords lisses)


def draw():
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    # fond : carre arrondi bleu en degrade vertical
    grad = Image.new("RGBA", (S, S))
    gd = ImageDraw.Draw(grad)
    top, bot = (59, 130, 246), (29, 78, 216)
    for y in range(S):
        t = y / (S - 1)
        gd.line([(0, y), (S, y)], fill=tuple(int(a + (b - a) * t) for a, b in zip(top, bot)) + (255,))
    mask = Image.new("L", (S, S), 0)
    ImageDraw.Draw(mask).rounded_rectangle([40, 40, S - 40, S - 40], radius=220, fill=255)
    img.paste(grad, (0, 0), mask)
    d = ImageDraw.Draw(img)
    # document blanc avec coin plie
    x0, y0, x1, y1, fold = 270, 190, 754, 834, 150
    d.polygon([(x0, y0), (x1 - fold, y0), (x1, y0 + fold), (x1, y1), (x0, y1)], fill=(255, 255, 255, 255))
    d.polygon([(x1 - fold, y0), (x1 - fold, y0 + fold), (x1, y0 + fold)], fill=(191, 219, 254, 255))
    # lignes du bon
    for i, w in enumerate((330, 380, 300, 360)):
        yy = 330 + i * 80
        d.rounded_rectangle([x0 + 70, yy, x0 + 70 + w, yy + 34], radius=17, fill=(203, 213, 225, 255))
    # pastille verte avec coche
    cx, cy, r = 700, 760, 190
    d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=(22, 163, 74, 255), outline=(255, 255, 255, 255), width=36)
    d.line([(cx - 95, cy + 5), (cx - 25, cy + 75), (cx + 100, cy - 70)], fill=(255, 255, 255, 255),
           width=56, joint="curve")
    return img


if __name__ == "__main__":
    os.makedirs(OUT, exist_ok=True)
    big = draw()
    big.resize((256, 256), Image.LANCZOS).save(os.path.join(OUT, "app.png"))
    big.resize((256, 256), Image.LANCZOS).save(
        os.path.join(OUT, "app.ico"), sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
    print("Icone ecrite dans", OUT)


def chevrons():
    """Petites fleches des listes deroulantes / compteurs (theme)."""
    for name, pts in (("chevron-down", [(4, 8), (12, 16), (20, 8)]),
                      ("chevron-up", [(4, 16), (12, 8), (20, 16)])):
        im = Image.new("RGBA", (96, 96), (0, 0, 0, 0))
        ImageDraw.Draw(im).line([(x * 4, y * 4) for x, y in pts], fill=(71, 85, 105, 255),
                                width=10, joint="curve")
        im.resize((24, 24), Image.LANCZOS).save(os.path.join(OUT, name + ".png"))


if __name__ == "__main__":
    chevrons()
