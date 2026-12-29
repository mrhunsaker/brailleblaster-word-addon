#!/usr/bin/env python3
"""Generate BrailleBlaster Word Ribbon BMP icons (black line art on pink)."""
from __future__ import annotations

import argparse
from pathlib import Path

from PIL import Image, ImageDraw

PINK = (244, 167, 200)
BLACK = (0, 0, 0)
SIZE = 96

# Six-dot Braille cell: dot numbering 1-2-3 left, 4-5-6 right.
DOTS = {
    1: (13, 16), 2: (13, 31), 3: (13, 46),
    4: (27, 16), 5: (27, 31), 6: (27, 46),
}


def base_icon() -> tuple[Image.Image, ImageDraw.ImageDraw]:
    # Use a fully opaque RGB canvas, not transparency or a palette color.
    # Word's Ribbon image host must receive the same pink field in every BMP.
    image = Image.new("RGB", (SIZE, SIZE), color=PINK)
    draw = ImageDraw.Draw(image)
    draw.rectangle((0, 0, SIZE - 1, SIZE - 1), fill=PINK)
    # Rounded outer tile keeps the pink field visually consistent in Word.
    draw.rounded_rectangle((2, 2, 93, 93), radius=13, fill=PINK, outline=BLACK, width=4)
    for x, y in DOTS.values():
        draw.ellipse((x - 4, y - 4, x + 4, y + 4), fill=BLACK)
    return image, draw


def page(draw: ImageDraw.ImageDraw, x: int = 43, y: int = 13, w: int = 39, h: int = 62) -> None:
    draw.rounded_rectangle((x, y, x + w, y + h), radius=3, outline=BLACK, width=4)
    draw.line((x + 8, y + 15, x + w - 8, y + 15), fill=BLACK, width=3)


def icon(name: str) -> Image.Image:
    image, d = base_icon()
    if name == "bbBreak":
        page(d)
        d.line((43, 48, 55, 48), fill=BLACK, width=4)
        d.line((61, 48, 82, 48), fill=BLACK, width=4)
        d.line((54, 43, 60, 53), fill=BLACK, width=4)
        d.line((60, 43, 54, 53), fill=BLACK, width=4)
    elif name == "bbPrint":
        page(d)
        d.line((51, 42, 75, 42), fill=BLACK, width=3)
        d.line((51, 51, 75, 51), fill=BLACK, width=3)
        d.line((51, 60, 75, 60), fill=BLACK, width=3)
        d.text((53, 64), "#", fill=BLACK, stroke_width=1)
    elif name == "bbReference":
        page(d)
        d.text((51, 39), "R", fill=BLACK, stroke_width=2)
        d.line((51, 63, 74, 63), fill=BLACK, width=3)
    elif name == "bbTables":
        d.rectangle((44, 17, 82, 73), outline=BLACK, width=4)
        d.line((44, 35, 82, 35), fill=BLACK, width=3)
        d.line((44, 54, 82, 54), fill=BLACK, width=3)
        d.line((63, 17, 63, 73), fill=BLACK, width=3)
    elif name == "bbPreflight":
        page(d)
        d.line((49, 50, 59, 61, 78, 38), fill=BLACK, width=6)
    else:
        raise ValueError(f"Unknown Ribbon icon: {name}")
    # Pillow's text/shape rasterization can leave blended edge colors.
    # Quantize every pixel so the exported artwork is strictly black on the
    # exact pink canvas expected by Word's Ribbon image host.
    pixels = image.load()
    for y in range(SIZE):
        for x in range(SIZE):
            if pixels[x, y] != PINK:
                pixels[x, y] = BLACK
    return image


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", type=Path, default=Path("dist/BrailleBlasterRibbonIcons"))
    args = parser.parse_args()
    args.output.mkdir(parents=True, exist_ok=True)
    for name in ("bbBreak", "bbPrint", "bbReference", "bbTables", "bbPreflight"):
        icon(name).save(args.output / f"{name}.bmp", format="BMP")


if __name__ == "__main__":
    main()
