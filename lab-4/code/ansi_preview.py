#!/usr/bin/env python3
import sys
from PIL import Image

path = sys.argv[1]
width = int(sys.argv[2]) if len(sys.argv) > 2 else 72
height = int(sys.argv[3]) if len(sys.argv) > 3 else 28
image = Image.open(path).convert("RGB")
image.thumbnail((width, height * 2))
canvas = Image.new("RGB", (width, height * 2), "white")
canvas.paste(image, ((width - image.width) // 2, (height * 2 - image.height) // 2))
for y in range(0, height * 2, 2):
    parts = []
    for x in range(width):
        top = canvas.getpixel((x, y))
        bottom = canvas.getpixel((x, min(y + 1, height * 2 - 1)))
        parts.append(f"\x1b[38;2;{top[0]};{top[1]};{top[2]}m\x1b[48;2;{bottom[0]};{bottom[1]};{bottom[2]}m▀")
    print("".join(parts) + "\x1b[0m")
