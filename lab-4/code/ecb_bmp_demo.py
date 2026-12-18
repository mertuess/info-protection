#!/usr/bin/env python3
from pathlib import Path
from PIL import Image, ImageDraw
import struct
import subprocess

base = Path(__file__).resolve().parent.parent
artifacts = base / "artifacts"
images = base / "images"
source = base / "test.bmp"

data = source.read_bytes()
if data[:2] != b"BM":
    raise SystemExit("Not a BMP file")
header_size = struct.unpack_from("<I", data, 10)[0]
width, height = struct.unpack_from("<ii", data, 18)
bpp = struct.unpack_from("<H", data, 28)[0]
header = data[:header_size]
pixels = data[header_size:]
if len(pixels) % 16:
    raise SystemExit("Pixel payload is not a multiple of 16 bytes")

(artifacts / "bmp_pixels.bin").write_bytes(pixels)
key = (artifacts / "aes128.key").read_text().strip()
subprocess.run([
    "openssl", "enc", "-aes-128-ecb", "-K", key, "-nopad",
    "-in", str(artifacts / "bmp_pixels.bin"),
    "-out", str(artifacts / "bmp_pixels.ecb")
], check=True)
encrypted_pixels = (artifacts / "bmp_pixels.ecb").read_bytes()
out = artifacts / "test_ecb.bmp"
out.write_bytes(header + encrypted_pixels)

original = Image.open(source).convert("RGB")
encrypted = Image.open(out).convert("RGB")
assert original.size == encrypted.size

canvas = Image.new("RGB", (820, 430), "white")
canvas.paste(original.resize((380, 380)), (15, 35))
canvas.paste(encrypted.resize((380, 380)), (425, 35))
draw = ImageDraw.Draw(canvas)
draw.text((20, 8), "Original BMP", fill="black")
draw.text((430, 8), "AES-128-ECB pixels", fill="black")
images.mkdir(exist_ok=True)
canvas.save(images / "ecb_compare.png")

print(f"Width x height: {width} x {height}, bpp: {bpp}")
print(f"Header bytes preserved: {header_size}")
print(f"Pixel bytes encrypted: {len(pixels)}")
print(f"Encrypted BMP size: {out.stat().st_size} bytes")
print(f"Encrypted image dimensions: {encrypted.size[0]} x {encrypted.size[1]}")
print(f"Visual comparison: {images / 'ecb_compare.png'}")
