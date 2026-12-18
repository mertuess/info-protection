#!/usr/bin/env python3
import hashlib
from pathlib import Path

base = Path(__file__).resolve().parent.parent
original = (base / "artifacts" / "document.txt").read_bytes()
changed = bytearray(original)
offset = 0
changed[offset] ^= 0x01
changed = bytes(changed)
(base / "artifacts" / "hash_original.txt").write_bytes(original)
(base / "artifacts" / "hash_changed.txt").write_bytes(changed)

for name, constructor in (("SHA-256", hashlib.sha256), ("SHA3-256", hashlib.sha3_256)):
    before = constructor(original).hexdigest()
    after = constructor(changed).hexdigest()
    distance = sum((a ^ b).bit_count() for a, b in zip(bytes.fromhex(before), bytes.fromhex(after)))
    print(f"{name} original: {before}")
    print(f"{name} changed:  {after}")
    print(f"{name} changed bits: {distance}/256 ({distance / 256 * 100:.1f}%)")

print(f"Changed byte offset: {offset}")
print(f"Original byte: 0x{original[offset]:02x}, changed byte: 0x{changed[offset]:02x}")
