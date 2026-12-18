#!/usr/bin/env python3
from pathlib import Path
import subprocess

base = Path(__file__).resolve().parent.parent
artifacts = base / "artifacts"
key = (artifacts / "aes128.key").read_text().strip()
iv = (artifacts / "iv.hex").read_text().strip()

prefix = b"CONFIDENTIAL: operation approved. "
p1 = prefix + b"Pay Alice 1000 USD".ljust(24, b".")
p2 = prefix + b"Pay Mallory 900 USD".ljust(24, b".")
assert len(p1) == len(p2)
(artifacts / "reuse_a.txt").write_bytes(p1)
(artifacts / "reuse_b.txt").write_bytes(p2)

def encrypt(src: Path, dst: Path) -> None:
    subprocess.run([
        "openssl", "enc", "-aes-128-cbc", "-K", key, "-iv", iv,
        "-in", str(src), "-out", str(dst)
    ], check=True)

encrypt(artifacts / "reuse_a.txt", artifacts / "reuse_a.enc")
encrypt(artifacts / "reuse_b.txt", artifacts / "reuse_b.enc")

c1 = (artifacts / "reuse_a.enc").read_bytes()
c2 = (artifacts / "reuse_b.enc").read_bytes()
same_prefix = 32
print(f"Common plaintext prefix: {len(prefix)} bytes")
print(f"P1 prefix: {p1[:same_prefix].hex()}")
print(f"P2 prefix: {p2[:same_prefix].hex()}")
print(f"C1 prefix: {c1[:same_prefix].hex()}")
print(f"C2 prefix: {c2[:same_prefix].hex()}")
print(f"First {same_prefix} ciphertext bytes equal: {c1[:same_prefix] == c2[:same_prefix]}")
first_diff = next(i for i in range(0, min(len(c1), len(c2)), 16) if c1[i:i+16] != c2[i:i+16])
print(f"First differing ciphertext block: {first_diff // 16 + 1}")
print(f"Ciphertext sizes: {len(c1)} and {len(c2)} bytes")
