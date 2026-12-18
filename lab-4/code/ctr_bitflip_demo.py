#!/usr/bin/env python3
from pathlib import Path
from ctr_mode import ctr_crypt

base = Path(__file__).resolve().parent.parent
artifacts = base / "artifacts"
key = bytes.fromhex((artifacts / "aes256.key").read_text().strip())
nonce = bytes.fromhex((artifacts / "iv.hex").read_text().strip())
plaintext = (base / "test.txt").read_bytes()
ciphertext = ctr_crypt(plaintext, key, nonce)

position = 17
tampered = bytearray(ciphertext)
tampered[position] ^= 0x01
modified = ctr_crypt(bytes(tampered), key, nonce)
changed = [i for i, (a, b) in enumerate(zip(plaintext, modified)) if a != b]

print(f"Ciphertext byte flipped at offset: {position}")
print(f"Changed plaintext positions: {changed}")
print(f"Changed plaintext byte count: {len(changed)}")
print(f"Original byte at {position}: 0x{plaintext[position]:02x}")
print(f"Modified byte at {position}: 0x{modified[position]:02x}")
print(f"Original text: {plaintext.decode()}")
print(f"Modified text: {modified.decode()}")
