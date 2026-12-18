#!/usr/bin/env python3
"""Учебная реализация режима AES-CTR поверх блочного шифра AES-ECB."""

import argparse
from pathlib import Path
from cryptography.hazmat.primitives.ciphers import Cipher, algorithms, modes

BLOCK_SIZE = 16


def xor_bytes(left: bytes, right: bytes) -> bytes:
    """Побайтово складывает две последовательности по модулю XOR."""
    return bytes(a ^ b for a, b in zip(left, right))


def ctr_crypt(data: bytes, key: bytes, nonce: bytes) -> bytes:
    """Шифрует или расшифровывает данные, используя 128-битный счётчик."""
    if len(nonce) != BLOCK_SIZE:
        raise ValueError("CTR nonce must be exactly 16 bytes")

    # В CTR AES применяется только к блокам счётчика: получается гамма.
    encryptor = Cipher(algorithms.AES(key), modes.ECB()).encryptor()
    output = bytearray(len(data))
    counter = int.from_bytes(nonce, "big")
    mask = (1 << (BLOCK_SIZE * 8)) - 1

    for offset in range(0, len(data), BLOCK_SIZE):
        counter_block = counter.to_bytes(BLOCK_SIZE, "big")
        keystream = encryptor.update(counter_block)
        chunk = data[offset:offset + BLOCK_SIZE]

        # XOR гаммы с данными выполняет и шифрование, и расшифрование.
        output[offset:offset + len(chunk)] = xor_bytes(chunk, keystream[:len(chunk)])
        counter = (counter + 1) & mask

    encryptor.finalize()
    return bytes(output)


def main() -> None:
    """Разбирает аргументы командной строки и обрабатывает указанный файл."""
    parser = argparse.ArgumentParser(description="AES-CTR implementation on top of AES-ECB")
    parser.add_argument("mode", choices=("encrypt", "decrypt"))
    parser.add_argument("--key-file", required=True)
    parser.add_argument("--iv-file", required=True)
    parser.add_argument("--input", required=True)
    parser.add_argument("--output", required=True)
    args = parser.parse_args()

    key = bytes.fromhex(Path(args.key_file).read_text().strip())
    nonce = bytes.fromhex(Path(args.iv_file).read_text().strip())
    data = Path(args.input).read_bytes()
    result = ctr_crypt(data, key, nonce)
    Path(args.output).write_bytes(result)
    print(f"{args.mode}: {len(data)} bytes -> {len(result)} bytes ({args.output})")


if __name__ == "__main__":
    main()
