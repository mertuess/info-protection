#!/usr/bin/env python3
"""Имитация MitM: Mallory создаёт отдельный DH-сеанс с каждой стороной."""
import os
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from dh_demo import (
    derive_key,
    fingerprint,
    load_group,
    new_private,
    public_value,
    shared_secret,
)


def encrypt_message(key: bytes, message: bytes):
    nonce = os.urandom(12)
    return nonce, AESGCM(key).encrypt(nonce, message, b"lab5-dh")


def decrypt_message(key: bytes, nonce: bytes, ciphertext: bytes) -> bytes:
    return AESGCM(key).decrypt(nonce, ciphertext, b"lab5-dh")


def main() -> None:
    p, g = load_group()
    alice_private = new_private(p)
    bob_private = new_private(p)
    mallory_to_alice = new_private(p)
    mallory_to_bob = new_private(p)

    alice_public = public_value(g, alice_private, p)
    bob_public = public_value(g, bob_private, p)
    fake_for_alice = public_value(g, mallory_to_alice, p)
    fake_for_bob = public_value(g, mallory_to_bob, p)

    # Alice and Bob вычисляют разные секреты, каждый — со своей «копией» Mallory.
    alice_secret = shared_secret(fake_for_alice, alice_private, p)
    bob_secret = shared_secret(fake_for_bob, bob_private, p)
    mallory_with_alice = shared_secret(alice_public, mallory_to_alice, p)
    mallory_with_bob = shared_secret(bob_public, mallory_to_bob, p)

    alice_key = derive_key(alice_secret, p)
    bob_key = derive_key(bob_secret, p)
    mallory_alice_key = derive_key(mallory_with_alice, p)
    mallory_bob_key = derive_key(mallory_with_bob, p)

    print(f"Alice shared fingerprint with Bob: {fingerprint(alice_secret, p)}")
    print(f"Bob shared fingerprint with Alice: {fingerprint(bob_secret, p)}")
    print(f"Alice and Bob have same key: {alice_key == bob_key}")
    print(f"Mallory knows Alice-side key: {mallory_alice_key == alice_key}")
    print(f"Mallory knows Bob-side key:   {mallory_bob_key == bob_key}")

    message = b"Transfer 1000 USD to Bob"
    nonce, ciphertext = encrypt_message(alice_key, message)
    recovered = decrypt_message(mallory_alice_key, nonce, ciphertext)
    relay_nonce, relay_ciphertext = encrypt_message(mallory_bob_key, recovered)
    delivered = decrypt_message(bob_key, relay_nonce, relay_ciphertext)
    print(f"Mallory recovered: {recovered.decode()}")
    print(f"Bob received:      {delivered.decode()}")
    print(f"MitM relay succeeded: {delivered == message}")


if __name__ == "__main__":
    main()
