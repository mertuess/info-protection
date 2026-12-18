#!/usr/bin/env python3
"""DH с аутентификацией публичных значений подписью RSA-PSS."""
import hashlib
import os
from pathlib import Path
from cryptography.exceptions import InvalidSignature
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import padding, rsa
from dh_demo import derive_key, load_group, new_private, public_value, shared_secret

BASE = Path(__file__).resolve().parent.parent
KEYS = BASE / "keys"
PSS = padding.PSS(mgf=padding.MGF1(hashes.SHA256()), salt_length=padding.PSS.MAX_LENGTH)
SHA256 = hashes.SHA256()


def save_keypair(name: str):
    private = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    private_path = KEYS / f"{name}_private.pem"
    public_path = KEYS / f"{name}_public.pem"
    private_path.write_bytes(private.private_bytes(
        serialization.Encoding.PEM,
        serialization.PrivateFormat.PKCS8,
        serialization.NoEncryption(),
    ))
    public_path.write_bytes(private.public_key().public_bytes(
        serialization.Encoding.PEM,
        serialization.PublicFormat.SubjectPublicKeyInfo,
    ))
    os.chmod(private_path, 0o600)
    return private, private.public_key()


def payload(sender: str, receiver: str, share: int, size: int) -> bytes:
    return b"Lab5-DH-Auth-v1|" + sender.encode() + b"->" + receiver.encode() + b"|" + share.to_bytes(size, "big")


def sign(private, data: bytes) -> bytes:
    return private.sign(data, PSS, SHA256)


def verify(public, signature: bytes, data: bytes) -> bool:
    try:
        public.verify(signature, data, PSS, SHA256)
        return True
    except InvalidSignature:
        return False


def fingerprint(public) -> str:
    der = public.public_bytes(serialization.Encoding.DER, serialization.PublicFormat.SubjectPublicKeyInfo)
    return hashlib.sha256(der).hexdigest()


def main() -> None:
    p, g = load_group()
    size = (p.bit_length() + 7) // 8
    alice_private, alice_public = save_keypair("alice")
    bob_private, bob_public = save_keypair("bob")
    mallory_private, mallory_public = save_keypair("mallory")

    alice_dh_private = new_private(p)
    bob_dh_private = new_private(p)
    alice_share = public_value(g, alice_dh_private, p)
    bob_share = public_value(g, bob_dh_private, p)
    alice_signature = sign(alice_private, payload("Alice", "Bob", alice_share, size))
    bob_signature = sign(bob_private, payload("Bob", "Alice", bob_share, size))

    alice_ok = verify(bob_public, bob_signature, payload("Bob", "Alice", bob_share, size))
    bob_ok = verify(alice_public, alice_signature, payload("Alice", "Bob", alice_share, size))
    alice_secret = shared_secret(bob_share, alice_dh_private, p)
    bob_secret = shared_secret(alice_share, bob_dh_private, p)

    print(f"Alice RSA fingerprint: {fingerprint(alice_public)}")
    print(f"Bob RSA fingerprint:   {fingerprint(bob_public)}")
    print(f"Alice verified Bob signature: {alice_ok}")
    print(f"Bob verified Alice signature: {bob_ok}")
    print(f"Legitimate DH secrets match: {alice_secret == bob_secret}")
    print(f"Legitimate session key: {derive_key(alice_secret, p).hex()}")

    fake_for_alice = public_value(g, new_private(p), p)
    fake_for_bob = public_value(g, new_private(p), p)
    fake_sig_to_alice = sign(mallory_private, payload("Bob", "Alice", fake_for_alice, size))
    fake_sig_to_bob = sign(mallory_private, payload("Alice", "Bob", fake_for_bob, size))

    alice_accepts_fake = verify(bob_public, fake_sig_to_alice, payload("Bob", "Alice", fake_for_alice, size))
    bob_accepts_fake = verify(alice_public, fake_sig_to_bob, payload("Alice", "Bob", fake_for_bob, size))
    print(f"Mallory RSA fingerprint: {fingerprint(mallory_public)}")
    print(f"Alice accepted MitM key: {alice_accepts_fake}")
    print(f"Bob accepted MitM key:   {bob_accepts_fake}")
    print(f"Authenticated handshake under MitM: {'ABORTED' if not (alice_accepts_fake or bob_accepts_fake) else 'COMPROMISED'}")


if __name__ == "__main__":
    main()
