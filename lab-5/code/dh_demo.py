#!/usr/bin/env python3
"""Классический Диффи-Хеллман на стандартной группе FFDHE-2048."""
import hashlib
import secrets
import warnings
from pathlib import Path
from cryptography.hazmat.primitives import serialization
from cryptography.utils import CryptographyDeprecationWarning

warnings.filterwarnings("ignore", category=CryptographyDeprecationWarning)

BASE = Path(__file__).resolve().parent.parent
PARAM_FILE = BASE / "keys" / "dh_params.pem"


def load_group() -> tuple[int, int]:
    params = serialization.load_pem_parameters(PARAM_FILE.read_bytes())
    numbers = params.parameter_numbers()
    return numbers.p, numbers.g


def new_private(p: int) -> int:
    return secrets.randbelow(p - 3) + 2


def public_value(g: int, private: int, p: int) -> int:
    return pow(g, private, p)


def shared_secret(peer_public: int, private: int, p: int) -> int:
    return pow(peer_public, private, p)


def fingerprint(value: int, p: int) -> str:
    raw = value.to_bytes((p.bit_length() + 7) // 8, "big")
    return hashlib.sha256(raw).hexdigest()


def derive_key(secret: int, p: int) -> bytes:
    raw = secret.to_bytes((p.bit_length() + 7) // 8, "big")
    return hashlib.sha256(raw).digest()


def main() -> None:
    p, g = load_group()
    alice_private = new_private(p)
    bob_private = new_private(p)
    alice_public = public_value(g, alice_private, p)
    bob_public = public_value(g, bob_private, p)
    alice_secret = shared_secret(bob_public, alice_private, p)
    bob_secret = shared_secret(alice_public, bob_private, p)

    alice_key = derive_key(alice_secret, p)
    bob_key = derive_key(bob_secret, p)
    print(f"DH group: FFDHE-2048 ({p.bit_length()} bits), g={g}")
    print(f"Alice public fingerprint: {fingerprint(alice_public, p)}")
    print(f"Bob public fingerprint:   {fingerprint(bob_public, p)}")
    print(f"Alice shared fingerprint: {fingerprint(alice_secret, p)}")
    print(f"Bob shared fingerprint:   {fingerprint(bob_secret, p)}")
    print(f"Shared secrets match: {alice_secret == bob_secret}")
    print(f"Derived session key: {alice_key.hex()}")
    if alice_key != bob_key:
        raise SystemExit("DH shared keys differ")


if __name__ == "__main__":
    main()
