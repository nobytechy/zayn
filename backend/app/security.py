"""Tokens and passwords.

- Device tokens: 32 random bytes, shown to the PC once at pairing; only a SHA-256 is stored, so a
  leaked database can't be used to impersonate a PC.
- Owner sign-in: a 4-digit PIN, stored only as a scrypt hash (see account.py). The owner gets a
  signed session token that expires in 12 hours and carries a version: changing the PIN bumps
  the version, which signs out every other browser at once.
- The journal check: HMAC-SHA256(key, previous signature + "\\n" + line), exactly as the add-in
  signs it (Evidence/JournalStore.cs).
"""
from __future__ import annotations

import base64
import hashlib
import hmac
import os
import secrets
import time
from pathlib import Path

GENESIS = "ZAYN-JOURNAL-GENESIS-v1"
SESSION_SECONDS = 12 * 3600


def new_token() -> str:
    return secrets.token_urlsafe(32)


def token_hash(token: str) -> str:
    return hashlib.sha256(token.encode()).hexdigest()


def pairing_code() -> str:
    # No 0/O/1/I: read aloud or typed from a phone without mistakes.
    alphabet = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"
    return "".join(secrets.choice(alphabet) for _ in range(8))


def sign(key: bytes, previous: str, line: str) -> str:
    return hmac.new(key, (previous + "\n" + line).encode("utf-8"), hashlib.sha256).hexdigest()


def journal_key(b64: str) -> bytes:
    key = base64.b64decode(b64, validate=True)
    if len(key) < 16:
        raise ValueError("journal key too short")
    return key


def secret_key() -> bytes:
    """Signs owner sessions. From ZAYN_SECRET_KEY, or (development) a file next to the database.

    In the cloud the file would be lost at every restart (Render's disk isn't kept), signing the
    owner out each time, so there the key must come from the environment: we refuse to guess."""
    value = os.environ.get("ZAYN_SECRET_KEY")
    if value:
        if len(value) < 32:
            raise RuntimeError("ZAYN_SECRET_KEY is too short: use at least 32 random characters.")
        return value.encode()
    from .db import is_cloud
    if is_cloud():
        raise RuntimeError("ZAYN_SECRET_KEY must be set when using a cloud database.")
    path = Path(os.environ.get("ZAYN_SECRET_FILE", ".zayn_secret"))
    if not path.exists():
        path.write_text(secrets.token_hex(32))
    return path.read_text().strip().encode()


def hash_pin(pin: str) -> str:
    """scrypt: slow on purpose, so a stolen database can't be turned back into PINs quickly."""
    salt = secrets.token_bytes(16)
    digest = hashlib.scrypt(pin.encode(), salt=salt, n=2**14, r=8, p=1, dklen=32)
    return f"scrypt${salt.hex()}${digest.hex()}"


def pin_matches(pin: str, stored: str) -> bool:
    try:
        kind, salt, digest = stored.split("$")
        if kind != "scrypt":
            return False
        given = hashlib.scrypt(pin.encode(), salt=bytes.fromhex(salt), n=2**14, r=8, p=1, dklen=32)
    except ValueError:
        return False
    return hmac.compare_digest(given.hex(), digest)


def same_secret(given: str, expected: str) -> bool:
    return bool(expected) and hmac.compare_digest(given.encode(), expected.encode())


def owner_session(version: int = 0, now: float | None = None) -> str:
    expires = int((now or time.time()) + SESSION_SECONDS)
    body = f"owner.{expires}.{version}"
    mac = hmac.new(secret_key(), body.encode(), hashlib.sha256).hexdigest()
    return base64.urlsafe_b64encode(f"{body}.{mac}".encode()).decode()


def owner_session_ok(token: str, version: int = 0, now: float | None = None) -> bool:
    try:
        body, _, mac = base64.urlsafe_b64decode(token.encode()).decode().rpartition(".")
        who, expires, issued_version = body.split(".")
        good = hmac.new(secret_key(), body.encode(), hashlib.sha256).hexdigest()
        return (who == "owner" and hmac.compare_digest(mac, good) and int(expires) > (now or time.time())
                and int(issued_version) == version)
    except Exception:
        return False
