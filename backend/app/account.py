"""The owner's account: sign in with a 4-digit PIN, change it, and the owner's settings.

Why the lockout: a 4-digit PIN has only 10,000 possibilities, so a script could try them all in
minutes. After 5 wrong PINs, sign-in is locked for 15 minutes, doubling each time (up to a day).
A correct PIN resets it. It's one lock for the one owner (proper per-user accounts come with
the cloud), so someone guessing can delay the owner, but never get in.

First PIN: from OWNER_PIN (or the older OWNER_PASSWORD) until the owner chooses one inside the
dashboard. From then on only the stored hash counts, and the environment value is ignored.
"""
from __future__ import annotations

import os
import re
from datetime import datetime, timedelta

from fastapi import APIRouter, Depends, Header, HTTPException
from pydantic import BaseModel, Field
from sqlalchemy.orm import Session

from . import security
from .models import Setting, now
from .sync import _aware, db

router = APIRouter(prefix="/v1/owner")

PIN = re.compile(r"^\d{4}$")
FREE_TRIES = 5
FIRST_LOCK = timedelta(minutes=15)
LONGEST_LOCK = timedelta(hours=24)


# ── settings: one JSON value per key ──

def get(s: Session, key: str, default=None):
    row = s.get(Setting, key)
    return row.value.get("v", default) if row else default


def put(s: Session, key: str, value) -> None:
    row = s.get(Setting, key)
    if row:
        row.value = {"v": value}
    else:
        s.add(Setting(key=key, value={"v": value}))


def session_version(s: Session) -> int:
    return int(get(s, "session_version", 0))


def owner(authorization: str = Header(default=""), s: Session = Depends(db)) -> None:
    """Every owner endpoint depends on this: a valid, current session token."""
    if not security.owner_session_ok(authorization.removeprefix("Bearer ").strip(), session_version(s)):
        raise HTTPException(401, "Please sign in.")


# ── sign in ──

class Login(BaseModel):
    pin: str | None = Field(default=None, max_length=200)
    password: str | None = Field(default=None, max_length=200)   # older clients and tools


def _pin_ok(s: Session, given: str) -> bool:
    stored = get(s, "pin_hash")
    if stored:
        return security.pin_matches(given, stored)
    # Before the owner chooses a PIN: the one from the environment (or the older password).
    return any(security.same_secret(given, os.environ.get(name, "")) for name in ("OWNER_PIN", "OWNER_PASSWORD"))


def _locked_for(s: Session) -> timedelta | None:
    until = get(s, "locked_until")
    if not until:
        return None
    left = _aware(datetime.fromisoformat(until)) - now()
    return left if left.total_seconds() > 0 else None


def _wait_text(left: timedelta) -> str:
    minutes = max(1, round(left.total_seconds() / 60))
    return f"{minutes} minute{'s' if minutes != 1 else ''}" if minutes < 90 else f"{round(minutes / 60)} hours"


@router.post("/login")
def login(body: Login, s: Session = Depends(db)):
    if left := _locked_for(s):
        raise HTTPException(429, f"Too many wrong PINs. Try again in {_wait_text(left)}.")
    given = body.pin if body.pin is not None else body.password or ""
    if not _pin_ok(s, given):
        failures = int(get(s, "login_failures", 0)) + 1
        put(s, "login_failures", failures)
        if failures >= FREE_TRIES:
            locks = int(get(s, "lockouts", 0)) + 1
            lock = min(FIRST_LOCK * 2 ** (locks - 1), LONGEST_LOCK)
            put(s, "lockouts", locks)
            put(s, "login_failures", 0)
            put(s, "locked_until", (now() + lock).isoformat())
            s.commit()
            raise HTTPException(429, f"Too many wrong PINs. Try again in {_wait_text(lock)}.")
        s.commit()
        left = FREE_TRIES - failures
        raise HTTPException(401, f"Wrong PIN. {left} tr{'ies' if left != 1 else 'y'} left.")
    for key, value in (("login_failures", 0), ("lockouts", 0), ("locked_until", None)):
        put(s, key, value)
    s.commit()
    return {"token": security.owner_session(session_version(s)), "must_set_pin": not get(s, "pin_hash")}


# ── change the PIN ──

class PinChange(BaseModel):
    current: str = Field(max_length=200)
    new: str = Field(max_length=4)


@router.post("/pin", dependencies=[Depends(owner)])
def change_pin(body: PinChange, s: Session = Depends(db)):
    if not _pin_ok(s, body.current):
        raise HTTPException(400, "Your current PIN isn't right.")
    if not PIN.match(body.new):
        raise HTTPException(400, "The new PIN must be 4 digits.")
    if len(set(body.new)) == 1 or body.new in "0123456789" or body.new in "9876543210":
        raise HTTPException(400, "Choose a PIN that's harder to guess than 1111 or 1234.")
    put(s, "pin_hash", security.hash_pin(body.new))
    version = session_version(s) + 1
    put(s, "session_version", version)   # every other browser is signed out
    s.commit()
    return {"token": security.owner_session(version)}


# ── settings ──

class SettingsChange(BaseModel):
    email: str | None = Field(default=None, max_length=300)
    email_alerts: bool | None = None
    email_reviews: bool | None = None
    daily_summary: bool | None = None
    daily_hour: int | None = Field(default=None, ge=0, le=23)


EMAIL = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def settings_view(s: Session) -> dict:
    from . import mailer
    return {"email": get(s, "email", ""), "email_alerts": bool(get(s, "email_alerts", True)),
            "email_reviews": bool(get(s, "email_reviews", False)), "mail_ready": mailer.configured(),
            "pin_set": bool(get(s, "pin_hash")), "daily_summary": bool(get(s, "daily_summary", False)),
            "daily_hour": int(get(s, "daily_hour", 19))}


@router.get("/settings", dependencies=[Depends(owner)])
def read_settings(s: Session = Depends(db)):
    return settings_view(s)


@router.patch("/settings", dependencies=[Depends(owner)])
def change_settings(body: SettingsChange, s: Session = Depends(db)):
    if body.email is not None:
        email = body.email.strip()
        if email and not EMAIL.match(email):
            raise HTTPException(400, "That doesn't look like an email address.")
        put(s, "email", email)
    for key in ("email_alerts", "email_reviews", "daily_summary", "daily_hour"):
        if getattr(body, key) is not None:
            put(s, key, getattr(body, key))
    s.commit()
    return settings_view(s)
