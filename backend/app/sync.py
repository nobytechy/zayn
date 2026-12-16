"""PCs → cloud: pairing, and receiving journal entries.

The server re-checks every entry exactly as the PC signed it, then keeps it. That makes the
server the anchor the PC can't be: once an entry is here, changing, deleting or rewriting it
on the PC shows up as a rewrite, a gap or a restarted chain, each raised as an alert.

Sync is idempotent: a PC can resend (after a dropped connection) and nothing doubles.
"""
from __future__ import annotations

import json
import logging
import re
import uuid
from datetime import datetime, timedelta, timezone

from fastapi import APIRouter, BackgroundTasks, Depends, Header, HTTPException, Request
from pydantic import BaseModel, Field
from sqlalchemy import select
from sqlalchemy.orm import Session

from . import security
from .models import Device, Event, JournalEntry, PairingCode, WorkSession, now

log = logging.getLogger("zayn.sync")
router = APIRouter()
MAX_BATCH = 1000


def db(request: Request):
    yield from request.app.state.db.session()


# ───────────────────────────── pairing ─────────────────────────────

class PairRequest(BaseModel):
    code: str = Field(min_length=6, max_length=16)
    machine: str = Field(max_length=100)
    user: str = Field(max_length=100)
    version: str = Field(max_length=30)
    journal_key: str = Field(max_length=100)


class PairAnswer(BaseModel):
    device_id: str
    token: str


@router.post("/v1/pair", response_model=PairAnswer)
def pair(body: PairRequest, s: Session = Depends(db)) -> PairAnswer:
    code = s.get(PairingCode, body.code.strip().upper())
    if code is None or code.used_by is not None or _aware(code.expires_at) < now():
        raise HTTPException(403, "That pairing code isn't valid. Ask the owner for a new one.")
    try:
        security.journal_key(body.journal_key)
    except Exception:
        raise HTTPException(400, "bad journal key")
    token = security.new_token()
    device = Device(id="pc_" + uuid.uuid4().hex[:16], token_hash=security.token_hash(token), journal_key=body.journal_key,
                    name=body.machine, branch=code.branch, machine=body.machine, user=body.user, version=body.version)
    code.used_by = device.id
    s.add(device)
    s.commit()
    log.info("device paired: %s", device.id)
    return PairAnswer(device_id=device.id, token=token)


def device_of(authorization: str = Header(default=""), s: Session = Depends(db)) -> Device:
    token = authorization.removeprefix("Bearer ").strip()
    device = s.scalar(select(Device).where(Device.token_hash == security.token_hash(token))) if token else None
    if device is None or not device.active:
        raise HTTPException(401, "This PC isn't connected to the dashboard.")
    return device


# ───────────────────────────── receiving the journal ─────────────────────────────

class Line(BaseModel):
    seq: int = Field(ge=1)
    line: str = Field(max_length=200_000)
    hash: str = Field(min_length=64, max_length=64)


class Health(BaseModel):
    ok: bool = True
    last_error: str = Field(default="", max_length=300)
    updated_to: str = Field(default="", max_length=30)   # a staged update waiting for Excel to close


class SyncRequest(BaseModel):
    epoch: str = Field(max_length=64)       # signature of the chain's first entry
    version: str = Field(default="", max_length=30)
    machine: str = Field(default="", max_length=100)
    user: str = Field(default="", max_length=100)
    health: Health | None = None
    entries: list[Line] = Field(default_factory=list, max_length=MAX_BATCH)


class SyncAnswer(BaseModel):
    accepted_through: int
    expected_seq: int
    problem: str | None = None
    latest_version: str | None = None   # the newest build on the server, so the PC can update itself


@router.post("/v1/sync", response_model=SyncAnswer)
def sync(body: SyncRequest, request: Request, background: BackgroundTasks, device: Device = Depends(device_of),
         s: Session = Depends(db)) -> SyncAnswer:
    device.last_seen = now()                    # every sync is also a heartbeat
    device.version = body.version or device.version
    device.user = body.user or device.user
    if body.health is not None:
        device.health = {"ok": body.health.ok, "last_error": body.health.last_error,
                         "at": now().isoformat()}
        device.updated_to = body.health.updated_to or device.updated_to
    key = security.journal_key(device.journal_key)
    problem: str | None = None

    if body.epoch and device.epoch and body.epoch != device.epoch:
        # The PC's journal started again from 1: its earlier records were damaged or deleted.
        _event(s, device, "Alert", "journal", f"Zayn's records on {_pc(device)} were restarted",
               "The earlier records on that PC were damaged or deleted. Everything already received here is kept.")
        device.epoch, device.head_seq, device.head_hash = body.epoch, 0, ""

    for entry in sorted(body.entries, key=lambda e: e.seq):
        if entry.seq <= device.head_seq:
            kept = s.scalar(select(JournalEntry).where(JournalEntry.device_id == device.id,
                                                       JournalEntry.epoch == device.epoch, JournalEntry.seq == entry.seq))
            if kept is not None and kept.hash != entry.hash:
                problem = f"entry {entry.seq} was changed after it was sent"
                _event(s, device, "Alert", "journal", f"A record on {_pc(device)} was changed after it was sent", problem)
                break
            continue                            # already have it: resent after a dropped connection
        if entry.seq != device.head_seq + 1:
            problem = f"expected entry {device.head_seq + 1}, got {entry.seq}"
            break
        previous = device.head_hash if device.head_seq else security.GENESIS
        if security.sign(key, previous, entry.line) != entry.hash:
            problem = f"entry {entry.seq} doesn't match its signature"
            _event(s, device, "Alert", "journal", f"A record from {_pc(device)} failed its signature check", problem)
            break
        try:
            fields = json.loads(entry.line)
        except ValueError:
            problem = f"entry {entry.seq} isn't readable"
            break
        if device.head_seq == 0:
            device.epoch = body.epoch or entry.hash
        s.add(JournalEntry(device_id=device.id, epoch=device.epoch, seq=entry.seq, at=parse_time(fields.get("at")),
                           type=str(fields.get("type", ""))[:40], session=fields.get("session"), line=entry.line, hash=entry.hash))
        _apply(s, device, fields)
        device.head_seq, device.head_hash = entry.seq, entry.hash

    from . import mailer
    if mailer.queue_for_events(s, s.info.pop("new_events", [])):
        background.add_task(mailer.deliver_pending, request.app.state.db)   # after the PC has its answer
    s.commit()
    if problem:
        log.warning("sync from %s stopped: %s", device.id, problem)
    from .updates import latest
    newest = latest(s)
    return SyncAnswer(accepted_through=device.head_seq, expected_seq=device.head_seq + 1, problem=problem,
                      latest_version=newest.version if newest else None)


def _apply(s: Session, device: Device, f: dict) -> None:
    """Turns journal entries into what the dashboard shows."""
    kind, session_id, at = f.get("type"), f.get("session"), parse_time(f.get("at"))
    if kind == "session-start" and session_id:
        s.merge(WorkSession(id=session_id, device_id=device.id, workbook=str(f.get("workbook", ""))[:260],
                            workbook_id=str(f.get("workbookId", "")), path=str(f.get("path", ""))[:500],
                            user=str(f.get("user", "")), machine=str(f.get("machine", "")), opened_at=at))
    elif kind == "session-end" and session_id:
        ws = s.get(WorkSession, session_id) or WorkSession(id=session_id, device_id=device.id, opened_at=at)
        ws.closed_at = at
        ws.level = f.get("level")
        ws.findings = int(f.get("findings", 0) or 0)
        ws.new_entries = int(f.get("newEntries", 0) or 0)
        ws.save_status = str(f.get("saveStatus", ""))[:80]
        ws.recovered = bool(f.get("recovered"))
        ws.viewed_only = bool(f.get("viewedOnly"))
        ws.report = str(f.get("report", ""))
        ws.workbook_id = ws.workbook_id or str(f.get("workbookId", ""))
        s.add(ws)
        from .rules import apply_rules, hits_text
        apply_rules(s, ws)   # the owner's rules can raise the level
        if ws.level in ("Alert", "Review"):
            what = f"{ws.findings} change{'s' if ws.findings != 1 else ''} to existing data"
            if ws.rule_hits:
                what = (what + ", " if ws.findings else "") + "your rules"
            detail = "\n\n".join(x for x in (ws.report, hits_text(ws.rule_hits)) if x)
            _event(s, device, ws.level, "report", f"{ws.workbook or 'A workbook'} on {_pc(device)}: {what}",
                   detail, session_id=session_id, at=at)
    elif kind == "journal-problem":
        _event(s, device, "Alert", "journal", f"Zayn's records on {_pc(device)} were tampered with",
               str(f.get("problem", "")), at=at)


def _event(s: Session, device: Device, level: str, kind: str, title: str, detail: str = "",
           session_id: str | None = None, at: datetime | None = None) -> None:
    e = Event(device_id=device.id, at=at or now(), level=level, kind=kind, title=title[:300], detail=detail,
              session_id=session_id)
    s.add(e)
    s.info.setdefault("new_events", []).append(e)   # emailed by the sync, in the same transaction


def _pc(device: Device) -> str:
    return device.name + (f" ({device.branch})" if device.branch else "")


def parse_time(value) -> datetime:
    """The add-in writes .NET's round-trip format (7 decimals); Python wants at most 6."""
    if not value:
        return now()
    text = re.sub(r"(\.\d{6})\d+", r"\1", str(value)).replace("Z", "+00:00")
    try:
        parsed = datetime.fromisoformat(text)
    except ValueError:
        return now()
    # Stored as UTC: SQLite keeps no time zone, so 21:05+02:00 must become 19:05 UTC before saving.
    return _aware(parsed).astimezone(timezone.utc)


def _aware(value: datetime) -> datetime:
    """Always UTC. SQLite gives times without a zone (stored as UTC); PostgreSQL gives them in the
    database session's zone, which a pooler may set to anything. The dashboard and emails convert
    to the owner's local time themselves."""
    return value.replace(tzinfo=timezone.utc) if value.tzinfo is None else value.astimezone(timezone.utc)


def new_pairing_code(s: Session, branch: str = "", hours: int = 24) -> PairingCode:
    code = PairingCode(code=security.pairing_code(), branch=branch[:100], expires_at=now() + timedelta(hours=hours))
    s.add(code)
    s.commit()
    return code
