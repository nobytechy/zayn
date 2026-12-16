"""Staff and branches: who and where, over a period.

Built from what's already stored: the sessions (with their reports) and the journal's edits.
"After hours" uses the owner's hours rule when there is one, otherwise 07:00 to 22:00, in the
owner's time zone.
"""
from __future__ import annotations

from collections import defaultdict
from datetime import timedelta

from fastapi import APIRouter, Depends
from pydantic import BaseModel
from sqlalchemy import select
from sqlalchemy.orm import Session

from .account import owner
from .mailer import _zone
from .models import Device, Event, JournalEntry, PolicySignoff, Rule, WorkSession, now
from .sync import _aware, db

router = APIRouter(prefix="/v1/owner")


def _hours(s: Session) -> tuple[int, int, list[int]]:
    rule = s.scalar(select(Rule).where(Rule.kind == "hours", Rule.active.is_(True)).order_by(Rule.created_at))
    return (rule.from_hour, rule.to_hour, list(rule.days_off or [])) if rule else (7, 22, [])


def _gather(s: Session, days: int):
    since = now() - timedelta(days=days)
    sessions = s.scalars(select(WorkSession).where(WorkSession.opened_at >= since, WorkSession.viewed_only.is_(False))).all()
    by_id = {w.id: w for w in sessions}
    devices = {d.id: d for d in s.scalars(select(Device)).all()}
    events = s.scalars(select(Event).where(Event.at >= since, Event.session_id.is_not(None))).all()
    start, end, off = _hours(s)
    zone = _zone()
    late: dict[str, int] = defaultdict(int)          # session id -> edits after hours
    edits: dict[str, int] = defaultdict(int)
    for e in s.scalars(select(JournalEntry).where(JournalEntry.type == "edit", JournalEntry.at >= since)).all():
        if e.session not in by_id:
            continue
        edits[e.session] += 1
        local = _aware(e.at).astimezone(zone)
        if local.hour < start or local.hour >= end or local.weekday() in off:
            late[e.session] += 1
    return sessions, devices, events, edits, late, (start, end, off)


def _blank() -> dict:
    return {"sessions": 0, "workbooks": set(), "changes": 0, "entries": 0, "alerts": 0, "reviews": 0, "edits": 0,
            "after_hours": 0, "pcs": set(), "last": None}


def _add(row: dict, w: WorkSession, device: Device | None, levels: list[str], edits: int, late: int) -> None:
    row["sessions"] += 1
    row["workbooks"].add(w.workbook_id or w.workbook)
    row["changes"] += w.findings or 0
    row["entries"] += w.new_entries or 0
    row["alerts"] += levels.count("Alert")
    row["reviews"] += levels.count("Review")
    row["edits"] += edits
    row["after_hours"] += late
    if device:
        row["pcs"].add(device.name)
    opened = _aware(w.opened_at)
    row["last"] = max(row["last"], opened) if row["last"] else opened


def _finish(row: dict) -> dict:
    return {**row, "workbooks": len(row["workbooks"]), "pcs": sorted(row["pcs"]),
            "last": row["last"].isoformat() if row["last"] else None}


@router.get("/staff", dependencies=[Depends(owner)])
def staff(days: int = 30, s: Session = Depends(db)):
    sessions, devices, events, edits, late, hours = _gather(s, days)
    levels: dict[str, list[str]] = defaultdict(list)
    for e in events:
        levels[e.session_id].append(e.level)
    signed = {p.user: _aware(p.signed_at).isoformat() for p in s.scalars(select(PolicySignoff)).all()}
    rows: dict[str, dict] = defaultdict(_blank)
    for w in sessions:
        _add(rows[w.user or "(unknown)"], w, devices.get(w.device_id), levels[w.id], edits[w.id], late[w.id])
    out = [{"user": u, "signed": u in signed, "signed_at": signed.get(u), **_finish(r)} for u, r in rows.items()]
    out.sort(key=lambda r: (-r["alerts"], -r["after_hours"], -r["changes"], r["user"]))
    return {"hours": {"from": hours[0], "to": hours[1], "days_off": hours[2]}, "staff": out}


class Signoff(BaseModel):
    signed: bool


@router.post("/staff/{user}/signoff", dependencies=[Depends(owner)])
def set_signoff(user: str, body: Signoff, s: Session = Depends(db)):
    """The owner records (or clears) that this staff member signed the monitoring policy."""
    row = s.scalar(select(PolicySignoff).where(PolicySignoff.user == user))
    if body.signed and row is None:
        s.add(PolicySignoff(user=user))
    elif not body.signed and row is not None:
        s.delete(row)
    s.commit()
    return {"user": user, "signed": body.signed}


@router.get("/branches", dependencies=[Depends(owner)])
def branches(days: int = 30, s: Session = Depends(db)):
    sessions, devices, events, edits, late, hours = _gather(s, days)
    levels: dict[str, list[str]] = defaultdict(list)
    for e in events:
        levels[e.session_id].append(e.level)
    rows: dict[str, dict] = defaultdict(_blank)
    users: dict[str, set] = defaultdict(set)
    for w in sessions:
        d = devices.get(w.device_id)
        name = (d.branch if d else "") or ""
        _add(rows[name], w, d, levels[w.id], edits[w.id], late[w.id])
        users[name].add(w.user)
    for d in devices.values():                      # branches with PCs but no sessions yet
        if d.active:
            rows[d.branch or ""]["pcs"].add(d.name)
    out = [{"branch": b, "staff": len(users[b]), **_finish(r)} for b, r in rows.items()]
    out.sort(key=lambda r: (-r["alerts"], -r["reviews"], r["branch"] or "~"))
    return {"hours": {"from": hours[0], "to": hours[1], "days_off": hours[2]}, "branches": out}
