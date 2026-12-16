"""The owner's dashboard API. Owner only: every call needs the owner's session token.

Shapes are made for the dashboard screens, in plain words, so the phone does little work.
"""
from __future__ import annotations

from collections import defaultdict
from datetime import timedelta

from fastapi import APIRouter, Depends, HTTPException
from pydantic import BaseModel, Field
from sqlalchemy import func, select
from sqlalchemy.orm import Session

from .account import owner
from .models import Device, Event, EventNote, JournalEntry, PolicySignoff, WorkSession, now
from .reports import TIMELINE_MAX, parse_report, timeline
from .sync import _aware, db, new_pairing_code

router = APIRouter(prefix="/v1/owner")
ONLINE_MINUTES = 10


def _device_view(d: Device, latest_version: str = "") -> dict:
    seen = _aware(d.last_seen) if d.last_seen else None
    online = seen is not None and now() - seen < timedelta(minutes=ONLINE_MINUTES)
    quiet = seen is None or now() - seen > timedelta(hours=24)
    health = d.health or None
    from .updates import newer
    behind = bool(latest_version) and bool(d.version) and newer(latest_version, d.version)
    # "needs attention": reported a problem, or quiet for over a day, or an update staged but not applied
    attention = (health is not None and not health.get("ok", True)) or (d.active and quiet) or bool(d.updated_to)
    return {"id": d.id, "name": d.name, "branch": d.branch, "machine": d.machine, "user": d.user, "version": d.version,
            "active": d.active, "online": online, "last_seen": seen.isoformat() if seen else None, "records": d.head_seq,
            "health_ok": health.get("ok", True) if health else None, "last_error": health.get("last_error", "") if health else "",
            "behind": behind, "latest_version": latest_version, "updating_to": d.updated_to or None, "attention": attention}


def _session_view(w: WorkSession, devices: dict[str, Device]) -> dict:
    d = devices.get(w.device_id)
    return {"id": w.id, "workbook": w.workbook, "workbook_id": w.workbook_id, "pc": d.name if d else "", "branch": d.branch if d else "",
            "user": w.user, "opened_at": _aware(w.opened_at).isoformat(),
            "closed_at": _aware(w.closed_at).isoformat() if w.closed_at else None, "level": w.level or "Open",
            "findings": w.findings, "new_entries": w.new_entries, "save_status": w.save_status, "recovered": w.recovered}


@router.get("/overview", dependencies=[Depends(owner)])
def overview(s: Session = Depends(db)):
    devices = s.scalars(select(Device)).all()
    open_alerts = s.scalar(select(func.count()).select_from(Event).where(Event.seen.is_(False), Event.level == "Alert")) or 0
    open_reviews = s.scalar(select(func.count()).select_from(Event).where(Event.seen.is_(False), Event.level == "Review")) or 0
    week = now() - timedelta(days=7)
    sessions = s.scalars(select(WorkSession).where(WorkSession.opened_at >= week, WorkSession.viewed_only.is_(False))).all()
    views = [_device_view(d) for d in devices if d.active]
    silent = [v for v in views if not v["online"] and (v["last_seen"] is None or now() - _aware_iso(v["last_seen"]) > timedelta(days=1))]
    headline = (("1 alert needs you" if open_alerts == 1 else f"{open_alerts} alerts need you") if open_alerts
                else f"{open_reviews} thing{'s' if open_reviews != 1 else ''} to review" if open_reviews
                else "All clear")
    return {"headline": headline, "alerts": open_alerts, "reviews": open_reviews,
            "pcs": len(views), "pcs_online": sum(v["online"] for v in views), "pcs_silent": silent,
            "sessions_7d": len(sessions), "changes_7d": sum(w.findings for w in sessions),
            "entries_7d": sum(w.new_entries for w in sessions)}


def _aware_iso(text: str):
    from datetime import datetime
    return _aware(datetime.fromisoformat(text))


@router.get("/events", dependencies=[Depends(owner)])
def events(level: str | None = None, unseen: bool = False, days: int = 30, s: Session = Depends(db)):
    q = select(Event).where(Event.at >= now() - timedelta(days=days)).order_by(Event.at.desc()).limit(300)
    if level:
        q = q.where(Event.level == level)
    if unseen:
        q = q.where(Event.seen.is_(False))
    devices = {d.id: d for d in s.scalars(select(Device)).all()}
    rows = s.scalars(q).all()
    notes = _notes(s, [e.id for e in rows])
    return [{"id": e.id, "at": _aware(e.at).isoformat(), "level": e.level, "kind": e.kind, "title": e.title, "detail": e.detail,
             "session_id": e.session_id, "seen": e.seen, "pc": devices[e.device_id].name if e.device_id in devices else "",
             "notes": notes.get(e.id, []), "outcome": _outcome(notes.get(e.id, []))}
            for e in rows]


OUTCOMES = {"explained": "Explained", "checking": "Being checked", "fixed": "Mistake fixed", "note": "Note"}


def _notes(s: Session, event_ids: list[int]) -> dict[int, list[dict]]:
    out: dict[int, list[dict]] = defaultdict(list)
    if event_ids:
        for n in s.scalars(select(EventNote).where(EventNote.event_id.in_(event_ids)).order_by(EventNote.at, EventNote.id)).all():
            out[n.event_id].append({"id": n.id, "at": _aware(n.at).isoformat(), "outcome": n.outcome, "note": n.note})
    return out


def _outcome(notes: list[dict]) -> str | None:
    """The latest decision; a plain note doesn't change it."""
    decided = [n["outcome"] for n in notes if n["outcome"] != "note"]
    return decided[-1] if decided else None


class NoteIn(BaseModel):
    outcome: str = Field(pattern="^(explained|checking|fixed|note)$")
    note: str = Field(default="", max_length=2000)


@router.post("/events/{event_id}/notes", dependencies=[Depends(owner)])
def add_note(event_id: int, body: NoteIn, s: Session = Depends(db)):
    e = s.get(Event, event_id)
    if e is None:
        raise HTTPException(404, "Not found.")
    if body.outcome == "note" and not body.note.strip():
        raise HTTPException(400, "Write a note, or choose a decision.")
    s.add(EventNote(event_id=e.id, outcome=body.outcome, note=body.note.strip()))
    e.seen = True   # deciding means it was looked at
    s.commit()
    notes = _notes(s, [e.id])[e.id]
    return {"notes": notes, "outcome": _outcome(notes)}


@router.post("/events/{event_id}/seen", dependencies=[Depends(owner)])
def mark_seen(event_id: int, s: Session = Depends(db)):
    e = s.get(Event, event_id)
    if e is None:
        raise HTTPException(404, "Not found.")
    e.seen = True
    s.commit()
    return {"ok": True}


@router.post("/events/seen", dependencies=[Depends(owner)])
def mark_all_seen(s: Session = Depends(db)):
    for e in s.scalars(select(Event).where(Event.seen.is_(False))).all():
        e.seen = True
    s.commit()
    return {"ok": True}


@router.get("/sessions", dependencies=[Depends(owner)])
def sessions(level: str | None = None, device: str | None = None, workbook_id: str | None = None, days: int = 30,
             q: str = "", user: str | None = None, branch: str | None = None, s: Session = Depends(db)):
    query = (select(WorkSession).where(WorkSession.opened_at >= now() - timedelta(days=days), WorkSession.viewed_only.is_(False))
             .order_by(WorkSession.opened_at.desc()).limit(500))
    if level:
        query = query.where(WorkSession.level == level)
    if device:
        query = query.where(WorkSession.device_id == device)
    if workbook_id:
        query = query.where(WorkSession.workbook_id == workbook_id)
    if q:
        query = query.where(WorkSession.workbook.ilike(f"%{q}%"))
    if user:
        query = query.where(WorkSession.user == user)
    devices = {d.id: d for d in s.scalars(select(Device)).all()}
    if branch is not None:   # "-" = PCs without a branch
        want = "" if branch == "-" else branch
        query = query.where(WorkSession.device_id.in_([d.id for d in devices.values() if (d.branch or "") == want]))
    return [_session_view(w, devices) for w in s.scalars(query).all()]


@router.get("/sessions/{session_id}", dependencies=[Depends(owner)])
def session(session_id: str, s: Session = Depends(db)):
    w = s.get(WorkSession, session_id)
    if w is None:
        raise HTTPException(404, "Not found.")
    devices = {d.id: d for d in s.scalars(select(Device)).all()}
    entries = s.scalars(select(JournalEntry).where(JournalEntry.session == session_id, JournalEntry.device_id == w.device_id)
                        .order_by(JournalEntry.epoch, JournalEntry.seq).limit(TIMELINE_MAX + 1)).all()
    signed = s.scalar(select(PolicySignoff).where(PolicySignoff.user == w.user)) if w.user else None
    alerts = s.scalars(select(Event).where(Event.session_id == session_id).order_by(Event.at)).all()
    notes = _notes(s, [e.id for e in alerts])
    decisions = [{"id": e.id, "level": e.level, "title": e.title, "seen": e.seen, "notes": notes.get(e.id, []),
                  "outcome": _outcome(notes.get(e.id, []))} for e in alerts]
    return {**_session_view(w, devices), "report": w.report, "path": w.path, "machine": w.machine,
            **parse_report(w.report), "timeline": timeline(entries[:TIMELINE_MAX]),
            "timeline_more": len(entries) > TIMELINE_MAX,
            "policy_signed": _aware(signed.signed_at).isoformat() if signed else None,
            "alerts": decisions, "rule_hits": w.rule_hits or []}


@router.get("/devices", dependencies=[Depends(owner)])
def devices(s: Session = Depends(db)):
    from .updates import latest
    newest = latest(s)
    top = newest.version if newest else ""
    return [_device_view(d, top) for d in s.scalars(select(Device).order_by(Device.paired_at)).all()]


class DeviceChange(BaseModel):
    name: str | None = Field(default=None, max_length=100)
    branch: str | None = Field(default=None, max_length=100)
    active: bool | None = None


@router.patch("/devices/{device_id}", dependencies=[Depends(owner)])
def change_device(device_id: str, body: DeviceChange, s: Session = Depends(db)):
    d = s.get(Device, device_id)
    if d is None:
        raise HTTPException(404, "Not found.")
    for field in ("name", "branch", "active"):
        if getattr(body, field) is not None:
            setattr(d, field, getattr(body, field))
    s.commit()
    return _device_view(d)


class CodeRequest(BaseModel):
    branch: str = Field(default="", max_length=100)


@router.post("/pairing-codes", dependencies=[Depends(owner)])
def pairing_code(body: CodeRequest, s: Session = Depends(db)):
    code = new_pairing_code(s, body.branch)
    return {"code": code.code, "branch": code.branch, "expires_at": _aware(code.expires_at).isoformat()}


@router.get("/workbooks", dependencies=[Depends(owner)])
def workbooks(days: int = 90, s: Session = Depends(db)):
    rows = s.scalars(select(WorkSession).where(WorkSession.opened_at >= now() - timedelta(days=days),
                                               WorkSession.workbook_id != "").order_by(WorkSession.opened_at)).all()
    devices = {d.id: d for d in s.scalars(select(Device)).all()}
    books: dict[str, dict] = defaultdict(lambda: {"names": set(), "pcs": set(), "sessions": 0, "alerts": 0, "reviews": 0})
    for w in rows:
        b = books[w.workbook_id]
        b["name"] = w.workbook
        b["names"].add(w.workbook)
        b["pcs"].add(devices[w.device_id].name if w.device_id in devices else "")
        b["last"] = _aware(w.opened_at).isoformat()
        if not w.viewed_only:
            b["sessions"] += 1
        b["alerts"] += w.level == "Alert"
        b["reviews"] += w.level == "Review"
    return sorted(({"workbook_id": k, "name": v["name"], "other_names": sorted(v["names"] - {v["name"]}), "pcs": sorted(v["pcs"]),
                    "sessions": v["sessions"], "alerts": v["alerts"], "reviews": v["reviews"], "last": v["last"]}
                   for k, v in books.items()), key=lambda b: b["last"], reverse=True)
