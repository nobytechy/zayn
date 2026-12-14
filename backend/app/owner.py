"""The owner's dashboard API. Owner only: every call needs the owner's session token.

Shapes are made for the dashboard screens, in plain words, so the phone does little work.
"""
from __future__ import annotations

import json
import re
from collections import defaultdict
from datetime import timedelta

from fastapi import APIRouter, Depends, Header, HTTPException
from pydantic import BaseModel, Field
from sqlalchemy import func, select
from sqlalchemy.orm import Session

from . import security
from .models import Device, Event, JournalEntry, WorkSession, now
from .sync import _aware, db, new_pairing_code

router = APIRouter(prefix="/v1/owner")
ONLINE_MINUTES = 10


class Login(BaseModel):
    password: str = Field(min_length=1, max_length=200)


@router.post("/login")
def login(body: Login):
    if not security.owner_password_ok(body.password):
        raise HTTPException(401, "Wrong password.")
    return {"token": security.owner_session()}


def owner(authorization: str = Header(default="")) -> None:
    if not security.owner_session_ok(authorization.removeprefix("Bearer ").strip()):
        raise HTTPException(401, "Please log in.")


def _device_view(d: Device) -> dict:
    seen = _aware(d.last_seen) if d.last_seen else None
    online = seen is not None and now() - seen < timedelta(minutes=ONLINE_MINUTES)
    return {"id": d.id, "name": d.name, "branch": d.branch, "machine": d.machine, "user": d.user, "version": d.version,
            "active": d.active, "online": online, "last_seen": seen.isoformat() if seen else None, "records": d.head_seq}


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
    return [{"id": e.id, "at": _aware(e.at).isoformat(), "level": e.level, "kind": e.kind, "title": e.title, "detail": e.detail,
             "session_id": e.session_id, "seen": e.seen, "pc": devices[e.device_id].name if e.device_id in devices else ""}
            for e in s.scalars(q).all()]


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
             q: str = "", s: Session = Depends(db)):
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
    devices = {d.id: d for d in s.scalars(select(Device)).all()}
    return [_session_view(w, devices) for w in s.scalars(query).all()]


@router.get("/sessions/{session_id}", dependencies=[Depends(owner)])
def session(session_id: str, s: Session = Depends(db)):
    w = s.get(WorkSession, session_id)
    if w is None:
        raise HTTPException(404, "Not found.")
    devices = {d.id: d for d in s.scalars(select(Device)).all()}
    entries = s.scalars(select(JournalEntry).where(JournalEntry.session == session_id, JournalEntry.device_id == w.device_id)
                        .order_by(JournalEntry.epoch, JournalEntry.seq).limit(TIMELINE_MAX + 1)).all()
    return {**_session_view(w, devices), "report": w.report, "path": w.path, "machine": w.machine,
            **parse_report(w.report), "timeline": timeline(entries[:TIMELINE_MAX]),
            "timeline_more": len(entries) > TIMELINE_MAX}


# ── reports, made presentable ──
# The add-in sends its report as text (SessionReport.ToText). The text stays the record; here we
# also split it into parts the dashboard can lay out. Anything we can't split is shown as it is.

TIMELINE_MAX = 1000
_VIA_ZAYN = "  (done through the Zayn chat)"
_FINDING = re.compile(r"^\s{2}(⚠|•)\s(.+)$")
_CHANGE = re.compile(r"^(?P<what>.+?): (?P<before>.*?) → (?P<after>.*?)(?:\s+\((?P<pct>[+-]?\d+)%\))?(?P<tail> while Zayn wasn't watching)?$")


def parse_report(text: str) -> dict:
    findings, notes, more = [], [], 0
    for line in (text or "").splitlines():
        if m := _FINDING.match(line):
            findings.append(_finding(m.group(2), high=m.group(1) == "⚠"))
        elif m := re.match(r"^\s{2}… and (\d+) more$", line):
            more = int(m.group(1))
        elif line.startswith("Also: "):
            notes = [n.strip() for n in line[len("Also: "):].split(" · ") if n.strip()]
    return {"items": findings, "items_more": more, "notes": notes}


def _finding(text: str, high: bool) -> dict:
    via_zayn = text.endswith(_VIA_ZAYN)
    text = text.removesuffix(_VIA_ZAYN)
    item = {"text": text, "high": high, "what": None, "before": None, "after": None, "change": None, "outside": False,
            "via_zayn": via_zayn}
    if " replaced by typed " in text and ": formula " in text:
        what, rest = text.split(": formula ", 1)
        before, after = rest.split(" replaced by typed ", 1)
        return {**item, "what": what, "before": before, "after": after, "kind": "formula-replaced"}
    if (m := _CHANGE.match(text)) and not text.startswith(("Saved as", "This file", "Sheet ")):
        after = m.group("after")
        return {**item, "what": m.group("what"), "before": m.group("before"), "after": after,
                "change": int(m.group("pct")) if m.group("pct") else None, "outside": bool(m.group("tail")),
                "kind": "deleted" if after == "(deleted)" else "changed"}
    return {**item, "kind": "note"}


def timeline(entries: list[JournalEntry]) -> list[dict]:
    """Every edit and event of one session, in order, with its time: what the owner scrolls through."""
    names: dict[str, tuple[str, str]] = {}   # sheet|cell -> (header, row label): sent on a cell's first edit only
    out = []
    for e in entries:
        try:
            f = json.loads(e.line)
        except ValueError:
            continue
        at = _aware(e.at).isoformat()
        if e.type == "edit":
            key = f"{f.get('sheet', '')}|{f.get('cell', '')}"
            if key not in names or f.get("header") or f.get("label"):
                names[key] = (str(f.get("header") or names.get(key, ("", ""))[0]), str(f.get("label") or names.get(key, ("", ""))[1]))
            header, label = names[key]
            before, after = str(f.get("from") or ""), str(f.get("to") or "")
            kind = "added" if not before else "deleted" if not after else "changed"
            out.append({"at": at, "type": "edit", "kind": kind, "sheet": f.get("sheet", ""), "cell": f.get("cell", ""),
                        "what": _what(header, label), "before": before, "after": after,
                        "formula": bool(f.get("fromFormula") or f.get("toFormula")), "via_zayn": bool(f.get("viaZayn"))})
        elif e.type == "finding":
            out.append({"at": at, "type": "finding", "kind": str(f.get("kind", "")), "sheet": f.get("sheet", ""),
                        "cell": f.get("cell", ""), "what": _what(str(f.get("header") or ""), str(f.get("label") or "")),
                        "before": str(f.get("from") or ""), "after": str(f.get("to") or "")})
        elif e.type in ("session-start", "session-end"):
            out.append({"at": at, "type": e.type})
    return out


def _what(header: str, label: str) -> str:
    return f'{header} for "{label}"' if header and label else header or label


@router.get("/devices", dependencies=[Depends(owner)])
def devices(s: Session = Depends(db)):
    return [_device_view(d) for d in s.scalars(select(Device).order_by(Device.paired_at)).all()]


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
