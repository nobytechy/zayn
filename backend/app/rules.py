"""The owner's rules: "any change in Salaries is an alert", "price changes over 10%",
"edits after 10 pm or on Sunday".

Checked on the server when a workbook's report arrives, against every edit of that session (the
journal has each one with its column, row, before/after and time). A rule can raise the report's
level (never lower it: Zayn's own checks still count), and what it found is shown on the report,
in the alert and in the email. The PCs need no update when the owner changes a rule.
"""
from __future__ import annotations

import re
from datetime import datetime

from fastapi import APIRouter, Depends, HTTPException
from pydantic import BaseModel, Field, model_validator
from sqlalchemy import select
from sqlalchemy.orm import Session

from .account import owner
from .models import JournalEntry, Rule, WorkSession
from .sync import db

router = APIRouter(prefix="/v1/owner")

LEVELS = {"Info": 0, "Review": 1, "Alert": 2}
DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
_NUMBER = re.compile(r"^[^\d\-]*(-?[\d,]*\.?\d+)\s*%?$")


def number(text: str) -> float | None:
    """ "1,240", "$12.50", "-3" → a number; anything else → None."""
    m = _NUMBER.match((text or "").strip().replace(" ", ""))
    if not m:
        return None
    try:
        return float(m.group(1).replace(",", ""))
    except ValueError:
        return None


def describe(r: Rule) -> str:
    where = f' in workbooks named "{r.workbook}"' if r.workbook else ""
    if r.kind == "column":
        return f'Any change to "{r.column}"{where}'
    if r.kind == "percent":
        col = f' in "{r.column}"' if r.column else ""
        return f"A number changed by more than {r.percent}%{col}{where}"
    off = f", or on {', '.join(DAYS[d] for d in sorted(r.days_off))}" if r.days_off else ""
    return f"Edits before {r.from_hour:02d}:00 or after {r.to_hour:02d}:00{off}{where}"


def _same(a: str, b: str) -> bool:
    return a.strip().casefold() == b.strip().casefold()


def check(rules: list[Rule], workbook: str, edits: list[dict], zone) -> list[dict]:
    """What each active rule finds in one session's edits (timeline items of type "edit")."""
    hits = []
    for r in rules:
        if not r.active or (r.workbook and r.workbook.casefold() not in (workbook or "").casefold()):
            continue
        found = []
        for e in edits:
            changed = e["kind"] in ("changed", "deleted")   # existing figures, not new entries
            if r.kind == "column" and changed and _same(e.get("header", ""), r.column):
                found.append(e)
            elif r.kind == "percent" and changed and (not r.column or _same(e.get("header", ""), r.column)):
                before, after = number(e["before"]), number(e["after"] or "0")
                if before and after is not None and abs(after - before) / abs(before) * 100 > r.percent:
                    found.append({**e, "change": round((after - before) / abs(before) * 100)})
            elif r.kind == "hours":
                local = datetime.fromisoformat(e["at"]).astimezone(zone)
                if local.hour < r.from_hour or local.hour >= r.to_hour or local.weekday() in (r.days_off or []):
                    found.append({**e, "local": local.strftime("%a %H:%M")})
        if found:
            hits.append({"rule_id": r.id, "rule": describe(r), "level": r.level, "count": len(found),
                         "examples": [_example(e) for e in found[:5]]})
    return hits


def _example(e: dict) -> str:
    what = e.get("what") or f'{e.get("sheet", "")}!{e.get("cell", "")}'
    text = f'{what}: {e["before"] or "empty"} → {e["after"] or "deleted"}'
    if "change" in e:
        text += f"  ({e['change']:+d}%)"
    if "local" in e:
        text += f"  at {e['local']}"
    return text


def apply_rules(s: Session, ws: WorkSession) -> None:
    """At session end: record what the rules find and raise the session's level to match."""
    from .mailer import _zone
    from .reports import timeline
    rules = s.scalars(select(Rule).where(Rule.active.is_(True))).all()
    if not rules:
        return
    entries = s.scalars(select(JournalEntry).where(JournalEntry.session == ws.id, JournalEntry.device_id == ws.device_id)
                        .order_by(JournalEntry.epoch, JournalEntry.seq)).all()
    edits = [t for t in timeline(list(entries)) if t["type"] == "edit"]
    hits = check(list(rules), ws.workbook, edits, _zone())
    ws.rule_hits = hits or None
    for h in hits:
        if LEVELS[h["level"]] > LEVELS.get(ws.level or "Info", 0):
            ws.level = h["level"]


def hits_text(hits: list | None) -> str:
    """For the alert's detail and the email's plain text."""
    lines = []
    for h in hits or []:
        lines.append(f"Your rule: {h['rule']} ({h['count']})")
        lines += [f"  • {x}" for x in h["examples"]]
    return "\n".join(lines)


# ───────────────────────────── owner endpoints ─────────────────────────────

class RuleIn(BaseModel):
    kind: str = Field(pattern="^(column|percent|hours)$")
    column: str = Field(default="", max_length=120)
    workbook: str = Field(default="", max_length=200)
    percent: int = Field(default=10, ge=1, le=1000)
    from_hour: int = Field(default=7, ge=0, le=23)
    to_hour: int = Field(default=22, ge=1, le=24)
    days_off: list[int] = Field(default_factory=list, max_length=7)
    level: str = Field(default="Alert", pattern="^(Alert|Review)$")

    @model_validator(mode="after")
    def sensible(self):
        if self.kind == "column" and not self.column.strip():
            raise ValueError("Which column? e.g. Gross")
        if self.kind == "hours" and self.from_hour >= self.to_hour:
            raise ValueError("Working hours must start before they end.")
        if any(d < 0 or d > 6 for d in self.days_off):
            raise ValueError("Days are 0 (Monday) to 6 (Sunday).")
        return self


def _view(r: Rule) -> dict:
    return {"id": r.id, "kind": r.kind, "column": r.column, "workbook": r.workbook, "percent": r.percent,
            "from_hour": r.from_hour, "to_hour": r.to_hour, "days_off": sorted(r.days_off or []), "level": r.level,
            "active": r.active, "text": describe(r)}


@router.get("/rules", dependencies=[Depends(owner)])
def list_rules(s: Session = Depends(db)):
    return [_view(r) for r in s.scalars(select(Rule).order_by(Rule.created_at)).all()]


@router.post("/rules", dependencies=[Depends(owner)])
def add_rule(body: RuleIn, s: Session = Depends(db)):
    r = Rule(kind=body.kind, column=body.column.strip(), workbook=body.workbook.strip(), percent=body.percent,
             from_hour=body.from_hour, to_hour=body.to_hour, days_off=sorted(set(body.days_off)), level=body.level)
    s.add(r)
    s.commit()
    return _view(r)


class RuleChange(BaseModel):
    active: bool


@router.patch("/rules/{rule_id}", dependencies=[Depends(owner)])
def change_rule(rule_id: int, body: RuleChange, s: Session = Depends(db)):
    r = s.get(Rule, rule_id)
    if r is None:
        raise HTTPException(404, "Not found.")
    r.active = body.active
    s.commit()
    return _view(r)


@router.delete("/rules/{rule_id}", dependencies=[Depends(owner)])
def delete_rule(rule_id: int, s: Session = Depends(db)):
    r = s.get(Rule, rule_id)
    if r is None:
        raise HTTPException(404, "Not found.")
    s.delete(r)
    s.commit()
    return {"ok": True}
