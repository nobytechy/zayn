"""Emails to the owner: each alert (and, if chosen, each review) as a readable email.

How it flows:
1. A sync creates an alert. In the same database transaction, an email for it goes into the
   outbox, so it can't be lost between "alert saved" and "email sent".
2. Right after the sync answers the PC, the outbox is sent in the background (the PC never waits
   for the mail server). A loop also retries every minute: a mail server that's down gets the
   email later, waiting 2, 4, 8… minutes between tries, and gives up after 6.

Settings (environment, never in code):
  SMTP_HOST, SMTP_PORT (587 = STARTTLS, 465 = SSL), SMTP_USER, SMTP_PASSWORD, SMTP_FROM
  DASHBOARD_URL   where "Open the full report" links to (e.g. https://zayn-owner.netlify.app)
  OWNER_TIMEZONE  times in emails, default Africa/Harare
The owner's address and which levels to email are chosen in the dashboard (Settings).

Everything in an email that came from a PC (workbook names, values) is escaped: a PC must never
be able to put HTML or links of its own into the owner's email.
"""
from __future__ import annotations

import logging
import os
import smtplib
import ssl
import threading
from datetime import datetime, timedelta
from email.message import EmailMessage
from email.utils import formataddr, make_msgid
from html import escape
from zoneinfo import ZoneInfo

from fastapi import APIRouter, Depends, HTTPException
from sqlalchemy import select
from sqlalchemy.orm import Session

from . import account
from .models import Device, Event, Outbox, WorkSession, now
from .reports import parse_report
from .sync import _aware, db

log = logging.getLogger("zayn.mail")
router = APIRouter(prefix="/v1/owner")

MAX_ATTEMPTS = 6
PORTFOLIO = "https://nobie.netlify.app"
GREEN, INK, MUTED, LINE = "#185C37", "#15231b", "#617068", "#e1e8e3"
LEVEL = {
    "Alert": ("#c62828", "#fdecea", "⚠ Alert", "Look at this now"),
    "Review": ("#a35f00", "#fff3df", "◷ Review", "Worth a look"),
    "Info": ("#217346", "#e6f4ea", "✓ All good", "Nothing to report"),
}


def _env(name: str, default: str = "") -> str:
    return os.environ.get(name, default).strip()


def configured() -> bool:
    return bool(_env("SMTP_HOST") and (_env("SMTP_FROM") or _env("SMTP_USER")))


def dashboard_url() -> str:
    return _env("DASHBOARD_URL", "http://localhost:5173").rstrip("/")


def _zone() -> ZoneInfo:
    try:
        return ZoneInfo(_env("OWNER_TIMEZONE", "Africa/Harare"))
    except Exception:
        return ZoneInfo("UTC")


def _time(at: datetime | None, with_day: bool = True) -> str:
    if at is None:
        return "Still open"
    local = _aware(at).astimezone(_zone())
    return local.strftime("%a %d %b, %H:%M" if with_day else "%H:%M")


def _duration(start: datetime, end: datetime | None) -> str:
    if end is None:
        return "Still open"
    minutes = max(0, round((_aware(end) - _aware(start)).total_seconds() / 60))
    if minutes < 60:
        return f"{minutes} min"
    return f"{minutes // 60} h {minutes % 60} min" if minutes % 60 else f"{minutes // 60} h"


# ───────────────────────────── the email ─────────────────────────────

def render(event: Event, session: WorkSession | None, device: Device | None, link: str | None = None) -> tuple[str, str, str]:
    """(subject, html, text) for one alert or review."""
    level = event.level if event.level in LEVEL else "Alert"
    color, soft, badge, headline = LEVEL[level]
    pc = (device.name + (f" · {device.branch}" if device and device.branch else "")) if device else "a PC"
    link = link or (f"{dashboard_url()}/reports/{session.id}" if session else f"{dashboard_url()}/alerts")
    title = session.workbook if session and session.workbook else event.title
    icon = "🔴" if level == "Alert" else "🟠" if level == "Review" else "🟢"
    subject = f"{icon} {badge.split(' ', 1)[1]}: {event.title}"[:250]

    parts = parse_report(session.report) if session else {"items": [], "items_more": 0, "notes": []}
    facts = []
    if session:
        facts = [("Opened", _time(session.opened_at)), ("Closed", _time(session.closed_at)),
                 ("Time open", _duration(session.opened_at, session.closed_at)), ("Windows user", session.user or "—"),
                 ("PC", pc), ("Saved?", (session.save_status or "—").capitalize())]
    else:
        facts = [("When", _time(event.at)), ("PC", pc)]

    h = escape
    rows = "".join(
        f'<tr><td style="padding:8px 0;color:{MUTED};font-size:13px;width:38%;border-bottom:1px solid {LINE}">{h(k)}</td>'
        f'<td style="padding:8px 0;font-size:14px;font-weight:600;border-bottom:1px solid {LINE}">{h(v)}</td></tr>'
        for k, v in facts)

    items_html = ""
    for item in parts["items"]:
        dot = "#c62828" if item["high"] else "#d98a00"
        if item["what"]:
            after = item["after"] or ""
            change = (
                f'<span style="background:#f1f3f2;color:{MUTED};text-decoration:line-through;padding:2px 8px;border-radius:6px">{h(item["before"] or "empty")}</span>'
                f'&nbsp;→&nbsp;'
                + (f'<span style="border:1px dashed #c8d2cb;color:{MUTED};padding:2px 8px;border-radius:6px;font-style:italic">deleted</span>'
                   if after in ("", "(deleted)") else
                   f'<span style="background:#e9f3ec;color:{GREEN};font-weight:700;padding:2px 8px;border-radius:6px">{h(after)}</span>')
                + (f'&nbsp;<span style="background:{"#fff3df" if abs(item["change"]) >= 20 else "#eef2ef"};'
                   f'color:{"#a35f00" if abs(item["change"]) >= 20 else INK};font-weight:700;font-size:12px;padding:2px 8px;border-radius:99px">'
                   f'{item["change"]:+d}%</span>' if item["change"] is not None else ""))
            extra = " · while Zayn wasn't watching" if item["outside"] else ""
            extra += " · done through the Zayn chat" if item["via_zayn"] else ""
            extra_html = f'<span style="color:{MUTED};font-weight:400;font-size:12px">{h(extra)}</span>' if extra else ""
            body = (f'<div style="font-weight:600;font-size:15px;margin-bottom:6px">{h(item["what"])}{extra_html}</div>'
                    f'<div style="font-size:14px;line-height:2">{change}</div>')
        else:
            body = f'<div style="font-size:14px">{h(item["text"])}</div>'
        items_html += (f'<tr><td style="width:22px;vertical-align:top;padding:14px 0"><div style="width:10px;height:10px;border-radius:50%;'
                       f'background:{dot};margin-top:5px"></div></td><td style="padding:12px 0;border-bottom:1px solid {LINE}">{body}</td></tr>')
    if parts["items_more"]:
        items_html += f'<tr><td></td><td style="padding:10px 0;color:{MUTED};font-size:13px">… and {parts["items_more"]} more in the dashboard</td></tr>'

    rules_html = ""
    for hit in (session.rule_hits if session and session.rule_hits else []):
        examples = "".join(f'<div style="font-size:13px;color:{INK};padding:2px 0">• {h(x)}</div>' for x in hit["examples"])
        rules_html += (f'<tr><td style="padding:16px 28px 0"><div style="border:1px solid {LINE};border-left:4px solid {GREEN};'
                       f'border-radius:10px;padding:12px 14px"><div style="font-size:12px;color:{MUTED};font-weight:700;'
                       f'text-transform:uppercase;letter-spacing:.04em">Your rule</div><div style="font-weight:700;font-size:14px;'
                       f'margin:4px 0 6px">{h(hit["rule"])} ({hit["count"]})</div>{examples}</div></td></tr>')

    notes = " · ".join(n[0].upper() + n[1:] for n in parts["notes"])
    things = ""
    if parts["items"]:
        count = len(parts["items"]) + parts["items_more"]
        things = (f'<tr><td style="padding:22px 28px 0"><div style="font-size:16px;font-weight:700;margin-bottom:4px">'
                  f'{count} thing{"s" if count != 1 else ""} to note</div>'
                  f'<table role="presentation" width="100%" cellpadding="0" cellspacing="0">{items_html}</table></td></tr>')
    elif not session:
        things = f'<tr><td style="padding:18px 28px 0;font-size:14px;line-height:1.5">{h(event.detail or "")}</td></tr>'

    html = f"""<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{h(subject)}</title></head>
<body style="margin:0;padding:0;background:#f3f6f4;font-family:'Segoe UI',Roboto,Arial,sans-serif;color:{INK}">
<div style="display:none;max-height:0;overflow:hidden">{h(headline)}: {h(event.title)}</div>
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f3f6f4"><tr><td align="center" style="padding:24px 12px">
<table role="presentation" width="600" cellpadding="0" cellspacing="0" style="width:100%;max-width:600px;background:#ffffff;border:1px solid {LINE};border-radius:14px;overflow:hidden">
  <tr><td style="background:{GREEN};padding:18px 28px;color:#ffffff">
    <span style="font-size:20px;font-weight:700">Zayn</span>
    <span style="font-size:13px;color:#cfe2d5;padding-left:8px">Owner's report</span></td></tr>
  <tr><td style="height:5px;background:{color};font-size:0;line-height:0">&nbsp;</td></tr>
  <tr><td style="padding:24px 28px 0">
    <span style="display:inline-block;background:{soft};color:{color};font-weight:700;font-size:12px;padding:4px 10px;border-radius:99px">{h(badge)}</span>
    <h1 style="margin:12px 0 4px;font-size:22px;line-height:1.3;word-break:break-word">{h(title)}</h1>
    <div style="color:{color};font-weight:600;font-size:15px">{h(headline)}</div>
    {f'<div style="color:{MUTED};font-size:12px;margin-top:8px;word-break:break-all">{h(session.path)}</div>' if session and session.path else ""}
  </td></tr>
  <tr><td style="padding:18px 28px 0"><table role="presentation" width="100%" cellpadding="0" cellspacing="0">{rows}</table></td></tr>
  {things}
  {rules_html}
  {f'<tr><td style="padding:14px 28px 0;color:{MUTED};font-size:13px">{h(notes)}</td></tr>' if notes else ""}
  {'<tr><td style="padding:16px 28px 0"><div style="background:#fff3df;color:#6d4300;border-radius:10px;padding:12px 14px;font-size:13px">'
   'Excel closed without Zayn (crash, power cut, or forced closed). Zayn rebuilt this report from its signed records.</div></td></tr>'
   if session and session.recovered and not any(i["text"].startswith("Excel closed without Zayn") for i in parts["items"]) else ""}
  <tr><td style="padding:26px 28px 28px">
    <a href="{h(link)}" style="display:inline-block;background:{GREEN};color:#ffffff;text-decoration:none;font-weight:700;font-size:15px;padding:12px 22px;border-radius:10px">
      Open the full report →</a>
    <div style="color:{MUTED};font-size:12px;margin-top:10px">Every edit with its time is in the dashboard.</div>
  </td></tr>
</table>
<table role="presentation" width="600" cellpadding="0" cellspacing="0" style="width:100%;max-width:600px"><tr><td style="padding:16px 8px;color:{MUTED};font-size:12px;line-height:1.6;text-align:center">
  You get this email because email alerts are on (Dashboard → Settings).<br>
  Powered by <a href="{PORTFOLIO}" style="color:{GREEN};font-weight:600;text-decoration:none">Noby Tebulo</a>
</td></tr></table>
</td></tr></table></body></html>"""

    text_lines = [f"{badge}: {title}", headline, ""]
    text_lines += [f"{k}: {v}" for k, v in facts]
    if session and session.report:
        text_lines += ["", session.report]
    if session and session.rule_hits:
        from .rules import hits_text
        text_lines += ["", hits_text(session.rule_hits)]
    elif event.detail:
        text_lines += ["", event.detail]
    text_lines += ["", f"Open the full report: {link}", "", f"Powered by Noby Tebulo — {PORTFOLIO}"]
    return subject, html, "\n".join(text_lines)


# ───────────────────────────── queue and send ─────────────────────────────

def queue_for_events(s: Session, events: list[Event]) -> int:
    """Called inside the sync's transaction, for the events it just created."""
    to = account.get(s, "email", "")
    if not to or not events:
        return 0
    wanted = {"Alert"} if account.get(s, "email_alerts", True) else set()
    if account.get(s, "email_reviews", False):
        wanted.add("Review")
    queued = 0
    for e in events:
        if e.level not in wanted:
            continue
        s.flush()   # gives the event its id
        session = s.get(WorkSession, e.session_id) if e.session_id else None
        subject, html, text = render(e, session, s.get(Device, e.device_id))
        s.add(Outbox(to=to, subject=subject, html=html, text=text, event_id=e.id))
        queued += 1
    return queued


def _message(to: str, subject: str, html: str, text: str) -> EmailMessage:
    sender = _env("SMTP_FROM") or _env("SMTP_USER")
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = formataddr(("Zayn", sender))
    msg["To"] = to
    msg["Message-ID"] = make_msgid(domain=sender.split("@")[-1] if "@" in sender else None)
    msg.set_content(text)
    msg.add_alternative(html, subtype="html")
    return msg


def smtp_send(msg: EmailMessage) -> None:
    host, port = _env("SMTP_HOST"), int(_env("SMTP_PORT", "587") or 587)
    user, password = _env("SMTP_USER"), os.environ.get("SMTP_PASSWORD", "")
    context = ssl.create_default_context()
    if port == 465:
        with smtplib.SMTP_SSL(host, port, context=context, timeout=20) as smtp:
            if user:
                smtp.login(user, password)
            smtp.send_message(msg)
    else:
        with smtplib.SMTP(host, port, timeout=20) as smtp:
            smtp.starttls(context=context)   # never send the password or the report unencrypted
            if user:
                smtp.login(user, password)
            smtp.send_message(msg)


transport = smtp_send   # tests swap this for a fake
_sending = threading.Lock()


def deliver_pending(database) -> int:
    """Sends what's due. Safe to call from several places at once: one sender at a time."""
    if not configured() or not _sending.acquire(blocking=False):
        return 0
    sent = 0
    try:
        with database.sessions() as s:
            due = s.scalars(select(Outbox).where(Outbox.status == "pending", Outbox.next_try <= now())
                            .order_by(Outbox.id).limit(50)).all()
            for m in due:
                try:
                    transport(_message(m.to, m.subject, m.html, m.text))
                    m.status, m.sent_at, m.last_error = "sent", now(), ""
                    sent += 1
                except Exception as ex:   # any failure: keep it, try again later
                    m.attempts += 1
                    m.last_error = f"{type(ex).__name__}: {ex}"[:500]
                    m.next_try = now() + timedelta(minutes=2 ** m.attempts)
                    if m.attempts >= MAX_ATTEMPTS:
                        m.status = "failed"
                    log.warning("email %s not sent (attempt %d): %s", m.id, m.attempts, type(ex).__name__)
                s.commit()
    finally:
        _sending.release()
    return sent


# ───────────────────────────── owner endpoints ─────────────────────────────

@router.get("/outbox", dependencies=[Depends(account.owner)])
def outbox(s: Session = Depends(db)):
    rows = s.scalars(select(Outbox).order_by(Outbox.id.desc()).limit(20)).all()
    return [{"id": m.id, "at": _aware(m.created_at).isoformat(), "to": m.to, "subject": m.subject, "status": m.status,
             "attempts": m.attempts, "error": m.last_error} for m in rows]


@router.post("/settings/test-summary", dependencies=[Depends(account.owner)])
def test_summary(s: Session = Depends(db)):
    """Today's summary, now: to see what it looks like."""
    from .daily import build
    to = account.get(s, "email", "")
    if not to:
        raise HTTPException(400, "Add your email address first.")
    if not configured():
        raise HTTPException(400, "Email isn't set up on the server yet (SMTP settings).")
    subject, html, text = build(s, now())
    try:
        transport(_message(to, subject, html, text))
    except Exception as ex:
        raise HTTPException(502, f"The mail server said no: {type(ex).__name__}. Check the SMTP settings.") from ex
    return {"ok": True, "to": to}


@router.post("/settings/test-email", dependencies=[Depends(account.owner)])
def test_email(s: Session = Depends(db)):
    to = account.get(s, "email", "")
    if not to:
        raise HTTPException(400, "Add your email address first.")
    if not configured():
        raise HTTPException(400, "Email isn't set up on the server yet (SMTP settings).")
    sample = WorkSession(id="test", device_id="", workbook="Example workbook.xlsx", path="",
                         user="clerk", opened_at=now() - timedelta(minutes=12), closed_at=now(), level="Review",
                         save_status="saved", report="  • Price for \"Example item\": 10 → 12  (+20%)\nAlso: 3 new entries (normal data entry)")
    event = Event(device_id="", at=now(), level="Review", kind="report", title="Test email from Zayn", session_id=None)
    subject, html, text = render(event, sample, None, link=dashboard_url())
    try:
        transport(_message(to, subject, html, text))
    except Exception as ex:
        raise HTTPException(502, f"The mail server said no: {type(ex).__name__}. Check the SMTP settings.") from ex
    return {"ok": True, "to": to}
