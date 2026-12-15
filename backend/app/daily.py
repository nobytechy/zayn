"""The daily summary: one email a day at the owner's chosen hour, the whole business at a glance.

Checked every minute by the server's outbox loop: once the owner's local time passes the chosen
hour and today's summary hasn't gone, it's built and put in the outbox (same retries as alerts).
"Sent today" is recorded in the same transaction, so it never goes twice. If the server was asleep
(free hosting) at that hour, the summary goes as soon as it wakes: late, never lost.
"""
from __future__ import annotations

from datetime import datetime, time, timedelta
from html import escape

from sqlalchemy import select
from sqlalchemy.orm import Session

from . import account
from .mailer import GREEN, INK, LINE, MUTED, PORTFOLIO, _zone, dashboard_url
from .models import Device, Event, EventNote, Outbox, WorkSession, now
from .sync import _aware

QUIET_HOURS = 24


def build(s: Session, day: datetime) -> tuple[str, str, str]:
    """(subject, html, text) for the owner's local day containing `day`."""
    zone = _zone()
    local = day.astimezone(zone)
    start = datetime.combine(local.date(), time(0), tzinfo=zone)
    end = start + timedelta(days=1)

    sessions = s.scalars(select(WorkSession).where(WorkSession.opened_at >= start, WorkSession.opened_at < end)).all()
    events = s.scalars(select(Event).where(Event.at >= start, Event.at < end, Event.level.in_(["Alert", "Review"]))
                       .order_by(Event.at)).all()
    decided = {n.event_id for n in s.scalars(select(EventNote).where(EventNote.event_id.in_([e.id for e in events]))).all()} if events else set()
    devices = s.scalars(select(Device).where(Device.active.is_(True)).order_by(Device.name)).all()
    quiet = [d for d in devices if not d.last_seen or now() - _aware(d.last_seen) > timedelta(hours=QUIET_HOURS)]

    alerts = [e for e in events if e.level == "Alert"]
    reviews = [e for e in events if e.level == "Review"]
    changes = sum(w.findings or 0 for w in sessions)
    entries = sum(w.new_entries or 0 for w in sessions)
    open_alerts = [e for e in alerts if not e.seen and e.id not in decided]

    date_text = local.strftime("%a %d %b")
    if alerts:
        headline, color = f"{len(alerts)} alert{'s' if len(alerts) != 1 else ''} today", "#c62828"
    elif reviews:
        headline, color = f"{len(reviews)} to review today", "#a35f00"
    else:
        headline, color = "All clear today", GREEN
    subject = f"Zayn daily summary, {date_text}: {headline}"

    h = escape
    stats = [("Sessions", len(sessions)), ("Alerts", len(alerts)), ("To review", len(reviews)), ("Changes", changes)]
    stat_cells = "".join(
        f'<td align="center" style="padding:14px 4px;border:1px solid {LINE};border-radius:10px;width:25%">'
        f'<div style="font-size:24px;font-weight:700;color:{INK}">{v}</div><div style="font-size:12px;color:{MUTED}">{h(k)}</div></td>'
        for k, v in stats)

    def item(e: Event) -> str:
        link = f"{dashboard_url()}/reports/{e.session_id}" if e.session_id else f"{dashboard_url()}/alerts"
        state = "decided" if e.id in decided else "seen" if e.seen else "new"
        dot = "#c62828" if e.level == "Alert" else "#d98a00"
        return (f'<tr><td style="width:18px;padding:10px 0;vertical-align:top"><div style="width:9px;height:9px;border-radius:50%;'
                f'background:{dot};margin-top:5px"></div></td><td style="padding:8px 0;border-bottom:1px solid {LINE}">'
                f'<a href="{h(link)}" style="color:{INK};font-weight:600;text-decoration:none;font-size:14px">{h(e.title)}</a>'
                f'<div style="color:{MUTED};font-size:12px">{_aware(e.at).astimezone(zone).strftime("%H:%M")} · {state}</div></td></tr>')

    listed = "".join(item(e) for e in (alerts + reviews)[:15])
    more = len(alerts) + len(reviews) - 15
    if more > 0:
        listed += f'<tr><td></td><td style="padding:8px 0;color:{MUTED};font-size:13px">… and {more} more in the dashboard</td></tr>'
    events_html = (f'<tr><td style="padding:22px 28px 0"><div style="font-size:16px;font-weight:700">What needs you</div>'
                   f'<table role="presentation" width="100%" cellpadding="0" cellspacing="0">{listed}</table></td></tr>') if listed else ""
    quiet_html = ""
    if quiet:
        names = ", ".join(d.name + (f" ({d.branch})" if d.branch else "") for d in quiet)
        quiet_html = (f'<tr><td style="padding:16px 28px 0"><div style="background:#fff3df;color:#6d4300;border-radius:10px;'
                      f'padding:12px 14px;font-size:13px"><b>Quiet for over a day:</b> {h(names)}. Off, offline, or Zayn removed?</div></td></tr>')

    html = f"""<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{h(subject)}</title></head>
<body style="margin:0;padding:0;background:#f3f6f4;font-family:'Segoe UI',Roboto,Arial,sans-serif;color:{INK}">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f3f6f4"><tr><td align="center" style="padding:24px 12px">
<table role="presentation" width="600" cellpadding="0" cellspacing="0" style="width:100%;max-width:600px;background:#fff;border:1px solid {LINE};border-radius:14px;overflow:hidden">
  <tr><td style="background:{GREEN};padding:18px 28px;color:#fff"><span style="font-size:20px;font-weight:700">Zayn</span>
    <span style="font-size:13px;color:#cfe2d5;padding-left:8px">Daily summary · {h(date_text)}</span></td></tr>
  <tr><td style="height:5px;background:{color};font-size:0;line-height:0">&nbsp;</td></tr>
  <tr><td style="padding:22px 28px 0"><h1 style="margin:0;font-size:22px;color:{color}">{h(headline)}</h1>
    <div style="color:{MUTED};font-size:14px;margin-top:6px">{len(sessions)} workbook session{'s' if len(sessions) != 1 else ''} · {entries} new entries
    {f' · <b style="color:#c62828">{len(open_alerts)} alert{"s" if len(open_alerts) != 1 else ""} not looked at yet</b>' if open_alerts else ''}</div></td></tr>
  <tr><td style="padding:18px 22px 0"><table role="presentation" width="100%" cellpadding="0" cellspacing="6"><tr>{stat_cells}</tr></table></td></tr>
  {events_html}
  {quiet_html}
  <tr><td style="padding:24px 28px 28px"><a href="{h(dashboard_url())}" style="display:inline-block;background:{GREEN};color:#fff;
    text-decoration:none;font-weight:700;font-size:15px;padding:12px 22px;border-radius:10px">Open the dashboard →</a></td></tr>
</table>
<table role="presentation" width="600" cellpadding="0" cellspacing="0" style="width:100%;max-width:600px"><tr><td style="padding:16px 8px;color:{MUTED};font-size:12px;text-align:center;line-height:1.6">
  You get this because the daily summary is on (Dashboard → Settings).<br>
  Powered by <a href="{PORTFOLIO}" style="color:{GREEN};font-weight:600;text-decoration:none">Noby Tebulo</a></td></tr></table>
</td></tr></table></body></html>"""

    text = "\n".join([
        f"Zayn daily summary, {date_text}: {headline}", "",
        f"Sessions: {len(sessions)}  ·  Alerts: {len(alerts)}  ·  To review: {len(reviews)}  ·  Changes: {changes}  ·  New entries: {entries}",
        *([""] + [f"- {e.level}: {e.title}" for e in (alerts + reviews)[:15]] if events else []),
        *(["", "Quiet for over a day: " + ", ".join(d.name for d in quiet)] if quiet else []),
        "", f"Open the dashboard: {dashboard_url()}", "", f"Powered by Noby Tebulo — {PORTFOLIO}",
    ])
    return subject, html, text


def due(s: Session, at: datetime | None = None) -> bool:
    if not account.get(s, "daily_summary", False) or not account.get(s, "email", ""):
        return False
    local = (at or now()).astimezone(_zone())
    return local.hour >= int(account.get(s, "daily_hour", 19)) and account.get(s, "daily_last", "") != local.date().isoformat()


def queue_if_due(database, at: datetime | None = None) -> bool:
    """Called every minute. True when today's summary was queued."""
    with database.sessions() as s:
        if not due(s, at):
            return False
        when = at or now()
        subject, html, text = build(s, when)
        s.add(Outbox(to=account.get(s, "email"), subject=subject, html=html, text=text))
        account.put(s, "daily_last", when.astimezone(_zone()).date().isoformat())
        s.commit()
        return True
