"""What the owner's dashboard is built from.

- Device: one Excel PC, paired with a one-time code the owner created. Holds the PC's journal
  key (to re-check every signature) and the last journal entry received (the cloud anchor).
- JournalEntry: every line of every PC's journal, exactly as signed on the PC.
- WorkSession: a workbook opened on a PC (from the journal's session-start), ended by its report.
- Event: what the owner should see: alerts and reviews from reports, and problems Zayn found
  with the journal itself (a gap, a rewrite, a restarted chain).
"""
from __future__ import annotations

from datetime import datetime, timezone

from sqlalchemy import Boolean, DateTime, ForeignKey, Integer, JSON, LargeBinary, String, Text, UniqueConstraint
from sqlalchemy.orm import Mapped, mapped_column

from .db import Base


def now() -> datetime:
    return datetime.now(timezone.utc)


class PairingCode(Base):
    __tablename__ = "pairing_codes"
    code: Mapped[str] = mapped_column(String(16), primary_key=True)
    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=now)
    expires_at: Mapped[datetime] = mapped_column(DateTime(timezone=True))
    branch: Mapped[str] = mapped_column(String(100), default="")
    used_by: Mapped[str | None] = mapped_column(String(40), nullable=True)


class Device(Base):
    __tablename__ = "devices"
    id: Mapped[str] = mapped_column(String(40), primary_key=True)
    token_hash: Mapped[str] = mapped_column(String(64), unique=True)
    journal_key: Mapped[str] = mapped_column(String(100))          # base64; verifies signatures
    name: Mapped[str] = mapped_column(String(100), default="")
    branch: Mapped[str] = mapped_column(String(100), default="")
    machine: Mapped[str] = mapped_column(String(100), default="")
    user: Mapped[str] = mapped_column(String(100), default="")
    version: Mapped[str] = mapped_column(String(30), default="")
    active: Mapped[bool] = mapped_column(Boolean, default=True)
    paired_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=now)
    last_seen: Mapped[datetime | None] = mapped_column(DateTime(timezone=True), nullable=True)
    epoch: Mapped[str] = mapped_column(String(64), default="")      # signature of the chain's first entry
    head_seq: Mapped[int] = mapped_column(Integer, default=0)
    head_hash: Mapped[str] = mapped_column(String(64), default="")
    health: Mapped[dict | None] = mapped_column(JSON, nullable=True)   # last self-report: ok, last error
    updated_to: Mapped[str] = mapped_column(String(30), default="")    # version an update was staged for


class JournalEntry(Base):
    __tablename__ = "journal_entries"
    __table_args__ = (UniqueConstraint("device_id", "epoch", "seq"),)
    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    device_id: Mapped[str] = mapped_column(ForeignKey("devices.id"), index=True)
    epoch: Mapped[str] = mapped_column(String(64))
    seq: Mapped[int] = mapped_column(Integer)
    at: Mapped[datetime] = mapped_column(DateTime(timezone=True))
    type: Mapped[str] = mapped_column(String(40))
    session: Mapped[str | None] = mapped_column(String(40), nullable=True, index=True)
    line: Mapped[str] = mapped_column(Text)                          # exactly as signed
    hash: Mapped[str] = mapped_column(String(64))
    received_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=now)


class WorkSession(Base):
    __tablename__ = "work_sessions"
    id: Mapped[str] = mapped_column(String(40), primary_key=True)    # the journal's session id
    device_id: Mapped[str] = mapped_column(ForeignKey("devices.id"), index=True)
    workbook: Mapped[str] = mapped_column(String(260), default="")
    workbook_id: Mapped[str] = mapped_column(String(40), default="", index=True)
    path: Mapped[str] = mapped_column(String(500), default="")
    user: Mapped[str] = mapped_column(String(100), default="")
    machine: Mapped[str] = mapped_column(String(100), default="")
    opened_at: Mapped[datetime] = mapped_column(DateTime(timezone=True))
    closed_at: Mapped[datetime | None] = mapped_column(DateTime(timezone=True), nullable=True)
    level: Mapped[str | None] = mapped_column(String(10), nullable=True)   # Info / Review / Alert
    findings: Mapped[int] = mapped_column(Integer, default=0)
    new_entries: Mapped[int] = mapped_column(Integer, default=0)
    save_status: Mapped[str] = mapped_column(String(80), default="")
    recovered: Mapped[bool] = mapped_column(Boolean, default=False)
    viewed_only: Mapped[bool] = mapped_column(Boolean, default=False)
    report: Mapped[str] = mapped_column(Text, default="")
    rule_hits: Mapped[list | None] = mapped_column(JSON, nullable=True)   # what the owner's rules found


class Event(Base):
    __tablename__ = "events"
    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    device_id: Mapped[str] = mapped_column(ForeignKey("devices.id"), index=True)
    at: Mapped[datetime] = mapped_column(DateTime(timezone=True), index=True)
    level: Mapped[str] = mapped_column(String(10))                   # Alert / Review / Info
    kind: Mapped[str] = mapped_column(String(30))                    # report / journal / device
    title: Mapped[str] = mapped_column(String(300))
    detail: Mapped[str] = mapped_column(Text, default="")
    session_id: Mapped[str | None] = mapped_column(String(40), nullable=True)
    seen: Mapped[bool] = mapped_column(Boolean, default=False)
    data: Mapped[dict] = mapped_column(JSON, default=dict)


class Setting(Base):
    """The owner's settings, one row per key: the PIN's hash, sign-in lockout, email choices."""
    __tablename__ = "settings"
    key: Mapped[str] = mapped_column(String(60), primary_key=True)
    value: Mapped[dict] = mapped_column(JSON, default=dict)


class Outbox(Base):
    """Messages to send (email now, WhatsApp later). Written in the same transaction as the alert
    they're about, so a crash or a mail server that's down never loses one: it's retried."""
    __tablename__ = "outbox"
    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=now)
    channel: Mapped[str] = mapped_column(String(20), default="email")
    to: Mapped[str] = mapped_column(String(300))
    subject: Mapped[str] = mapped_column(String(300))
    html: Mapped[str] = mapped_column(Text)
    text: Mapped[str] = mapped_column(Text)
    status: Mapped[str] = mapped_column(String(10), default="pending", index=True)   # pending / sent / failed
    attempts: Mapped[int] = mapped_column(Integer, default=0)
    next_try: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=now)
    last_error: Mapped[str] = mapped_column(String(500), default="")
    sent_at: Mapped[datetime | None] = mapped_column(DateTime(timezone=True), nullable=True)
    event_id: Mapped[int | None] = mapped_column(Integer, nullable=True)


class StaffNotice(Base):
    """A Windows user on a PC clicked "I understand" on Zayn's notice that it records changes.
    Proof that staff were told, for each wording (version) of the notice."""
    __tablename__ = "staff_notices"
    __table_args__ = (UniqueConstraint("device_id", "user", "version"),)
    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    device_id: Mapped[str] = mapped_column(String(40), index=True)
    user: Mapped[str] = mapped_column(String(120))
    version: Mapped[int] = mapped_column(Integer)
    acknowledged_at: Mapped[datetime] = mapped_column(DateTime(timezone=True))


class EventNote(Base):
    """The owner's decision on an alert, with a note: a history, never overwritten
    ("Being checked" on Monday, "Explained: approved raise" on Tuesday)."""
    __tablename__ = "event_notes"
    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    event_id: Mapped[int] = mapped_column(ForeignKey("events.id"), index=True)
    at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=now)
    outcome: Mapped[str] = mapped_column(String(20))      # explained / checking / fixed / note
    note: Mapped[str] = mapped_column(Text, default="")


class Rule(Base):
    """One of the owner's rules, checked against every workbook report as it arrives.

    kind "column":  any change to existing figures in a column (e.g. Gross).
    kind "percent": a number changed by more than `percent` % (optionally only in `column`).
    kind "hours":   any edit outside from_hour..to_hour, or on a day off (owner's time zone).
    `workbook` limits a rule to workbooks whose name contains it; empty = every workbook.
    """
    __tablename__ = "rules"
    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    kind: Mapped[str] = mapped_column(String(10))
    column: Mapped[str] = mapped_column(String(120), default="")
    workbook: Mapped[str] = mapped_column(String(200), default="")
    percent: Mapped[int] = mapped_column(Integer, default=0)
    from_hour: Mapped[int] = mapped_column(Integer, default=7)
    to_hour: Mapped[int] = mapped_column(Integer, default=22)
    days_off: Mapped[list] = mapped_column(JSON, default=list)      # 0 = Monday … 6 = Sunday
    level: Mapped[str] = mapped_column(String(10), default="Alert")
    active: Mapped[bool] = mapped_column(Boolean, default=True)
    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=now)


class PolicySignoff(Base):
    """The owner recorded that a staff member signed the device/monitoring policy.
    Keyed by the Windows account name, so it follows the person across PCs and branches."""
    __tablename__ = "policy_signoffs"
    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    user: Mapped[str] = mapped_column(String(120), unique=True)
    signed_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=now)
    recorded_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=now)


class Release(Base):
    """A build of the add-in the owner uploaded, for PCs to update themselves to. Only a few are
    kept; the newest by uploaded_at is "latest". The bytes live in the database so they survive a
    free-host restart (which wipes the disk)."""
    __tablename__ = "releases"
    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    version: Mapped[str] = mapped_column(String(30), unique=True)
    sha256: Mapped[str] = mapped_column(String(64))
    size: Mapped[int] = mapped_column(Integer)
    notes: Mapped[str] = mapped_column(Text, default="")
    filename: Mapped[str] = mapped_column(String(120), default="Zayn-AddIn64-packed.xll")
    data: Mapped[bytes] = mapped_column(LargeBinary)
    uploaded_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=now)
