"""Exports for HR, auditors and the owner's own files: reports to Excel, one report to PDF.

Excel (openpyxl): real dates in the owner's time zone, frozen headers, filters, sensible widths.
PDF (reportlab, built-in Helvetica, so nothing to install on the server): a printable record with
the facts, findings, the owner's rules and decisions, and every edit with its time.

Everything comes from the stored, signature-checked records; nothing is recomputed from memory.
Values from PCs are written as text (Excel never runs them as formulas: see _cell).
"""
from __future__ import annotations

import io
from datetime import datetime

from fastapi import APIRouter, Depends
from fastapi.responses import StreamingResponse
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from sqlalchemy import select
from sqlalchemy.orm import Session

from .account import owner
from .mailer import PORTFOLIO, _zone
from .models import Event, JournalEntry, WorkSession, now
from .owner import OUTCOMES, _notes, session as one_session, sessions as list_sessions
from .reports import timeline
from .sync import _aware, db

router = APIRouter(prefix="/v1/owner/export")

GREEN = "185C37"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MAX_EDIT_ROWS = 50_000


def _local(iso_or_dt) -> datetime | None:
    """A naive local datetime: Excel has no time zones, so dates are shown as the owner reads them."""
    if not iso_or_dt:
        return None
    at = datetime.fromisoformat(iso_or_dt) if isinstance(iso_or_dt, str) else _aware(iso_or_dt)
    return at.astimezone(_zone()).replace(tzinfo=None)


def _cell(value):
    """Text from a PC that starts like a formula (= + - @) is stored as text, never run by Excel."""
    if isinstance(value, str) and value[:1] in ("=", "+", "-", "@") and not _is_number(value):
        return "'" + value
    return value


def _is_number(text: str) -> bool:
    try:
        float(text.replace(",", ""))
        return True
    except ValueError:
        return False


def _sheet(wb: Workbook, title: str, headers: list[str], rows: list[list], widths: list[int], first: bool = False):
    ws = wb.active if first else wb.create_sheet()
    ws.title = title
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=GREEN)
        cell.alignment = Alignment(vertical="center")
    for row in rows:
        ws.append([_cell(v) for v in row])
    for i, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width
        for cell in ws.iter_cols(min_col=i, max_col=i, min_row=2):
            for c in cell:
                if isinstance(c.value, datetime):
                    c.number_format = "dd mmm yyyy hh:mm"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    return ws


def _xlsx(wb: Workbook, name: str) -> StreamingResponse:
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return StreamingResponse(buffer, media_type=XLSX, headers={"Content-Disposition": f'attachment; filename="{name}"'})


def _decisions_rows(s: Session, session_ids: list[str]) -> list[list]:
    events = s.scalars(select(Event).where(Event.session_id.in_(session_ids))).all() if session_ids else []
    notes = _notes(s, [e.id for e in events])
    rows = []
    for e in events:
        for n in notes.get(e.id, []):
            rows.append([_local(n["at"]), e.title, OUTCOMES.get(n["outcome"], n["outcome"]), n["note"]])
    return sorted(rows, key=lambda r: r[0] or datetime.min)


def _edit_rows(s: Session, sessions: list[WorkSession]) -> list[list]:
    rows: list[list] = []
    names = {w.id: w.workbook for w in sessions}
    for w in sessions:
        entries = s.scalars(select(JournalEntry).where(JournalEntry.session == w.id, JournalEntry.device_id == w.device_id)
                            .order_by(JournalEntry.epoch, JournalEntry.seq)).all()
        for t in timeline(list(entries)):
            if t["type"] != "edit":
                continue
            rows.append([_local(t["at"]), names[w.id], w.user, f'{t["sheet"]}!{t["cell"]}', t["what"],
                         t["before"], t["after"], t["kind"].capitalize(), "Yes" if t.get("via_zayn") else ""])
            if len(rows) >= MAX_EDIT_ROWS:
                return rows
    return rows


@router.get("/reports.xlsx", dependencies=[Depends(owner)])
def reports_xlsx(level: str | None = None, device: str | None = None, workbook_id: str | None = None, days: int = 30,
                 q: str = "", user: str | None = None, branch: str | None = None, s: Session = Depends(db)):
    """The reports list as filtered on the dashboard, with every edit and decision."""
    listed = list_sessions(level=level, device=device, workbook_id=workbook_id, days=days, q=q, user=user, branch=branch, s=s)
    ids = [r["id"] for r in listed]
    stored = {w.id: w for w in s.scalars(select(WorkSession).where(WorkSession.id.in_(ids))).all()} if ids else {}
    wb = Workbook()
    _sheet(wb, "Reports",
           ["Opened", "Closed", "Workbook", "PC", "Branch", "Windows user", "Result", "Changes", "New entries", "Saved", "Rules found"],
           [[_local(r["opened_at"]), _local(r["closed_at"]), r["workbook"], r["pc"], r["branch"], r["user"],
             {"Info": "All good", "Open": "Still open"}.get(r["level"], r["level"]), r["findings"], r["new_entries"], r["save_status"],
             len(stored[r["id"]].rule_hits or []) if r["id"] in stored else 0] for r in listed],
           [18, 18, 34, 16, 14, 16, 11, 10, 12, 22, 12], first=True)
    _sheet(wb, "Every edit", ["When", "Workbook", "Windows user", "Cell", "What", "Before", "After", "Kind", "Via Zayn chat"],
           _edit_rows(s, [stored[i] for i in ids if i in stored]), [18, 30, 16, 14, 34, 16, 16, 10, 12])
    _sheet(wb, "Your decisions", ["When", "Alert", "Decision", "Note"], _decisions_rows(s, ids), [18, 60, 16, 60])
    stamp = _local(now()).strftime("%Y-%m-%d")
    return _xlsx(wb, f"Zayn reports {stamp}.xlsx")


@router.get("/reports/{session_id}.xlsx", dependencies=[Depends(owner)])
def report_xlsx(session_id: str, s: Session = Depends(db)):
    r = one_session(session_id, s)
    wb = Workbook()
    facts = [["Workbook", r["workbook"]], ["File", r["path"]], ["Result", r["level"]], ["Opened", _local(r["opened_at"])],
             ["Closed", _local(r["closed_at"]) or "Still open"], ["Windows user", r["user"]],
             ["PC", f'{r["pc"]}{" · " + r["branch"] if r["branch"] else ""}'], ["Saved", r["save_status"]],
             ["Told about Zayn", _local(r["staff_told"]["at"]) if r["staff_told"] else "Not recorded"]]
    facts += [["Note", i["text"]] for i in r["items"]]
    facts += [["Your rule", f'{h["rule"]} ({h["count"]})'] for h in r["rule_hits"]]
    _sheet(wb, "Report", ["", ""], facts, [22, 90], first=True)
    stored = s.get(WorkSession, session_id)
    _sheet(wb, "Every edit", ["When", "Workbook", "Windows user", "Cell", "What", "Before", "After", "Kind", "Via Zayn chat"],
           _edit_rows(s, [stored]), [18, 30, 16, 14, 34, 16, 16, 10, 12])
    _sheet(wb, "Your decisions", ["When", "Alert", "Decision", "Note"], _decisions_rows(s, [session_id]), [18, 60, 16, 60])
    return _xlsx(wb, f"Zayn report {_safe(r['workbook'])}.xlsx")


def _safe(name: str) -> str:
    keep = "".join(c for c in (name or "workbook") if c.isalnum() or c in " ._-")
    return (keep.rsplit(".", 1)[0] if "." in keep else keep).strip()[:60] or "workbook"


# ───────────────────────────── PDF ─────────────────────────────

def _ascii(text) -> str:
    """Helvetica has no arrows: write them plainly. Other characters it lacks become '?'."""
    t = str(text if text is not None else "").replace("→", "->").replace("…", "...").replace("—", "-").replace("·", "-")
    return t.encode("cp1252", "replace").decode("cp1252")


@router.get("/reports/{session_id}.pdf", dependencies=[Depends(owner)])
def report_pdf(session_id: str, s: Session = Depends(db)):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    from xml.sax.saxutils import escape

    r = one_session(session_id, s)
    green, line, muted = colors.HexColor("#185C37"), colors.HexColor("#E1E8E3"), colors.HexColor("#617068")
    level_color = {"Alert": "#C62828", "Review": "#A35F00"}.get(r["level"], "#217346")
    base = getSampleStyleSheet()
    body = ParagraphStyle("b", parent=base["BodyText"], fontName="Helvetica", fontSize=9.5, leading=13)
    small = ParagraphStyle("s", parent=body, fontSize=8, leading=10, textColor=muted)
    h1 = ParagraphStyle("h1", parent=body, fontName="Helvetica-Bold", fontSize=17, leading=21, spaceAfter=2)
    h2 = ParagraphStyle("h2", parent=body, fontName="Helvetica-Bold", fontSize=11.5, leading=15, spaceBefore=12, spaceAfter=6, textColor=green)
    P = lambda text, style=body: Paragraph(escape(_ascii(text)), style)   # noqa: E731

    def when(iso):
        return _local(iso).strftime("%a %d %b %Y, %H:%M") if iso else "Still open"

    story = [
        P(r["workbook"], h1),
        Paragraph(f'<font color="{level_color}"><b>{escape({"Alert": "Alert: look at this now", "Review": "Review: worth a look", "Info": "All good: nothing to report", "Open": "Still open"}.get(r["level"], r["level"]))}</b></font>', body),
        Spacer(1, 6),
    ]
    facts = [["Opened", when(r["opened_at"])], ["Closed", when(r["closed_at"])], ["Windows user", r["user"] or "-"],
             ["PC", f'{r["pc"]}{" - " + r["branch"] if r["branch"] else ""}'], ["Saved", (r["save_status"] or "-").capitalize()],
             ["Told about Zayn", when(r["staff_told"]["at"]) if r["staff_told"] else "Not recorded"], ["File", r["path"] or "-"]]
    t = Table([[P(k, small), P(v)] for k, v in facts], colWidths=[34 * mm, 140 * mm])
    t.setStyle(TableStyle([("LINEBELOW", (0, 0), (-1, -1), 0.5, line), ("VALIGN", (0, 0), (-1, -1), "TOP"),
                           ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
    story.append(t)
    if r["recovered"]:
        story += [Spacer(1, 6), P("Excel closed without Zayn (crash, power cut, or forced closed). Zayn rebuilt this report from its signed records.", small)]

    if r["items"]:
        story.append(P(f'{len(r["items"]) + r["items_more"]} things to note', h2))
        for i in r["items"]:
            if i["what"]:
                change = f' ({i["change"]:+d}%)' if i["change"] is not None else ""
                text = f'{"[!] " if i["high"] else ""}{i["what"]}: {i["before"] or "empty"} -> {i["after"] or "deleted"}{change}'
            else:
                text = i["text"]
            story.append(P("- " + text))
        if r["items_more"]:
            story.append(P(f'... and {r["items_more"]} more (every edit is listed below)', small))
    if r["rule_hits"]:
        story.append(P("Your rules found", h2))
        for hit in r["rule_hits"]:
            story.append(P(f'{hit["rule"]} ({hit["count"]})'))
            story += [P("   - " + x, small) for x in hit["examples"]]
    decisions = [n for a in r["alerts"] for n in a["notes"]]
    if decisions:
        story.append(P("Your decisions", h2))
        for n in decisions:
            story.append(P(f'{when(n["at"])}  {OUTCOMES.get(n["outcome"], n["outcome"])}{": " + n["note"] if n["note"] else ""}'))

    edits = [x for x in r["timeline"] if x["type"] == "edit"]
    story.append(P(f"Every edit ({len(edits)}{'+' if r['timeline_more'] else ''})", h2))
    if edits:
        rows = [[P(h, small) for h in ("Time", "Cell", "What", "Before", "After", "Kind")]]
        for x in edits:
            rows.append([P(_local(x["at"]).strftime("%H:%M:%S")), P(f'{x["sheet"]}!{x["cell"]}', small), P(x["what"] or "-"),
                         P(x["before"] or "-"), P(x["after"] or "-"), P(x["kind"].capitalize(), small)])
        t = Table(rows, colWidths=[18 * mm, 26 * mm, 52 * mm, 28 * mm, 28 * mm, 20 * mm], repeatRows=1)
        t.setStyle(TableStyle([("LINEBELOW", (0, 0), (-1, -1), 0.4, line), ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#F3F6F4")),
                               ("VALIGN", (0, 0), (-1, -1), "TOP"), ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]))
        story.append(t)
    else:
        story.append(P("No edits were recorded for this session.", small))

    generated = _local(now()).strftime("%d %b %Y %H:%M")

    def frame(canvas, doc):
        canvas.saveState()
        w, h = A4
        canvas.setFillColor(green)
        canvas.rect(0, h - 14 * mm, w, 14 * mm, stroke=0, fill=1)
        canvas.setFillColor(colors.white)
        canvas.setFont("Helvetica-Bold", 13)
        canvas.drawString(18 * mm, h - 9.3 * mm, "Zayn")
        canvas.setFont("Helvetica", 9)
        canvas.drawString(32 * mm, h - 9.3 * mm, "Workbook report")
        canvas.setFillColor(colors.HexColor(level_color))
        canvas.rect(0, h - 15.5 * mm, w, 1.5 * mm, stroke=0, fill=1)
        canvas.setFillColor(muted)
        canvas.setFont("Helvetica", 7.5)
        canvas.drawString(18 * mm, 10 * mm, f"Made {generated} from Zayn's signed records. Powered by Noby Tebulo ({PORTFOLIO.removeprefix('https://')})")
        canvas.drawRightString(w - 18 * mm, 10 * mm, f"Page {doc.page}")
        canvas.restoreState()

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, topMargin=24 * mm, bottomMargin=18 * mm, leftMargin=18 * mm, rightMargin=18 * mm,
                            title=f"Zayn report: {r['workbook']}", author="Zayn")
    doc.build(story, onFirstPage=frame, onLaterPages=frame)
    buffer.seek(0)
    return StreamingResponse(buffer, media_type="application/pdf",
                             headers={"Content-Disposition": f'attachment; filename="Zayn report {_safe(r["workbook"])}.pdf"'})
