"""Reports made presentable: the add-in sends each report as text (SessionReport.ToText).

The text stays the record. Here it is also split into parts that the dashboard and the emails
lay out, and the session's journal entries become a timeline of every edit with its time.
Anything that can't be split is shown as it is.
"""
from __future__ import annotations

import json
import re

from .models import JournalEntry
from .sync import _aware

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
                        "what": _what(header, label), "header": header, "before": before, "after": after,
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
