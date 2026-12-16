"""Fills the owner's dashboard with a realistic week, so you can see it before connecting real PCs.

It does exactly what a real PC does: asks for a pairing code (as the owner), pairs three PCs,
writes signed journal entries the way the add-in signs them, and syncs them. FICTIONAL data only.

Run with the backend running (OWNER_PIN set):
    python tools/demo_sync.py --password YOUR_PIN
"""
from __future__ import annotations

import argparse
import base64
import hashlib
import hmac
import json
import secrets
import uuid
from datetime import datetime, timedelta, timezone

import httpx

GENESIS = "ZAYN-JOURNAL-GENESIS-v1"
HARARE = timezone(timedelta(hours=2))


class Pc:
    def __init__(self, name: str, user: str):
        self.name, self.user = name, user
        self.key = secrets.token_bytes(32)
        self.prev, self.seq, self.lines = GENESIS, 0, []

    def write(self, at: datetime, **fields) -> None:
        self.seq += 1
        line = json.dumps({"seq": self.seq, "at": at.isoformat(), **fields}, ensure_ascii=False, separators=(",", ":"))
        signature = hmac.new(self.key, (self.prev + "\n" + line).encode(), hashlib.sha256).hexdigest()
        self.prev = signature
        self.lines.append({"seq": self.seq, "line": line, "hash": signature})

    def session(self, at: datetime, workbook: str, book_id: str, level: str, findings: int, entries: int, report: str,
                minutes: int = 40, recovered: bool = False, saved: str = "saved", edits: list | None = None,
                still_open: bool = False) -> None:
        """edits: (minutes after opening, sheet, cell, header, row label, before, after), as the add-in journals them."""
        sid = uuid.uuid4().hex
        self.write(at, type="session-start", session=sid, workbookId=book_id, workbook=workbook,
                   path=f"C:\\Hollies\\{workbook}", user=self.user, machine=self.name)
        named = set()
        for minute, sheet, cell, header, label, before, after in edits or []:
            first = (sheet, cell) not in named
            named.add((sheet, cell))
            self.write(at + timedelta(minutes=minute), type="edit", session=sid, sheet=sheet, cell=cell,
                       **{"from": before, "to": after}, **({"header": header, "label": label} if first else {}))
        if still_open:
            return
        end = at + timedelta(minutes=minutes)
        self.write(end, type="session-end", session=sid, level=level, findings=findings, newEntries=entries,
                   saveStatus=saved, report=report, workbookId=book_id, **({"recovered": True} if recovered else {}))


def book() -> str:
    return "wb_" + uuid.uuid4().hex


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--url", default="http://127.0.0.1:8765")
    parser.add_argument("--password", required=True)
    args = parser.parse_args()
    api = httpx.Client(base_url=args.url, timeout=30)

    token = api.post("/v1/owner/login", json={"password": args.password})
    token.raise_for_status()
    owner = {"Authorization": f"Bearer {token.json()['token']}"}

    now = datetime.now(HARARE).replace(second=0, microsecond=0)
    def day(n: int, h: int, m: int = 0) -> datetime:
        """n days ago at h:m; never in the future (just after midnight, "today 09:00" hasn't happened yet)."""
        at = (now - timedelta(days=n)).replace(hour=h, minute=m)
        return at - timedelta(days=1) if at > now else at
    sales, salaries, stock, till = book(), book(), book(), book()

    msasa, cbd, avondale = Pc("MSASA-TILL", "rudo"), Pc("CBD-OFFICE", "tendai"), Pc("AVONDALE-BAR", "chipo")
    for pc in (msasa, cbd, avondale):
        pc.write(day(6, 7), type="zayn-start", version="0.26.0")

    for n in range(6, -1, -1):
        msasa.session(day(n, 8), "Msasa daily sales.xlsx", sales, "Info", 0, 18 + n,
                      f"🟢 Msasa daily sales.xlsx — Nothing to report\nAlso: {18 + n} new entries (normal data entry)")
        avondale.session(day(n, 9), "Avondale stock.xlsx", stock, "Info", 0, 12,
                         "🟢 Avondale stock.xlsx — Nothing to report\nAlso: 12 new entries (normal data entry)")

    cbd.session(day(4, 16), "Salaries Dec.xlsx", salaries, "Alert", 2, 0, edits=[
                    (6, "Salaries", "D7", "Gross", "Nyasha Phiri", "480", "650"),
                    (7, "Salaries", "D7", "Gross", "Nyasha Phiri", "650", "900"),
                    (12, "Salaries", "F7", "Deductions", "Nyasha Phiri", "45", ""),
                    (31, "Salaries", "H2", "", "", "", "checked")],
                report=
                ("🔴 Salaries Dec.xlsx — Alert: look at this now\nOpened 16:00, closed 16:40 · tendai on CBD-OFFICE · saved\n\n"
                "2 things to note:\n  ⚠ Gross for \"Nyasha Phiri\": 480 → 900  (+88%)\n  • Deductions for \"Nyasha Phiri\": 45 → (deleted)\n\n"
                "Also: 0 new entries (normal data entry)"))
    msasa.session(day(2, 22, 30), "Till totals.xlsx", till, "Alert", 1, 2, edits=[
                      (4, "Week", "B10", "Tue", "Total", "=SUM(B2:B9)", "1,195"),
                      (9, "Week", "B11", "Wed", "Total", "", "1,340"),
                      (9, "Week", "C11", "Wed", "Card", "", "410")],
                  report="🔴 Till totals.xlsx — Alert: look at this now\nOpened 22:30, closed 23:10 · rudo on MSASA-TILL · saved\n\n"
                  "1 thing to note:\n  ⚠ Total for \"Tue\": formula =SUM(B2:B9) replaced by typed 1,195\n\n"
                  "Also: 2 new entries (normal data entry)")
    avondale.session(day(1, 18), "Avondale stock.xlsx", stock, "Review", 2, 4, edits=[
                         (3, "Stock", "E14", "Closing", "Whisky (bottle)", "12", "9"),
                         (5, "Stock", "C22", "Opening", "Gin (bottle)", "", "6")],
                     report="🟠 Avondale stock.xlsx — Review recommended\nOpened 18:00, closed 18:20 · chipo on AVONDALE-BAR · saved\n\n"
                     "2 things to note:\n  • Saved as a new file: Avondale stock.xlsx → Avondale stock (2).xlsx (the original keeps the old contents)\n"
                     "  • Closing for \"Whisky (bottle)\": 12 → 9  (-25%)\n\nAlso: 4 new entries (normal data entry)")
    cbd.session(day(0, 7, 45), "Cash banked.xlsx", book(), "Review", 1, 3,
                "🟠 Cash banked.xlsx — Review recommended\n\n1 thing to note:\n"
                "  ⚠ Excel closed without Zayn (crash, power cut, or forced closed in Task Manager). Zayn rebuilt this report from its journal.\n\n"
                "Also: 3 new entries (normal data entry)", recovered=True, saved="NOT saved (Excel closed abnormally)")

    # A workbook open right now: its edits show while it's still open.
    avondale.session(now - timedelta(minutes=25), "Avondale cash-up.xlsx", book(), "Info", 0, 0, still_open=True, edits=[
        (2, "Cash", "C4", "Cash", "Fri 11 Dec", "", "1,240"),
        (6, "Cash", "C5", "Cash", "Sat 12 Dec", "", "1,615"),
        (14, "Cash", "C4", "Cash", "Fri 11 Dec", "1,240", "1,195")], report="")

    branches = {"MSASA-TILL": "Msasa", "CBD-OFFICE": "CBD", "AVONDALE-BAR": "Avondale"}
    for pc in (msasa, cbd, avondale):
        code = api.post("/v1/owner/pairing-codes", json={"branch": branches[pc.name]}, headers=owner).json()["code"]
        paired = api.post("/v1/pair", json={"code": code, "machine": pc.name, "user": pc.user, "version": "0.25.0",
                                            "journal_key": base64.b64encode(pc.key).decode()})
        paired.raise_for_status()
        device = {"Authorization": f"Bearer {paired.json()['token']}"}
        answer = api.post("/v1/sync", json={"epoch": pc.lines[0]["hash"], "version": "0.26.0", "user": pc.user,
                                            "machine": pc.name, "health": {"ok": True, "last_error": "", "updated_to": ""},
                                            "entries": pc.lines}, headers=device).json()
        print(f"{pc.name}: {answer['accepted_through']} records synced" + (f" (problem: {answer['problem']})" if answer["problem"] else ""))

    for name in ("rudo", "tendai"):   # signed the policy; chipo hasn't yet, so the dashboard flags it
        api.post(f"/v1/owner/staff/{name}/signoff", json={"signed": True}, headers=owner)
    print("Done. Open the dashboard and log in.")


if __name__ == "__main__":
    main()
