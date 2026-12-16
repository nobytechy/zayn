"""Sync and dashboard API: a PC pairs, sends its signed journal; the owner sees the result.

Journal lines are built here exactly as the add-in signs them, so these tests also pin the
contract between Evidence/JournalStore.cs and app/sync.py.
"""
import base64
import json
import os

import pytest
from fastapi.testclient import TestClient

from app import security

KEY = b"k" * 32


@pytest.fixture()
def client(tmp_path, monkeypatch):
    # ZAYN_TEST_DATABASE_URL=postgresql://… runs every test against PostgreSQL (as in the cloud).
    cloud = os.environ.get("ZAYN_TEST_DATABASE_URL")
    if cloud:
        from app.db import Base, Database
        from sqlalchemy import text
        engine = Database(cloud).engine
        Base.metadata.drop_all(engine)   # each test starts empty
        with engine.begin() as c:
            c.execute(text("DROP TABLE IF EXISTS alembic_version"))
        monkeypatch.setenv("ZAYN_SECRET_KEY", "test-" + "k" * 40)
    monkeypatch.setenv("DATABASE_URL", cloud or f"sqlite:///{tmp_path / 'zayn.db'}")
    monkeypatch.setenv("ZAYN_SECRET_FILE", str(tmp_path / "secret"))
    monkeypatch.setenv("OWNER_PASSWORD", "owner-pass")
    monkeypatch.setenv("ZAYN_FAKE_BRAIN", "1")
    from app.main import app
    with TestClient(app) as c:
        yield c


def owner(client) -> dict:
    token = client.post("/v1/owner/login", json={"password": "owner-pass"}).json()["token"]
    return {"Authorization": f"Bearer {token}"}


def pair(client, branch="Msasa") -> dict:
    code = client.post("/v1/owner/pairing-codes", json={"branch": branch}, headers=owner(client)).json()["code"]
    r = client.post("/v1/pair", json={"code": code, "machine": "MSASA-TILL", "user": "clerk", "version": "0.25.0",
                                      "journal_key": base64.b64encode(KEY).decode()})
    assert r.status_code == 200, r.text
    return {"Authorization": f"Bearer {r.json()['token']}"}


class Journal:
    """Signs lines like the add-in: HMAC(key, previous + '\\n' + line)."""

    def __init__(self, key=KEY):
        self.key, self.prev, self.seq, self.lines = key, security.GENESIS, 0, []

    def add(self, **fields) -> dict:
        self.seq += 1
        line = json.dumps({"seq": self.seq, "at": "2026-12-13T21:00:00.1234567+02:00", **fields}, separators=(",", ":"))
        h = security.sign(self.key, self.prev, line)
        self.prev = h
        entry = {"seq": self.seq, "line": line, "hash": h}
        self.lines.append(entry)
        return entry

    @property
    def epoch(self):
        return self.lines[0]["hash"]


def a_session(j: Journal, level="Alert", workbook="Salaries.xlsx", session="s1"):
    j.add(type="zayn-start", version="0.25.0")
    j.add(type="session-start", session=session, workbookId="wb_" + "a" * 32, workbook=workbook, path="C:\\pay\\" + workbook,
          user="clerk", machine="MSASA-TILL")
    j.add(type="edit", session=session, sheet="Salaries", cell="B5", **{"from": "480", "to": "900"})
    j.add(type="session-end", session=session, level=level, findings=1, newEntries=3, saveStatus="saved",
          report="1 thing to note:\n  ⚠ Gross for \"Nyasha Phiri\": 480 → 900  (+88%)", workbookId="wb_" + "a" * 32)


def test_a_paired_pc_syncs_and_the_owner_sees_it(client):
    pc = pair(client)
    j = Journal()
    a_session(j)

    r = client.post("/v1/sync", json={"epoch": j.epoch, "version": "0.25.0", "entries": j.lines}, headers=pc).json()
    assert r == {"accepted_through": 4, "expected_seq": 5, "problem": None, "latest_version": None}

    o = owner(client)
    overview = client.get("/v1/owner/overview", headers=o).json()
    assert overview["headline"] == "1 alert needs you"
    assert overview["pcs"] == 1 and overview["pcs_online"] == 1
    events = client.get("/v1/owner/events", headers=o).json()
    assert events[0]["title"] == "Salaries.xlsx on MSASA-TILL (Msasa): 1 change to existing data"
    session = client.get(f"/v1/owner/sessions/{events[0]['session_id']}", headers=o).json()
    assert "480 → 900" in session["report"] and session["user"] == "clerk" and session["level"] == "Alert"
    books = client.get("/v1/owner/workbooks", headers=o).json()
    assert books[0]["name"] == "Salaries.xlsx" and books[0]["alerts"] == 1


def test_resending_after_a_dropped_connection_changes_nothing(client):
    pc = pair(client)
    j = Journal()
    a_session(j)
    client.post("/v1/sync", json={"epoch": j.epoch, "entries": j.lines}, headers=pc)
    again = client.post("/v1/sync", json={"epoch": j.epoch, "entries": j.lines}, headers=pc).json()
    assert again["accepted_through"] == 4 and again["problem"] is None
    assert len(client.get("/v1/owner/events", headers=owner(client)).json()) == 1


def test_a_record_changed_after_it_was_sent_is_an_alert(client):
    pc = pair(client)
    j = Journal()
    a_session(j)
    client.post("/v1/sync", json={"epoch": j.epoch, "entries": j.lines}, headers=pc)

    forged = Journal()               # same key, rewritten history: 900 became 500
    forged.add(type="zayn-start", version="0.25.0")
    forged.lines[0]["hash"] = "0" * 64
    r = client.post("/v1/sync", json={"epoch": j.epoch, "entries": [forged.lines[0]]}, headers=pc).json()
    assert "changed after it was sent" in r["problem"]
    titles = [e["title"] for e in client.get("/v1/owner/events", headers=owner(client)).json()]
    assert any("was changed after it was sent" in t for t in titles)


def test_a_forged_signature_is_refused(client):
    pc = pair(client)
    j = Journal(key=b"someone-elses-key-0123456789abcd")
    j.add(type="zayn-start")
    r = client.post("/v1/sync", json={"epoch": j.epoch, "entries": j.lines}, headers=pc).json()
    assert r["accepted_through"] == 0 and "signature" in r["problem"]


def test_a_gap_asks_for_the_missing_entries(client):
    pc = pair(client)
    j = Journal()
    a_session(j)
    r = client.post("/v1/sync", json={"epoch": j.epoch, "entries": j.lines[2:]}, headers=pc).json()
    assert r["accepted_through"] == 0 and r["expected_seq"] == 1


def test_a_restarted_journal_is_an_alert_and_the_old_records_are_kept(client):
    pc = pair(client)
    first = Journal()
    a_session(first)
    client.post("/v1/sync", json={"epoch": first.epoch, "entries": first.lines}, headers=pc)

    second = Journal()               # the PC's journal was wiped: it starts at 1 again
    second.add(type="journal-problem", problem="journal has 0 entries but Zayn had written 4: entries deleted")
    r = client.post("/v1/sync", json={"epoch": second.epoch, "entries": second.lines}, headers=pc).json()
    assert r["accepted_through"] == 1
    titles = [e["title"] for e in client.get("/v1/owner/events", headers=owner(client)).json()]
    assert any("were restarted" in t for t in titles) and any("tampered with" in t for t in titles)


def test_a_pairing_code_works_once(client):
    code = client.post("/v1/owner/pairing-codes", json={}, headers=owner(client)).json()["code"]
    body = {"code": code, "machine": "PC", "user": "u", "version": "1", "journal_key": base64.b64encode(KEY).decode()}
    assert client.post("/v1/pair", json=body).status_code == 200
    assert client.post("/v1/pair", json=body).status_code == 403


def test_nothing_without_the_right_credentials(client):
    assert client.get("/v1/owner/overview").status_code == 401
    assert client.post("/v1/owner/login", json={"password": "wrong"}).status_code == 401
    assert client.post("/v1/sync", json={"epoch": "", "entries": []}, headers={"Authorization": "Bearer nope"}).status_code == 401


def test_a_switched_off_pc_cannot_sync(client):
    pc = pair(client)
    o = owner(client)
    device = client.get("/v1/owner/devices", headers=o).json()[0]
    client.patch(f"/v1/owner/devices/{device['id']}", json={"active": False, "name": "Msasa till"}, headers=o)
    assert client.post("/v1/sync", json={"epoch": "", "entries": []}, headers=pc).status_code == 401


def test_times_keep_their_time_zone(client):
    pc = pair(client)
    j = Journal()
    a_session(j)                      # written at 21:00 Zimbabwe time (+02:00)
    client.post("/v1/sync", json={"epoch": j.epoch, "entries": j.lines}, headers=pc)
    session = client.get("/v1/owner/sessions", headers=owner(client)).json()[0]
    assert session["opened_at"].startswith("2026-12-13T19:00:00")   # = 19:00 UTC


def test_a_report_is_laid_out_with_every_edit_and_its_time(client):
    pc = pair(client)
    j = Journal()
    j.add(type="session-start", session="s9", workbookId="wb_" + "b" * 32, workbook="Zayn_Test_Workbook.xlsx",
          path="C:\\t\\Zayn_Test_Workbook.xlsx", user="user", machine="NOBY")
    j.add(type="edit", session="s9", sheet="Salaries", cell="D4", header="Gross", label="Nyasha Phiri", **{"from": "480", "to": "100"})
    j.add(type="edit", session="s9", sheet="Salaries", cell="D4", **{"from": "100", "to": "120"})   # names only on the first edit
    j.add(type="edit", session="s9", sheet="Sales", cell="C9", **{"from": "", "to": "37"})
    j.add(type="session-end", session="s9", level="Alert", findings=3, newEntries=0, saveStatus="saved", report=(
        "🔴 Zayn_Test_Workbook.xlsx — Alert: look at this now\nOpened 14 Dec 07:40, closed 07:43 · user on NOBY · saved\n\n"
        "3 things to note:\n  ⚠ Gross for \"Nyasha Phiri\": 480 → 100  (-79%)\n  • Qty for \"Borrowdale\": 37 → 40  (+8%)\n"
        "  • Excel closed without Zayn (crash, power cut, or forced closed in Task Manager). Zayn rebuilt this report from its journal.\n"
        "  • Total for \"Tue\": formula =SUM(B2:B9) replaced by typed 1,195  (done through the Zayn chat)\n  … and 2 more\n\n"
        "Also: 0 new entries (normal data entry) · 1 entries typed then removed"))
    client.post("/v1/sync", json={"epoch": j.epoch, "version": "0.25.1", "entries": j.lines}, headers=pc)

    r = client.get("/v1/owner/sessions/s9", headers=owner(client)).json()
    first, second, closed, formula = r["items"]
    assert first == {**first, "high": True, "what": 'Gross for "Nyasha Phiri"', "before": "480", "after": "100", "change": -79, "kind": "changed"}
    assert second["change"] == 8 and not second["high"]
    assert closed["kind"] == "note" and closed["what"] is None
    assert formula == {**formula, "kind": "formula-replaced", "before": "=SUM(B2:B9)", "after": "1,195", "via_zayn": True}
    assert r["items_more"] == 2
    assert r["notes"] == ["0 new entries (normal data entry)", "1 entries typed then removed"]

    edits = [t for t in r["timeline"] if t["type"] == "edit"]
    assert [e["what"] for e in edits] == ['Gross for "Nyasha Phiri"', 'Gross for "Nyasha Phiri"', ""]
    assert [e["kind"] for e in edits] == ["changed", "changed", "added"]
    assert r["timeline"][0]["type"] == "session-start" and r["timeline"][-1]["type"] == "session-end"
    assert r["timeline"][0]["at"].endswith("+00:00") and not r["timeline_more"]


def test_all_alerts_can_be_marked_seen_at_once(client):
    pc = pair(client)
    j = Journal()
    a_session(j)
    client.post("/v1/sync", json={"epoch": j.epoch, "version": "0.25.0", "entries": j.lines}, headers=pc)
    o = owner(client)
    assert client.get("/v1/owner/events?unseen=true", headers=o).json()
    assert client.post("/v1/owner/events/seen", headers=o).json() == {"ok": True}
    assert client.get("/v1/owner/events?unseen=true", headers=o).json() == []


def test_on_the_internet_only_connected_pcs_may_use_the_brain(client, monkeypatch):
    import app.main as main
    from tests.test_brain import SHEET
    question = {"question": "total sales", "sheet": SHEET}
    monkeypatch.setattr(main, "is_cloud", lambda: True)
    assert client.post("/v1/brain", json=question).status_code == 401
    pc = pair(client)
    assert client.post("/v1/brain", json=question, headers=pc).status_code == 200
    monkeypatch.setattr(main, "is_cloud", lambda: False)   # a PC's own backend: no token needed
    assert client.post("/v1/brain", json=question).status_code == 200


def test_the_owner_records_who_signed_the_monitoring_policy(client):
    pc = pair(client)
    j = Journal()
    a_session(j)
    client.post("/v1/sync", json={"epoch": j.epoch, "version": "0.26.0", "entries": j.lines}, headers=pc)
    o = owner(client)
    assert client.get("/v1/owner/sessions/s1", headers=o).json()["policy_signed"] is None
    assert client.get("/v1/owner/staff", headers=o).json()["staff"][0]["signed"] is False

    client.post("/v1/owner/staff/clerk/signoff", json={"signed": True}, headers=o)
    assert client.get("/v1/owner/sessions/s1", headers=o).json()["policy_signed"]   # a date now
    row = client.get("/v1/owner/staff", headers=o).json()["staff"][0]
    assert row["signed"] is True and row["signed_at"]

    client.post("/v1/owner/staff/clerk/signoff", json={"signed": False}, headers=o)   # can be cleared
    assert client.get("/v1/owner/staff", headers=o).json()["staff"][0]["signed"] is False


def test_the_owner_records_decisions_on_an_alert_as_a_history(client):
    pc = pair(client)
    j = Journal()
    a_session(j)
    client.post("/v1/sync", json={"epoch": j.epoch, "version": "0.26.0", "entries": j.lines}, headers=pc)
    o = owner(client)
    alert = client.get("/v1/owner/events", headers=o).json()[0]
    assert alert["outcome"] is None and not alert["seen"]

    url = f"/v1/owner/events/{alert['id']}/notes"
    assert client.post(url, json={"outcome": "note", "note": "  "}, headers=o).status_code == 400
    assert client.post(url, json={"outcome": "approved"}, headers=o).status_code == 422
    client.post(url, json={"outcome": "checking", "note": "Asked Rudo"}, headers=o)
    client.post(url, json={"outcome": "note", "note": "Rudo away until Friday"}, headers=o)
    r = client.post(url, json={"outcome": "explained", "note": "Approved raise"}, headers=o).json()
    assert r["outcome"] == "explained" and [n["outcome"] for n in r["notes"]] == ["checking", "note", "explained"]

    alert = client.get("/v1/owner/events", headers=o).json()[0]
    assert alert["seen"] and alert["outcome"] == "explained"
    report = client.get("/v1/owner/sessions/s1", headers=o).json()
    assert report["alerts"][0]["notes"][0]["note"] == "Asked Rudo"


def test_staff_and_branches_add_up(client):
    pc = pair(client, branch="Msasa")
    j = Journal()
    a_session(j, session="s1")
    a_session(j, session="s2", level="Review", workbook="Stock.xlsx")
    client.post("/v1/sync", json={"epoch": j.epoch, "version": "0.26.0", "entries": j.lines}, headers=pc)
    o = owner(client)

    staff = client.get("/v1/owner/staff", headers=o).json()
    clerk = staff["staff"][0]
    assert (clerk["user"], clerk["sessions"], clerk["alerts"], clerk["reviews"], clerk["workbooks"], clerk["signed"]) == ("clerk", 2, 1, 1, 1, False)
    assert clerk["edits"] == 2 and staff["hours"] == {"from": 7, "to": 22, "days_off": []}

    branch = client.get("/v1/owner/branches", headers=o).json()["branches"][0]
    assert (branch["branch"], branch["sessions"], branch["alerts"], branch["staff"]) == ("Msasa", 2, 1, 1)
    assert len(client.get("/v1/owner/sessions?user=clerk", headers=o).json()) == 2
    assert len(client.get("/v1/owner/sessions?branch=Msasa", headers=o).json()) == 2
    assert client.get("/v1/owner/sessions?branch=Avondale", headers=o).json() == []


def test_the_dashboard_may_delete_and_read_export_names(client):
    """Browsers ask first (CORS preflight): rules are deleted with DELETE, exports send a file name."""
    r = client.options("/v1/owner/rules/1", headers={"Origin": "http://localhost:5173", "Access-Control-Request-Method": "DELETE"})
    assert r.status_code == 200 and "DELETE" in r.headers["access-control-allow-methods"]
    r = client.get("/health", headers={"Origin": "http://localhost:5173"})
    assert "content-disposition" in r.headers.get("access-control-expose-headers", "").lower()
