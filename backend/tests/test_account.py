"""Owner PIN, lockout, settings, and alert emails."""
import pytest

from app import mailer
from tests.test_sync import Journal, a_session, client, pair  # noqa: F401  (fixture)


@pytest.fixture()
def pin_client(client, monkeypatch):
    monkeypatch.setenv("OWNER_PIN", "4821")
    return client


def sign_in(c, pin="4821"):
    return c.post("/v1/owner/login", json={"pin": pin})


def auth(c, pin="4821"):
    return {"Authorization": f"Bearer {sign_in(c, pin).json()['token']}"}


def test_the_first_pin_comes_from_the_environment_until_the_owner_chooses_one(pin_client):
    r = sign_in(pin_client).json()
    assert r["must_set_pin"] is True
    headers = {"Authorization": f"Bearer {r['token']}"}
    assert pin_client.get("/v1/owner/overview", headers=headers).status_code == 200


def test_wrong_pins_count_down_then_lock(pin_client):
    assert sign_in(pin_client, "0000").json()["detail"] == "Wrong PIN. 4 tries left."
    for _ in range(3):
        sign_in(pin_client, "0000")
    locked = sign_in(pin_client, "0000")
    assert locked.status_code == 429 and "15 minutes" in locked.json()["detail"]
    # Even the right PIN waits until the lock ends: guessing can't continue.
    assert sign_in(pin_client).status_code == 429


def test_changing_the_pin_signs_out_everywhere_else(pin_client):
    old = auth(pin_client)
    assert pin_client.post("/v1/owner/pin", json={"current": "1111", "new": "7305"}, headers=old).status_code == 400
    assert "harder to guess" in pin_client.post("/v1/owner/pin", json={"current": "4821", "new": "1234"}, headers=old).json()["detail"]
    assert pin_client.post("/v1/owner/pin", json={"current": "4821", "new": "12a4"}, headers=old).status_code == 400

    r = pin_client.post("/v1/owner/pin", json={"current": "4821", "new": "7305"}, headers=old)
    assert r.status_code == 200
    assert pin_client.get("/v1/owner/overview", headers=old).status_code == 401      # the old session is gone
    new = {"Authorization": f"Bearer {r.json()['token']}"}
    assert pin_client.get("/v1/owner/overview", headers=new).status_code == 200     # this browser stays in
    assert sign_in(pin_client, "4821").status_code == 401                           # the environment PIN no longer works
    assert sign_in(pin_client, "7305").json()["must_set_pin"] is False


def test_settings_check_the_email_address(pin_client):
    h = auth(pin_client)
    assert pin_client.patch("/v1/owner/settings", json={"email": "not-an-email"}, headers=h).status_code == 400
    s = pin_client.patch("/v1/owner/settings", json={"email": "owner@hollies.example", "email_reviews": True}, headers=h).json()
    assert s["email"] == "owner@hollies.example" and s["email_alerts"] and s["email_reviews"] and s["pin_set"] is False


@pytest.fixture()
def mail(monkeypatch):
    monkeypatch.setenv("SMTP_HOST", "smtp.example")
    monkeypatch.setenv("SMTP_FROM", "zayn@example.com")
    monkeypatch.setenv("DASHBOARD_URL", "https://owner.example")
    sent = []
    monkeypatch.setattr(mailer, "transport", sent.append)
    return sent


def sync_one(c, level="Alert", workbook="Salaries.xlsx"):
    pc = pair(c)
    j = Journal()
    a_session(j, level=level, workbook=workbook)
    return c.post("/v1/sync", json={"epoch": j.epoch, "version": "0.25.1", "entries": j.lines}, headers=pc)


def test_an_alert_is_emailed_to_the_owner(pin_client, mail):
    pin_client.patch("/v1/owner/settings", json={"email": "owner@hollies.example"}, headers=auth(pin_client))
    assert sync_one(pin_client).status_code == 200

    assert len(mail) == 1
    msg = mail[0]
    assert msg["To"] == "owner@hollies.example" and msg["Subject"].startswith("🔴 Alert: Salaries.xlsx")
    html = msg.get_body(("html",)).get_content()
    assert "Look at this now" in html and "480" in html and "900" in html and "+88%" in html
    assert "https://owner.example/reports/s1" in html and "https://nobie.netlify.app" in html
    assert "Gross for" in msg.get_body(("plain",)).get_content()
    box = pin_client.get("/v1/owner/outbox", headers=auth(pin_client)).json()
    assert box[0]["status"] == "sent"


def test_reviews_are_emailed_only_when_chosen(pin_client, mail):
    pin_client.patch("/v1/owner/settings", json={"email": "owner@hollies.example"}, headers=auth(pin_client))
    sync_one(pin_client, level="Review")
    assert mail == []


def test_nothing_from_a_pc_becomes_html_in_the_email(pin_client, mail):
    pin_client.patch("/v1/owner/settings", json={"email": "owner@hollies.example"}, headers=auth(pin_client))
    sync_one(pin_client, workbook='<a href="http://evil">x</a>.xlsx')
    html = mail[0].get_body(("html",)).get_content()
    assert '<a href="http://evil">' not in html and "&lt;a href=&quot;http://evil&quot;&gt;" in html


def test_a_failed_email_waits_and_is_tried_again(pin_client, mail, monkeypatch):
    def down(_msg):
        raise OSError("mail server down")
    monkeypatch.setattr(mailer, "transport", down)
    pin_client.patch("/v1/owner/settings", json={"email": "owner@hollies.example"}, headers=auth(pin_client))
    sync_one(pin_client)
    box = pin_client.get("/v1/owner/outbox", headers=auth(pin_client)).json()
    assert box[0]["status"] == "pending" and box[0]["attempts"] == 1 and "mail server down" in box[0]["error"]


def test_the_daily_summary_goes_once_a_day_after_the_chosen_hour(pin_client, mail):
    from datetime import datetime, timezone

    from app import daily
    h = auth(pin_client)
    pin_client.patch("/v1/owner/settings", json={"email": "owner@hollies.example", "daily_summary": True, "daily_hour": 19}, headers=h)
    sync_one(pin_client)   # an alert today
    database = pin_client.app.state.db
    before = datetime(2026, 12, 14, 16, 30, tzinfo=timezone.utc)   # 18:30 in Harare
    after = datetime(2026, 12, 14, 17, 5, tzinfo=timezone.utc)     # 19:05
    assert daily.queue_if_due(database, before) is False
    assert daily.queue_if_due(database, after) is True
    assert daily.queue_if_due(database, after) is False            # not twice the same day
    with database.sessions() as s:
        subject, html, _ = daily.build(s, after)
    assert subject.startswith("Zayn daily summary, Mon 14 Dec") and "Open the dashboard" in html


def test_the_daily_summary_is_off_until_chosen(pin_client):
    from app import daily
    pin_client.patch("/v1/owner/settings", json={"email": "owner@hollies.example"}, headers=auth(pin_client))
    assert daily.queue_if_due(pin_client.app.state.db) is False
