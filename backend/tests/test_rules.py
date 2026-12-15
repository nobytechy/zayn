"""The owner's rules, checked when a workbook's report arrives."""
from zoneinfo import ZoneInfo

from app.models import Rule
from app.rules import check, number
from tests.test_sync import Journal, client, owner, pair  # noqa: F401  (fixture)

HARARE = ZoneInfo("Africa/Harare")


def edit(header, before, after, at="2026-12-14T08:00:00+00:00", kind=None):
    return {"type": "edit", "at": at, "header": header, "what": f'{header} for "Rudo"', "sheet": "S", "cell": "B2",
            "before": before, "after": after, "kind": kind or ("added" if not before else "deleted" if not after else "changed")}


def test_numbers_are_read_the_way_people_type_them():
    assert number("1,240") == 1240 and number("$12.50") == 12.5 and number("-3") == -3 and number("15%") == 15
    assert number("Msasa") is None and number("") is None


def test_a_column_rule_catches_changes_not_new_entries():
    rule = Rule(id=1, kind="column", column="gross", level="Alert", active=True, workbook="", days_off=[])
    hits = check([rule], "Salaries.xlsx", [edit("Gross", "480", "900"), edit("Gross", "", "500"), edit("Net", "1", "2")], HARARE)
    assert hits[0]["count"] == 1 and hits[0]["examples"] == ['Gross for "Rudo": 480 → 900']


def test_a_percent_rule_ignores_small_changes_and_text():
    rule = Rule(id=2, kind="percent", column="", percent=10, level="Review", active=True, workbook="", days_off=[])
    hits = check([rule], "Prices.xlsx", [edit("Price", "10", "10.5"), edit("Price", "10", "12"), edit("Name", "Gin", "Rum")], HARARE)
    assert hits[0]["count"] == 1 and hits[0]["examples"][0].endswith("(+20%)")


def test_an_hours_rule_uses_the_owners_time_and_days_off():
    rule = Rule(id=3, kind="hours", from_hour=7, to_hour=22, days_off=[6], level="Alert", active=True, workbook="", percent=0, column="")
    late = edit("Qty", "", "4", at="2026-12-14T21:30:00+00:00")        # 23:30 in Harare (Monday)
    day = edit("Qty", "", "5", at="2026-12-14T08:00:00+00:00")         # 10:00 in Harare
    sunday = edit("Qty", "", "6", at="2026-12-13T08:00:00+00:00")      # Sunday 10:00
    hits = check([rule], "Stock.xlsx", [late, day, sunday], HARARE)
    assert hits[0]["count"] == 2 and "Mon 23:30" in hits[0]["examples"][0]


def test_a_rule_can_be_limited_to_some_workbooks_and_switched_off():
    rule = Rule(id=4, kind="column", column="Gross", workbook="salar", level="Alert", active=True, days_off=[])
    assert check([rule], "Stock.xlsx", [edit("Gross", "1", "2")], HARARE) == []
    assert check([rule], "Salaries Dec.xlsx", [edit("Gross", "1", "2")], HARARE)
    rule.active = False
    assert check([rule], "Salaries Dec.xlsx", [edit("Gross", "1", "2")], HARARE) == []


def test_a_rule_turns_a_quiet_report_into_an_alert(client):
    o = owner(client)
    assert client.post("/v1/owner/rules", json={"kind": "column", "column": ""}, headers=o).status_code == 422
    rule = client.post("/v1/owner/rules", json={"kind": "column", "column": "Gross", "level": "Alert"}, headers=o).json()
    assert rule["text"] == 'Any change to "Gross"'

    pc = pair(client)
    j = Journal()
    j.add(type="session-start", session="q1", workbookId="wb_" + "c" * 32, workbook="Salaries.xlsx", path="C:\\Salaries.xlsx",
          user="clerk", machine="PC")
    j.add(type="edit", session="q1", sheet="Pay", cell="D4", header="Gross", label="Rudo", **{"from": "480", "to": "500"})
    j.add(type="session-end", session="q1", level="Info", findings=0, newEntries=0, saveStatus="saved", report="")
    client.post("/v1/sync", json={"epoch": j.epoch, "version": "0.26.0", "entries": j.lines}, headers=pc)

    report = client.get("/v1/owner/sessions/q1", headers=o).json()
    assert report["level"] == "Alert" and report["rule_hits"][0]["examples"] == ['Gross for "Rudo": 480 → 500']
    alert = client.get("/v1/owner/events", headers=o).json()[0]
    assert alert["title"].endswith("your rules") and "Your rule" in alert["detail"]

    client.patch(f"/v1/owner/rules/{rule['id']}", json={"active": False}, headers=o)
    assert client.get("/v1/owner/rules", headers=o).json()[0]["active"] is False
    assert client.delete(f"/v1/owner/rules/{rule['id']}", headers=o).json() == {"ok": True}
