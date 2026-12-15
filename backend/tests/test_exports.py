"""Reports to Excel and PDF."""
import io

from openpyxl import load_workbook

from tests.test_sync import Journal, a_session, client, owner, pair  # noqa: F401  (fixture)


def synced(client):
    pc = pair(client)
    j = Journal()
    a_session(j)
    j.add(type="session-start", session="s3", workbookId="wb_" + "d" * 32, workbook="Prices.xlsx", path="C:\\p.xlsx",
          user="clerk", machine="PC")
    j.add(type="edit", session="s3", sheet="P", cell="B2", header="Price", label="Gin", **{"from": "10", "to": "=HYPERLINK(\"http://x\")"})
    j.add(type="session-end", session="s3", level="Info", findings=0, newEntries=0, saveStatus="saved", report="")
    client.post("/v1/sync", json={"epoch": j.epoch, "version": "0.26.0", "entries": j.lines}, headers=pc)
    o = owner(client)
    alert = client.get("/v1/owner/events", headers=o).json()[0]
    client.post(f"/v1/owner/events/{alert['id']}/notes", json={"outcome": "explained", "note": "Approved raise"}, headers=o)
    return o


def test_the_reports_list_exports_to_excel_with_every_edit_and_decision(client):
    o = synced(client)
    r = client.get("/v1/owner/export/reports.xlsx?days=30", headers=o)
    assert r.status_code == 200 and r.headers["content-type"].startswith("application/vnd.openxml")
    wb = load_workbook(io.BytesIO(r.content))
    assert wb.sheetnames == ["Reports", "Every edit", "Your decisions"]
    reports = list(wb["Reports"].values)
    assert reports[0][:3] == ("Opened", "Closed", "Workbook") and len(reports) == 3
    edits = list(wb["Every edit"].values)
    assert any(row[5] == "480" and row[6] == "900" for row in edits[1:])
    # A value typed on a PC that looks like a formula stays text: Excel must never run it.
    assert any(row[6] == "'=HYPERLINK(\"http://x\")" for row in edits[1:])
    assert list(wb["Your decisions"].values)[1][2:] == ("Explained", "Approved raise")
    assert client.get("/v1/owner/export/reports.xlsx").status_code == 401


def test_one_report_exports_to_excel_and_pdf(client):
    o = synced(client)
    x = client.get("/v1/owner/export/reports/s1.xlsx", headers=o)
    assert x.status_code == 200 and "Zayn report Salaries.xlsx" in x.headers["content-disposition"]
    pdf = client.get("/v1/owner/export/reports/s1.pdf", headers=o)
    assert pdf.status_code == 200 and pdf.content[:5] == b"%PDF-" and len(pdf.content) > 1500
    assert client.get("/v1/owner/export/reports/nope.pdf", headers=o).status_code == 404
