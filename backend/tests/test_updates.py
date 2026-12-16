"""Self-update: owner uploads a build, PCs learn about it and fetch it; health is reported."""
import hashlib

from tests.test_sync import Journal, a_session, client, owner, pair  # noqa: F401  (fixture)

XLL = b"MZ" + b"fake add-in bytes" * 100   # stands in for a packed .xll


def upload(client, version, data=XLL, notes="bug fixes"):
    return client.post("/v1/owner/release", data={"version": version, "notes": notes},
                       files={"file": ("Zayn-AddIn64-packed.xll", data, "application/octet-stream")}, headers=owner(client))


def test_owner_uploads_a_build_and_a_pc_can_fetch_and_verify_it(client):
    assert upload(client, "0.26.2").json()["is_latest"] is True
    pc = pair(client)
    # the add-in checks these two endpoints with its device token
    latest = client.get("/v1/update/latest", headers=pc).json()
    assert latest["version"] == "0.26.2" and latest["sha256"] == hashlib.sha256(XLL).hexdigest() and latest["size"] == len(XLL)
    dl = client.get("/v1/update/download", headers=pc)
    assert dl.content == XLL and hashlib.sha256(dl.content).hexdigest() == dl.headers["x-zayn-sha256"]
    # without a device token the download is refused
    assert client.get("/v1/update/download").status_code == 401


def test_a_pc_learns_the_latest_version_from_its_normal_sync(client):
    upload(client, "0.26.2")
    pc = pair(client)
    j = Journal()
    a_session(j)
    answer = client.post("/v1/sync", json={"epoch": j.epoch, "version": "0.26.1", "entries": j.lines}, headers=pc).json()
    assert answer["latest_version"] == "0.26.2"


def test_a_pc_reports_its_health_and_the_dashboard_flags_trouble(client):
    pc = pair(client)
    j = Journal()
    a_session(j)
    client.post("/v1/sync", json={"epoch": j.epoch, "version": "0.26.1",
                                  "health": {"ok": False, "last_error": "journal locked", "updated_to": "0.26.2"},
                                  "entries": j.lines}, headers=pc)
    d = client.get("/v1/owner/devices", headers=owner(client)).json()[0]
    assert d["health_ok"] is False and d["last_error"] == "journal locked"
    assert d["updating_to"] == "0.26.2" and d["attention"] is True


def test_only_the_newest_build_is_latest_and_old_ones_are_trimmed(client):
    for v in ("0.26.2", "0.26.3", "0.26.4", "0.26.5", "0.26.6", "0.26.7"):
        upload(client, v)
    releases = client.get("/v1/owner/releases", headers=owner(client)).json()
    assert releases[0]["version"] == "0.26.7" and releases[0]["is_latest"] is True
    assert len(releases) == 5 and "0.26.2" not in [r["version"] for r in releases]   # oldest trimmed


def test_a_bad_upload_is_refused(client):
    o = owner(client)
    assert client.post("/v1/owner/release", data={"version": ""}, files={"file": ("x.xll", XLL, "application/octet-stream")}, headers=o).status_code in (400, 422)
    assert client.post("/v1/owner/release", data={"version": "1.0"}, files={"file": ("notes.txt", XLL, "text/plain")}, headers=o).status_code == 400
    assert client.post("/v1/owner/release", data={"version": "1.0"}, files={"file": ("x.xll", b"", "application/octet-stream")}, headers=o).status_code == 400


def test_a_build_bigger_than_the_normal_request_cap_is_allowed(client):
    big = b"MZ" + b"x" * 1_000_000   # 1 MB, well over the 200 KB default cap
    r = client.post("/v1/owner/release", data={"version": "0.26.9"},
                    files={"file": ("Zayn-AddIn64-packed.xll", big, "application/octet-stream")}, headers=owner(client))
    assert r.status_code == 200 and r.json()["size"] == len(big)
