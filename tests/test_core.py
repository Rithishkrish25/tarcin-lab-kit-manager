"""Core-logic tests for Tarcin Lab Kit Manager.

Run: .venv/bin/python -m pytest tests/ -q
Uses a throwaway SQLite database and seeded test accounts (test-only
credentials, never used in production).
"""
import io
import os
import sys
import tempfile
from datetime import datetime, timedelta, timezone
from pathlib import Path

# Configure environment BEFORE importing the app.
_tmp = tempfile.mkdtemp(prefix="labkit-test-")
os.environ["DATABASE_URL"] = f"sqlite:///{_tmp}/test.db"
os.environ["APP_SECRET"] = "test-secret-only"
os.environ["SEED_SAMPLE_DATA"] = "1"
os.environ["SEED_ADMIN_NAME"] = "Test Admin"
os.environ["SEED_ADMIN_EMAIL"] = "admin@test.local"
os.environ["SEED_ADMIN_PASSWORD"] = "TempAdmin123"
os.environ["SEED_STAFF_NAME"] = "Test Staff"
os.environ["SEED_STAFF_EMAIL"] = "staff@test.local"
os.environ["SEED_STAFF_PASSWORD"] = "TempStaff123"
os.environ["SEED_INTERN_NAME"] = "Test Intern"
os.environ["SEED_INTERN_EMAIL"] = "intern@test.local"
os.environ["SEED_INTERN_PASSWORD"] = "TempIntern123"

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from fastapi.testclient import TestClient  # noqa: E402
from openpyxl import Workbook, load_workbook  # noqa: E402

from backend.main import app  # noqa: E402

client = TestClient(app)
TOKENS = {}


def login(email, password, new_password=None):
    r = client.post("/api/auth/login", json={"email": email, "password": password})
    assert r.status_code == 200, r.text
    token = r.json()["token"]
    if r.json()["user"]["must_change_password"]:
        assert new_password, "seeded user must change password"
        r2 = client.post("/api/auth/change-password",
                         json={"current_password": password, "new_password": new_password},
                         headers={"Authorization": f"Bearer {token}"})
        assert r2.status_code == 200, r2.text
        token = r2.json()["token"]
    return token


def auth(role):
    if role not in TOKENS:
        creds = {
            "admin": ("admin@test.local", "TempAdmin123", "AdminPass123"),
            "staff": ("staff@test.local", "TempStaff123", "StaffPass123"),
            "intern": ("intern@test.local", "TempIntern123", "InternPass123"),
        }[role]
        TOKENS[role] = login(*creds)
    return {"Authorization": f"Bearer {TOKENS[role]}"}


def due(days=3):
    return (datetime.now(timezone.utc) + timedelta(days=days)).isoformat()


def get_component(name):
    r = client.get("/api/components", headers=auth("admin"))
    assert r.status_code == 200
    for c in r.json()["components"]:
        if c["name"] == name:
            return c
    raise AssertionError(f"component {name} not found")


# ------------------------------------------------------------------ auth
def test_login_page_has_no_credentials():
    html = client.get("/").text
    for secret in ("TempAdmin123", "TempStaff123", "TempIntern123",
                   "admin@test.local", "staff@test.local"):
        assert secret not in html
    assert 'value="' not in html.split('id="password"')[1].split(">")[0]


def test_forced_password_change_blocks_api():
    # Fresh user created by admin must change password before using the API.
    r = client.post("/api/users", headers=auth("admin"), json={
        "name": "New Intern", "email": "new@test.local", "role": "intern",
        "temporary_password": "TempNew123"})
    assert r.status_code == 200, r.text
    r = client.post("/api/auth/login", json={"email": "new@test.local", "password": "TempNew123"})
    token = r.json()["token"]
    assert r.json()["user"]["must_change_password"] is True
    blocked = client.get("/api/dashboard", headers={"Authorization": f"Bearer {token}"})
    assert blocked.status_code == 403
    changed = client.post("/api/auth/change-password",
                          json={"current_password": "TempNew123", "new_password": "NewPass123"},
                          headers={"Authorization": f"Bearer {token}"})
    assert changed.status_code == 200
    # Old token invalidated, new token works.
    assert client.get("/api/dashboard", headers={"Authorization": f"Bearer {token}"}).status_code == 401
    ok = client.get("/api/dashboard", headers={"Authorization": f"Bearer {changed.json()['token']}"})
    assert ok.status_code == 200


def test_wrong_password_rejected():
    r = client.post("/api/auth/login", json={"email": "admin@test.local", "password": "wrong"})
    assert r.status_code == 401


# ------------------------------------------------------------------ stock rules
def test_issue_last_item_then_block_next():
    r = client.post("/api/components", headers=auth("staff"), json={
        "name": "Test Only Sensor", "category": "sensor", "total_qty": 1,
        "min_stock": 0, "location": "Test Shelf"})
    assert r.status_code == 200, r.text
    comp = r.json()["component"]
    ok = client.post("/api/issues", headers=auth("intern"), json={
        "component_id": comp["id"], "quantity": 1, "issued_to_name": "Student One",
        "due_at": due()})
    assert ok.status_code == 200, ok.text
    blocked = client.post("/api/issues", headers=auth("intern"), json={
        "component_id": comp["id"], "quantity": 1, "issued_to_name": "Student Two",
        "due_at": due()})
    assert blocked.status_code == 409
    assert "only 0 available" in blocked.json()["detail"]


def test_double_issue_kit_blocked():
    first = client.post("/api/issues", headers=auth("staff"), json={
        "kit_code": "TRC-KIT-001", "issued_to_name": "Team One", "due_at": due()})
    assert first.status_code == 200, first.text
    second = client.post("/api/issues", headers=auth("staff"), json={
        "kit_code": "TRC-KIT-001", "issued_to_name": "Team Two", "due_at": due()})
    assert second.status_code == 409
    assert "already issued" in second.json()["detail"]


def test_damaged_return_goes_to_repair_not_available():
    before = get_component("ESP32 Dev Board")
    issue = client.post("/api/issues", headers=auth("staff"), json={
        "kit_code": "TRC-KIT-002", "issued_to_name": "Team Damage", "due_at": due()})
    assert issue.status_code == 200, issue.text
    issue_id = issue.json()["issue"]["id"]
    ret = client.post(f"/api/issues/{issue_id}/return", headers=auth("staff"),
                      json={"condition": "damaged", "notes": "Board not powering on"})
    assert ret.status_code == 200, ret.text
    after = get_component("ESP32 Dev Board")
    assert after["repair_qty"] == before["repair_qty"] + 1
    assert after["available_qty"] == before["available_qty"] - 1  # not back to available
    kit = client.get("/api/kits/by-code/TRC-KIT-002", headers=auth("staff")).json()["kit"]
    assert kit["status"] == "repair"
    # Repair completion restores availability.
    fixed = client.post(f"/api/kits/{kit['id']}/repair-complete", headers=auth("staff"))
    assert fixed.status_code == 200, fixed.text
    restored = get_component("ESP32 Dev Board")
    assert restored["available_qty"] == before["available_qty"]
    assert restored["repair_qty"] == before["repair_qty"]


def test_missing_return_records_shortage():
    before = get_component("Arduino Uno R3")
    issue = client.post("/api/issues", headers=auth("staff"), json={
        "kit_code": "TRC-KIT-004", "issued_to_name": "Team Missing", "due_at": due()})
    assert issue.status_code == 200, issue.text
    ret = client.post(f"/api/issues/{issue.json()['issue']['id']}/return",
                      headers=auth("staff"), json={"condition": "missing"})
    assert ret.status_code == 200
    after = get_component("Arduino Uno R3")
    assert after["missing_qty"] == before["missing_qty"] + 1
    assert after["available_qty"] == before["available_qty"] - 1
    kit = client.get("/api/kits/by-code/TRC-KIT-004", headers=auth("staff")).json()["kit"]
    assert kit["status"] == "incomplete"


def test_overdue_detection():
    r = client.get("/api/issues?status=overdue", headers=auth("admin"))
    assert r.status_code == 200
    codes = [i["kit_code"] for i in r.json()["issues"]]
    assert "TRC-KIT-005" in codes  # seeded overdue sample
    dash = client.get("/api/dashboard", headers=auth("admin")).json()
    assert dash["totals"]["overdue"] >= 1
    assert dash["totals"]["low_stock"] >= 1  # Servo Motor SG90 sample


def test_return_twice_blocked():
    issue = client.post("/api/issues", headers=auth("staff"), json={
        "kit_code": "TRC-KIT-003", "issued_to_name": "Team Return", "due_at": due()})
    assert issue.status_code == 200, issue.text
    issue_id = issue.json()["issue"]["id"]
    first = client.post(f"/api/issues/{issue_id}/return", headers=auth("staff"),
                        json={"condition": "good"})
    assert first.status_code == 200
    second = client.post(f"/api/issues/{issue_id}/return", headers=auth("staff"),
                         json={"condition": "good"})
    assert second.status_code == 409


# ------------------------------------------------------------------ roles
def test_intern_cannot_admin_delete_or_create_component():
    comp = get_component("ESP32 Dev Board")
    r = client.delete(f"/api/components/{comp['id']}", headers=auth("intern"))
    assert r.status_code == 403
    r = client.post("/api/components", headers=auth("intern"), json={
        "name": "Intern Sneaky Part", "category": "other", "total_qty": 1})
    assert r.status_code == 403
    r = client.get("/api/users", headers=auth("intern"))
    assert r.status_code == 403
    r = client.post("/api/admin/clear-sample-data", headers=auth("staff"),
                    json={"confirm": True})
    assert r.status_code == 403


# ------------------------------------------------------------------ workshop packing
def test_workshop_packing_shortage_calculation():
    esp32 = get_component("ESP32 Dev Board")
    servo = get_component("Servo Motor SG90")
    # 30 students, team size 3 -> 10 teams. Per team 1 ESP32 + 1 servo.
    # Required 10 each, spare 10% -> +1 each, total needed 11 each.
    r = client.post("/api/workshops", headers=auth("staff"), json={
        "college": "Test College", "topic": "Robotics Workshop",
        "workshop_date": "2026-12-28", "students": 30, "team_size": 3,
        "spare_percent": 10,
        "items": [{"component_id": esp32["id"], "per_team_qty": 1},
                  {"component_id": servo["id"], "per_team_qty": 1}]})
    assert r.status_code == 200, r.text
    ws = r.json()["workshop"]
    assert ws["teams"] == 10
    by_name = {i["component_name"]: i for i in ws["items"]}
    assert by_name["ESP32 Dev Board"]["required_qty"] == 10
    assert by_name["ESP32 Dev Board"]["spare_qty"] == 1
    assert by_name["ESP32 Dev Board"]["total_needed"] == 11
    servo_row = by_name["Servo Motor SG90"]
    assert servo_row["shortage"] == 11 - servo_row["available_qty"]
    assert servo_row["shortage"] > 0
    assert ws["ready"] is False
    # Packing downloads work.
    for fmt in ("xlsx", "pdf"):
        dl = client.get(f"/api/workshops/{ws['id']}/packing.{fmt}", headers=auth("staff"))
        assert dl.status_code == 200 and len(dl.content) > 500


# ------------------------------------------------------------------ excel import
def test_excel_import_good_and_bad_rows():
    wb = Workbook()
    ws = wb.active
    ws.append(["name", "category", "total_qty", "min_stock", "location"])
    ws.append(["Imported Sensor X", "sensor", 12, 3, "Shelf Z1"])       # good
    ws.append(["Bad Qty Part", "sensor", "not-a-number", 1, "Shelf Z1"])  # bad qty
    ws.append(["Bad Category Part", "spaceship", 5, 1, "Shelf Z1"])     # bad category
    ws.append(["", "sensor", 5, 1, "Shelf Z1"])                          # empty name
    ws.append(["ESP32 Dev Board", "controller", 30, 5, "Shelf A1"])      # update existing
    buf = io.BytesIO()
    wb.save(buf)
    r = client.post("/api/components/import", headers=auth("staff"),
                    files={"file": ("import.xlsx", buf.getvalue(),
                                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")})
    assert r.status_code == 200, r.text
    data = r.json()
    assert data["created"] == 1
    assert data["updated"] == 1
    assert len(data["errors"]) == 3
    assert get_component("Imported Sensor X")["total_qty"] == 12
    assert get_component("ESP32 Dev Board")["total_qty"] == 30


# ------------------------------------------------------------------ reports & QR
def test_reports_download_with_rows():
    for kind in ("stock", "issues", "damage"):
        xlsx = client.get(f"/api/reports/{kind}.xlsx", headers=auth("admin"))
        assert xlsx.status_code == 200 and len(xlsx.content) > 500
        wb = load_workbook(io.BytesIO(xlsx.content))
        assert wb.active.max_row >= 4  # title + generated + header + data
        pdf = client.get(f"/api/reports/{kind}.pdf", headers=auth("admin"))
        assert pdf.status_code == 200 and pdf.content[:4] == b"%PDF"


def test_kit_qr_and_labels():
    kits = client.get("/api/kits", headers=auth("admin")).json()["kits"]
    kit = kits[0]
    qr = client.get(f"/api/kits/{kit['id']}/qr.png", headers=auth("admin"))
    assert qr.status_code == 200 and qr.content[:8] == b"\x89PNG\r\n\x1a\n"
    labels = client.get("/api/kits/labels.pdf", headers=auth("admin"))
    assert labels.status_code == 200 and labels.content[:4] == b"%PDF"
    deep = client.get(f"/k/{kit['kit_code']}")
    assert deep.status_code == 200 and "Tarcin Lab Kit Manager" in deep.text


def test_audit_log_records_changes():
    r = client.get("/api/audit", headers=auth("admin"))
    assert r.status_code == 200
    types = {t["type"] for t in r.json()["transactions"]}
    assert {"issue", "return", "damage", "import"} <= types
    assert all(t["done_by"] for t in r.json()["transactions"])


def test_health_reports_persistence_honestly():
    r = client.get("/api/health")
    assert r.status_code == 200
    assert r.json()["database"] == "sqlite"
    assert r.json()["persistent"] is False


# ------------------------------------------------------------------ one-time admin setup
def test_admin_setup_flow():
    generic = "Setup could not be completed. Check the details and try again."
    payload = {"email": "setup-admin@test.local", "setup_token": "test-setup-token",
               "new_password": "SetupChosen123"}

    # Setup page loads with password-manager friendly fields, and the login
    # page does not link to it.
    page = client.get("/setup")
    assert page.status_code == 200
    assert 'autocomplete="username"' in page.text
    assert 'autocomplete="new-password"' in page.text
    assert "/setup" not in client.get("/").text.split("renderSetup")[0].split("renderLogin")[1]

    # Disabled without SETUP_TOKEN env: generic rejection.
    os.environ.pop("SETUP_TOKEN", None)
    r = client.post("/api/setup/admin-password", json=payload)
    assert r.status_code == 400 and r.json()["detail"] == generic

    os.environ["SETUP_TOKEN"] = "test-setup-token"
    try:
        # A fresh admin still on a temporary password, plus a non-admin.
        for name, email, role, temp in (
                ("Setup Admin", "setup-admin@test.local", "admin", "TempSetup123"),
                ("Setup Intern", "setup-intern@test.local", "intern", "TempSetup123")):
            r = client.post("/api/users", headers=auth("admin"), json={
                "name": name, "email": email, "role": role,
                "temporary_password": temp})
            assert r.status_code == 200, r.text

        # Wrong token rejected generically.
        r = client.post("/api/setup/admin-password",
                        json={**payload, "setup_token": "wrong-token"})
        assert r.status_code == 400 and r.json()["detail"] == generic

        # Non-admin rejected generically, same message.
        r = client.post("/api/setup/admin-password",
                        json={**payload, "email": "setup-intern@test.local"})
        assert r.status_code == 400 and r.json()["detail"] == generic

        # Unknown email rejected generically.
        r = client.post("/api/setup/admin-password",
                        json={**payload, "email": "nobody@test.local"})
        assert r.status_code == 400 and r.json()["detail"] == generic

        # Already-setup admin (password already changed) rejected generically.
        r = client.post("/api/setup/admin-password",
                        json={**payload, "email": "admin@test.local"})
        assert r.status_code == 400 and r.json()["detail"] == generic

        # Weak password rejected with the same rules as change-password.
        r = client.post("/api/setup/admin-password",
                        json={**payload, "new_password": "short"})
        assert r.status_code == 400 and "at least 8" in r.json()["detail"]

        # Existing session from the temporary password must be invalidated.
        r = client.post("/api/auth/login", json={
            "email": "setup-admin@test.local", "password": "TempSetup123"})
        assert r.status_code == 200 and r.json()["user"]["must_change_password"] is True
        old_token = r.json()["token"]

        # Correct token sets the chosen password exactly once.
        r = client.post("/api/setup/admin-password", json=payload)
        assert r.status_code == 200, r.text
        assert "Sign in with your new password" in r.json()["message"]

        # Old temporary password and old session no longer work.
        r = client.post("/api/auth/login", json={
            "email": "setup-admin@test.local", "password": "TempSetup123"})
        assert r.status_code == 401
        assert client.get("/api/dashboard",
                          headers={"Authorization": f"Bearer {old_token}"}).status_code == 401

        # New password logs in with full dashboard access, no forced change.
        r = client.post("/api/auth/login", json={
            "email": "setup-admin@test.local", "password": "SetupChosen123"})
        assert r.status_code == 200, r.text
        assert r.json()["user"]["must_change_password"] is False
        dash = client.get("/api/dashboard",
                          headers={"Authorization": f"Bearer {r.json()['token']}"})
        assert dash.status_code == 200

        # Second use of the same token is rejected (already set up).
        r = client.post("/api/setup/admin-password",
                        json={**payload, "new_password": "AnotherPass123"})
        assert r.status_code == 400 and r.json()["detail"] == generic

        # Setup event is in the audit log.
        audit = client.get("/api/audit", headers=auth("admin")).json()["transactions"]
        assert any(t["type"] == "admin_setup" for t in audit)
    finally:
        os.environ.pop("SETUP_TOKEN", None)


# ------------------------------------------------------------------ API docs & live dashboard
def test_api_docs_admin_only_and_matches_openapi():
    # Unauthenticated and non-admin are rejected.
    assert client.get("/api/api-docs").status_code == 401
    assert client.get("/api/api-docs", headers=auth("staff")).status_code == 403
    assert client.get("/api/api-docs", headers=auth("intern")).status_code == 403
    r = client.get("/api/api-docs", headers=auth("admin"))
    assert r.status_code == 200, r.text
    data = r.json()
    listed = {(e["method"], e["path"])
              for g in data["groups"] for e in g["endpoints"]}
    assert listed, "docs must list endpoints"
    # Every listed endpoint really exists in the OpenAPI spec.
    from backend.main import app as _app
    spec_paths = _app.openapi()["paths"]
    for method, path in listed:
        assert path in spec_paths and method.lower() in spec_paths[path], (method, path)
    # Key groups/endpoints present; setup endpoint never listed.
    group_names = {g["name"] for g in data["groups"]}
    assert {"Auth", "Components", "Kits", "Issue / Return",
            "Workshops", "Reports", "Users"} <= group_names
    assert ("POST", "/api/issues") in listed
    assert ("GET", "/api/dashboard") in listed
    assert all("setup" not in path for _, path in listed)
    # No secrets in the docs payload.
    blob = r.text
    for secret in ("TempAdmin123", "AdminPass123", "test-secret-only",
                   "SETUP_TOKEN", "DATABASE_URL"):
        assert secret not in blob


def test_public_openapi_pages_disabled():
    for path in ("/docs", "/redoc", "/openapi.json"):
        assert client.get(path).status_code == 404, path


def test_dashboard_live_fields():
    r = client.get("/api/dashboard", headers=auth("admin"))
    assert r.status_code == 200, r.text
    data = r.json()
    assert data["live_poll_seconds"] == 5
    assert data["generated_at"]
    assert "kits_available" in data["totals"]


def test_global_search_finds_component_kit_and_person():
    r = client.get("/api/search", params={"q": "Servo"}, headers=auth("admin"))
    assert r.status_code == 200, r.text
    assert any(x["type"] == "component" for x in r.json()["results"])
    r = client.get("/api/search", params={"q": "TRC-KIT"}, headers=auth("admin"))
    assert any(x["type"] == "kit" for x in r.json()["results"])
    assert client.get("/api/search", params={"q": "x"},
                      headers=auth("admin")).json()["results"] == []
    assert client.get("/api/search", params={"q": "Servo"}).status_code == 401


def test_dashboard_charts_data():
    data = client.get("/api/dashboard", headers=auth("admin")).json()
    cats = data["charts"]["stock_by_category"]
    assert cats and all("available" in c and "total" in c for c in cats)
    days = data["charts"]["issues_last_7_days"]
    assert len(days) == 7 and all("count" in d for d in days)


def test_issue_receipt_pdf():
    issues = client.get("/api/issues?status=all", headers=auth("admin")).json()["issues"]
    assert issues
    r = client.get(f"/api/issues/{issues[0]['id']}/receipt.pdf", headers=auth("admin"))
    assert r.status_code == 200, r.text
    assert r.headers["content-type"] == "application/pdf"
    assert r.content[:4] == b"%PDF"
    assert client.get("/api/issues/nope/receipt.pdf",
                      headers=auth("admin")).status_code == 404


def test_frontend_etag_and_gzip():
    r = client.get("/")
    assert r.status_code == 200 and r.headers.get("etag")
    r2 = client.get("/", headers={"If-None-Match": r.headers["etag"]})
    assert r2.status_code == 304
    r3 = client.get("/", headers={"Accept-Encoding": "gzip"})
    assert r3.headers.get("content-encoding") == "gzip"


def test_reorder_report_and_audit_csv_and_kit_health():
    r = client.get("/api/reports/reorder.xlsx", headers=auth("admin"))
    assert r.status_code == 200 and r.content[:2] == b"PK"
    r = client.get("/api/reports/reorder.pdf", headers=auth("admin"))
    assert r.status_code == 200 and r.content[:4] == b"%PDF"
    r = client.get("/api/audit/export.csv", headers=auth("staff"))
    assert r.status_code == 200 and "Type" in r.text
    assert client.get("/api/audit/export.csv",
                      headers=auth("intern")).status_code == 403
    kits = client.get("/api/kits", headers=auth("admin")).json()["kits"]
    assert kits and "health" in kits[0]
    assert "times_issued" in kits[0]["health"]


def test_dashboard_single_call_payload_and_cache_invalidation():
    # One /api/dashboard call now carries everything the dashboard paints
    # (totals, kit status donut, stock health) — no kits/components calls.
    data = client.get("/api/dashboard", headers=auth("admin")).json()
    assert data["kit_status"]["total"] == data["totals"]["kits_total"]
    assert data["stock_health"], "stock health rows must be in the payload"
    assert all("available_qty" in c and "total_qty" in c
               for c in data["stock_health"])
    # Cached payload must be invalidated by a mutation: issue a kit and
    # the very next dashboard read must already show the change.
    kits = client.get("/api/kits", headers=auth("admin")).json()["kits"]
    free = next((k for k in kits if k["status"] == "available"), None)
    assert free, "need an available kit for the cache test"
    before = client.get("/api/dashboard", headers=auth("admin")).json()
    r = client.post("/api/issues", headers=auth("admin"), json={
        "kit_id": free["id"], "issued_to_name": "Cache Test",
        "college": "Test College", "team": "T1", "purpose": "cache check",
        "due_at": due(2)})
    assert r.status_code in (200, 201), r.text
    after = client.get("/api/dashboard", headers=auth("admin")).json()
    assert after["totals"]["kits_available"] == before["totals"]["kits_available"] - 1
    # Return it so later state stays clean.
    issue_id = r.json()["issue"]["id"]
    rr = client.post(f"/api/issues/{issue_id}/return", headers=auth("admin"),
                     json={"condition": "good", "notes": ""})
    assert rr.status_code == 200, rr.text
    restored = client.get("/api/dashboard", headers=auth("admin")).json()
    assert restored["totals"]["kits_available"] == before["totals"]["kits_available"]
