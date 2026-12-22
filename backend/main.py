"""Tarcin Lab Kit Manager — company lab inventory system.

Real backend-enforced rules (not frontend-only):
- role-based access (admin / staff / intern), forced password change on
  first login, token invalidation on password change/reset
- stock availability derived from active issues; over-issue and double-issue
  are blocked server-side
- every stock change writes an append-only audit transaction
- workshop packing shortage calculation, Excel import with row errors,
  Excel/PDF reports, QR kit labels
"""
import hmac
import io
import math
import os
import time as time_module
from datetime import datetime, time, timedelta, timezone
from pathlib import Path

import qrcode
from fastapi import Depends, FastAPI, File, Header, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse, Response
from pydantic import BaseModel, Field
from sqlalchemy import func
from sqlalchemy.orm import Session as DBSession

from .models import (CATEGORIES, IS_POSTGRES, Base, Component, Issue, Kit,
                     KitItem, Session, StockTransaction, User, Workshop,
                     WorkshopItem, engine, now)
from .reports import make_excel, make_kit_labels_pdf, make_pdf
from .security import (hash_password, make_token, parse_token,
                       validate_password_strength, verify_password)
from .seed import seed_sample_data, seed_users

BASE = Path(__file__).resolve().parent.parent
FRONTEND = BASE / "frontend" / "index.html"

app = FastAPI(title="Tarcin Lab Kit Manager", version="1.0.0")


def init_db():
    Base.metadata.create_all(engine)
    db = Session()
    try:
        seed_users(db)
        seed_sample_data(db)
    finally:
        db.close()


init_db()


# ---------------------------------------------------------------- helpers
def get_db():
    db = Session()
    try:
        yield db
    finally:
        db.close()


def aware(dt):
    if dt is None:
        return None
    return dt if dt.tzinfo else dt.replace(tzinfo=timezone.utc)


def iso(dt):
    return aware(dt).isoformat() if dt else None


def parse_dt(value: str) -> datetime:
    value = (value or "").strip()
    if not value:
        raise HTTPException(400, "Date/time is required.")
    try:
        if len(value) == 10:  # YYYY-MM-DD -> end of that day (UTC)
            d = datetime.strptime(value, "%Y-%m-%d").date()
            return datetime.combine(d, time(23, 59), tzinfo=timezone.utc)
        dt = datetime.fromisoformat(value.replace("Z", "+00:00"))
        return aware(dt)
    except ValueError:
        raise HTTPException(400, f"Invalid date/time: {value}")


def log_tx(db, *, component_id=None, kit_id=None, type, quantity=0, user=None, note=""):
    db.add(StockTransaction(component_id=component_id, kit_id=kit_id, type=type,
                            quantity=quantity, done_by_id=user.id if user else None,
                            note=note))


def issued_map(db) -> dict:
    """component_id -> quantity currently out on active issues."""
    result = {}
    rows = (db.query(Issue.component_id, func.coalesce(func.sum(Issue.quantity), 0))
            .filter(Issue.returned_at.is_(None), Issue.component_id.isnot(None))
            .group_by(Issue.component_id).all())
    for cid, qty in rows:
        result[cid] = result.get(cid, 0) + int(qty)
    rows = (db.query(KitItem.component_id, func.coalesce(func.sum(KitItem.quantity), 0))
            .join(Issue, Issue.kit_id == KitItem.kit_id)
            .filter(Issue.returned_at.is_(None))
            .group_by(KitItem.component_id).all())
    for cid, qty in rows:
        result[cid] = result.get(cid, 0) + int(qty)
    return result


def available_qty(comp: Component, issued: dict) -> int:
    return (comp.total_qty - issued.get(comp.id, 0)
            - comp.damaged_qty - comp.repair_qty - comp.missing_qty)


def component_dict(comp: Component, issued: dict) -> dict:
    avail = available_qty(comp, issued)
    return {
        "id": comp.id, "name": comp.name, "category": comp.category,
        "total_qty": comp.total_qty, "issued_qty": issued.get(comp.id, 0),
        "damaged_qty": comp.damaged_qty, "repair_qty": comp.repair_qty,
        "missing_qty": comp.missing_qty, "available_qty": avail,
        "min_stock": comp.min_stock, "location": comp.location,
        "notes": comp.notes or "", "is_sample": bool(comp.is_sample),
        "is_active": bool(comp.is_active),
        "low_stock": avail <= comp.min_stock,
    }


def user_dict(u: User) -> dict:
    return {"id": u.id, "name": u.name, "email": u.email, "role": u.role,
            "is_active": bool(u.is_active),
            "must_change_password": bool(u.must_change_password)}


def kit_dict(db, kit: Kit) -> dict:
    active = (db.query(Issue).filter(Issue.kit_id == kit.id,
                                     Issue.returned_at.is_(None)).first())
    return {
        "id": kit.id, "kit_code": kit.kit_code, "name": kit.name,
        "status": kit.status, "location": kit.location, "notes": kit.notes or "",
        "is_sample": bool(kit.is_sample),
        "items": [{"component_id": it.component_id,
                   "component_name": it.component.name if it.component else "?",
                   "quantity": it.quantity} for it in kit.items],
        "active_issue_id": active.id if active else None,
        "issued_to": active.issued_to_name if active else None,
        "due_at": iso(active.due_at) if active else None,
        "overdue": bool(active and aware(active.due_at) < now()),
    }


def issue_dict(db, issue: Issue) -> dict:
    issued_by = db.get(User, issue.issued_by_id)
    return {
        "id": issue.id,
        "kit_id": issue.kit_id,
        "kit_code": issue.kit.kit_code if issue.kit else None,
        "kit_name": issue.kit.name if issue.kit else None,
        "component_id": issue.component_id,
        "component_name": issue.component.name if issue.component else None,
        "quantity": issue.quantity,
        "issued_to_name": issue.issued_to_name, "issued_to_phone": issue.issued_to_phone,
        "college": issue.college, "team": issue.team, "purpose": issue.purpose,
        "issued_by": issued_by.name if issued_by else "",
        "issued_at": iso(issue.issued_at), "due_at": iso(issue.due_at),
        "returned_at": iso(issue.returned_at),
        "return_condition": issue.return_condition,
        "return_notes": issue.return_notes or "",
        "is_sample": bool(issue.is_sample),
        "overdue": bool(issue.returned_at is None and aware(issue.due_at) < now()),
        "status": "returned" if issue.returned_at else ("overdue" if aware(issue.due_at) < now() else "active"),
    }


# ---------------------------------------------------------------- auth
ALLOWED_WHILE_MUST_CHANGE = {"/api/auth/me", "/api/auth/change-password", "/api/auth/logout"}


def get_current_user(request: Request, authorization: str = Header(default=""),
                     db: DBSession = Depends(get_db)) -> User:
    token = authorization[7:] if authorization.lower().startswith("bearer ") else ""
    payload = parse_token(token) if token else None
    if not payload:
        raise HTTPException(401, "Please log in.")
    user = db.get(User, payload.get("uid"))
    if not user or not user.is_active or user.token_version != payload.get("tv"):
        raise HTTPException(401, "Session expired. Please log in again.")
    if user.must_change_password and request.url.path not in ALLOWED_WHILE_MUST_CHANGE:
        raise HTTPException(403, "You must change your temporary password before continuing.")
    return user


def require_role(*roles):
    def dep(user: User = Depends(get_current_user)) -> User:
        if user.role not in roles:
            raise HTTPException(403, f"This action requires role: {' or '.join(roles)}.")
        return user
    return dep


class LoginIn(BaseModel):
    email: str
    password: str


class ChangePasswordIn(BaseModel):
    current_password: str
    new_password: str


class AdminSetupIn(BaseModel):
    email: str
    setup_token: str
    new_password: str


# One-time admin setup: only active while SETUP_TOKEN is set in the
# environment, and only for an admin who still has a temporary password
# (must_change_password). Every rejection returns the same generic error so
# the endpoint reveals nothing about tokens, accounts or setup state.
_SETUP_GENERIC_ERROR = "Setup could not be completed. Check the details and try again."
_SETUP_MAX_FAILURES = 10
_SETUP_WINDOW_SECONDS = 15 * 60
_setup_failures: dict = {}


def _setup_rate_limited(key: str) -> bool:
    cutoff = time_module.time() - _SETUP_WINDOW_SECONDS
    attempts = [t for t in _setup_failures.get(key, []) if t > cutoff]
    _setup_failures[key] = attempts
    return len(attempts) >= _SETUP_MAX_FAILURES


def _setup_record_failure(key: str):
    _setup_failures.setdefault(key, []).append(time_module.time())


@app.get("/api/health")
def health(db: DBSession = Depends(get_db)):
    return {
        "ok": True,
        "service": "tarcin-lab-kit-manager",
        "database": "postgres" if IS_POSTGRES else "sqlite",
        "persistent": bool(IS_POSTGRES),
        "secret_configured": bool(os.getenv("APP_SECRET")),
        "setup_required": db.query(User).count() == 0,
        "sample_data_present": db.query(Component).filter(Component.is_sample.is_(True)).count() > 0,
    }


@app.post("/api/auth/login")
def login(body: LoginIn, db: DBSession = Depends(get_db)):
    user = db.query(User).filter(User.email == body.email.strip().lower()).first()
    if not user or not user.is_active or not verify_password(body.password, user.password_hash):
        raise HTTPException(401, "Invalid email or password.")
    return {"token": make_token(user.id, user.token_version), "user": user_dict(user)}


@app.get("/api/auth/me")
def me(user: User = Depends(get_current_user)):
    return {"user": user_dict(user)}


@app.post("/api/auth/logout")
def logout(user: User = Depends(get_current_user)):
    return {"ok": True}


@app.post("/api/auth/change-password")
def change_password(body: ChangePasswordIn, user: User = Depends(get_current_user),
                    db: DBSession = Depends(get_db)):
    if not verify_password(body.current_password, user.password_hash):
        raise HTTPException(400, "Current password is incorrect.")
    problem = validate_password_strength(body.new_password)
    if problem:
        raise HTTPException(400, problem)
    if body.new_password == body.current_password:
        raise HTTPException(400, "New password must be different from the current password.")
    user.password_hash = hash_password(body.new_password)
    user.must_change_password = False
    user.token_version += 1  # invalidate every older session
    db.commit()
    return {"ok": True, "token": make_token(user.id, user.token_version), "user": user_dict(user)}


@app.post("/api/setup/admin-password")
def setup_admin_password(body: AdminSetupIn, request: Request,
                         db: DBSession = Depends(get_db)):
    """One-time admin password setup.

    Lets the account owner set their own admin password (e.g. filled from a
    password manager) without any temporary password being shared. Active
    only while SETUP_TOKEN is set; remove that env var after setup. Works
    once per admin: after success must_change_password is false, so the
    same token can never set the password again.
    """
    client_ip = request.client.host if request.client else "unknown"
    if _setup_rate_limited(client_ip):
        raise HTTPException(400, _SETUP_GENERIC_ERROR)

    expected_token = os.getenv("SETUP_TOKEN", "").strip()
    user = db.query(User).filter(
        User.email == body.email.strip().lower()).first()
    eligible = bool(
        expected_token
        and hmac.compare_digest(body.setup_token.strip(), expected_token)
        and user
        and user.is_active
        and user.role == "admin"
        and user.must_change_password
    )
    if not eligible:
        _setup_record_failure(client_ip)
        raise HTTPException(400, _SETUP_GENERIC_ERROR)

    problem = validate_password_strength(body.new_password)
    if problem:
        raise HTTPException(400, problem)
    if verify_password(body.new_password, user.password_hash):
        raise HTTPException(
            400, "New password must be different from the temporary password.")

    user.password_hash = hash_password(body.new_password)
    user.must_change_password = False
    user.token_version += 1  # invalidate every older session
    log_tx(db, type="admin_setup", user=user,
           note=f"Admin password set via one-time setup for {user.email}.")
    db.commit()
    return {"ok": True,
            "message": "Admin password set. Sign in with your new password."}


# ---------------------------------------------------------------- components
class ComponentIn(BaseModel):
    name: str
    category: str = "other"
    total_qty: int = Field(ge=0)
    min_stock: int = Field(default=0, ge=0)
    location: str = ""
    notes: str = ""


@app.get("/api/components")
def list_components(q: str = "", category: str = "", user: User = Depends(get_current_user),
                    db: DBSession = Depends(get_db)):
    query = db.query(Component).filter(Component.is_active.is_(True))
    if q:
        query = query.filter(Component.name.ilike(f"%{q}%"))
    if category:
        query = query.filter(Component.category == category)
    issued = issued_map(db)
    items = [component_dict(c, issued) for c in query.order_by(Component.category, Component.name).all()]
    return {"components": items, "categories": list(CATEGORIES)}


@app.post("/api/components")
def create_component(body: ComponentIn, user: User = Depends(require_role("admin", "staff")),
                     db: DBSession = Depends(get_db)):
    if not body.name.strip():
        raise HTTPException(400, "Component name is required.")
    if body.category not in CATEGORIES:
        raise HTTPException(400, f"Category must be one of: {', '.join(CATEGORIES)}")
    comp = Component(name=body.name.strip(), category=body.category, total_qty=body.total_qty,
                     min_stock=body.min_stock, location=body.location.strip(),
                     notes=body.notes.strip())
    db.add(comp)
    db.flush()
    log_tx(db, component_id=comp.id, type="add", quantity=comp.total_qty, user=user,
           note=f"Component '{comp.name}' added with {comp.total_qty} units.")
    db.commit()
    return {"component": component_dict(comp, issued_map(db))}


@app.put("/api/components/{component_id}")
def update_component(component_id: str, body: ComponentIn,
                     user: User = Depends(require_role("admin", "staff")),
                     db: DBSession = Depends(get_db)):
    comp = db.get(Component, component_id)
    if not comp or not comp.is_active:
        raise HTTPException(404, "Component not found.")
    if body.category not in CATEGORIES:
        raise HTTPException(400, f"Category must be one of: {', '.join(CATEGORIES)}")
    issued = issued_map(db)
    unavailable = issued.get(comp.id, 0) + comp.damaged_qty + comp.repair_qty + comp.missing_qty
    if body.total_qty < unavailable:
        raise HTTPException(400, f"Total quantity cannot be below {unavailable} "
                                 f"(units currently issued/damaged/in repair/missing).")
    old_total = comp.total_qty
    comp.name = body.name.strip() or comp.name
    comp.category = body.category
    comp.total_qty = body.total_qty
    comp.min_stock = body.min_stock
    comp.location = body.location.strip()
    comp.notes = body.notes.strip()
    if body.total_qty != old_total:
        log_tx(db, component_id=comp.id, type="correction",
               quantity=body.total_qty - old_total, user=user,
               note=f"Total quantity corrected {old_total} -> {body.total_qty} for '{comp.name}'.")
    db.commit()
    return {"component": component_dict(comp, issued_map(db))}


@app.delete("/api/components/{component_id}")
def delete_component(component_id: str, user: User = Depends(require_role("admin")),
                     db: DBSession = Depends(get_db)):
    comp = db.get(Component, component_id)
    if not comp or not comp.is_active:
        raise HTTPException(404, "Component not found.")
    active = (db.query(Issue).filter(Issue.component_id == comp.id,
                                     Issue.returned_at.is_(None)).count())
    if active:
        raise HTTPException(400, "Cannot remove a component with active issues. Return them first.")
    # Soft delete: history and audit rows stay intact.
    comp.is_active = False
    log_tx(db, component_id=comp.id, type="correction", quantity=0, user=user,
           note=f"Component '{comp.name}' retired (soft delete, history preserved).")
    db.commit()
    return {"ok": True, "message": f"'{comp.name}' retired. Its history is preserved."}


@app.get("/api/components/import-template.xlsx")
def import_template(user: User = Depends(get_current_user)):
    data = make_excel("Component Import Template",
                      ["name", "category", "total_qty", "min_stock", "location"],
                      [["ESP32 Dev Board", "controller", 25, 5, "Shelf A1"],
                       ["Ultrasonic Sensor HC-SR04", "sensor", 30, 8, "Shelf B1"]])
    return Response(data, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": "attachment; filename=component-import-template.xlsx"})


@app.post("/api/components/import")
async def import_components(file: UploadFile = File(...),
                            user: User = Depends(require_role("admin", "staff")),
                            db: DBSession = Depends(get_db)):
    from openpyxl import load_workbook
    raw = await file.read()
    if len(raw) > 5 * 1024 * 1024:
        raise HTTPException(400, "File too large (max 5 MB).")
    try:
        wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
    except Exception:
        raise HTTPException(400, "Could not read that file. Please upload a valid .xlsx file.")
    if not rows:
        raise HTTPException(400, "The file is empty.")
    header = [str(h).strip().lower().replace(" ", "_") if h is not None else "" for h in rows[0]]
    aliases = {"name": "name", "component": "name", "component_name": "name",
               "category": "category", "total_qty": "total_qty", "quantity": "total_qty",
               "qty": "total_qty", "total": "total_qty", "min_stock": "min_stock",
               "minimum_stock": "min_stock", "location": "location", "shelf": "location"}
    col = {}
    for idx, h in enumerate(header):
        if h in aliases and aliases[h] not in col:
            col[aliases[h]] = idx
    if "name" not in col or "total_qty" not in col:
        raise HTTPException(400, "Excel must have 'name' and 'total_qty' columns. "
                                 "Download the template to see the format.")
    created = updated = 0
    errors = []
    issued = issued_map(db)
    for row_no, row in enumerate(rows[1:], start=2):
        if row is None or all(v is None or str(v).strip() == "" for v in row):
            continue
        def cell(key, default=""):
            idx = col.get(key)
            if idx is None or idx >= len(row) or row[idx] is None:
                return default
            return row[idx]
        name = str(cell("name")).strip()
        if not name:
            errors.append({"row": row_no, "error": "Name is empty."})
            continue
        try:
            total_qty = int(float(cell("total_qty")))
            min_stock = int(float(cell("min_stock", 0) or 0))
        except (TypeError, ValueError):
            errors.append({"row": row_no, "error": f"'{name}': quantity must be a number."})
            continue
        if total_qty < 0 or min_stock < 0:
            errors.append({"row": row_no, "error": f"'{name}': quantity cannot be negative."})
            continue
        category = str(cell("category", "other")).strip().lower() or "other"
        if category not in CATEGORIES:
            errors.append({"row": row_no, "error": f"'{name}': unknown category '{category}'. "
                                                   f"Use one of: {', '.join(CATEGORIES)}"})
            continue
        location = str(cell("location")).strip()
        existing = (db.query(Component)
                    .filter(func.lower(Component.name) == name.lower(),
                            Component.is_active.is_(True)).first())
        if existing:
            unavailable = (issued.get(existing.id, 0) + existing.damaged_qty
                           + existing.repair_qty + existing.missing_qty)
            if total_qty < unavailable:
                errors.append({"row": row_no, "error": f"'{name}': total {total_qty} is below "
                                                       f"{unavailable} units already issued/damaged/in repair/missing."})
                continue
            old = existing.total_qty
            existing.total_qty = total_qty
            existing.category = category
            existing.min_stock = min_stock
            if location:
                existing.location = location
            log_tx(db, component_id=existing.id, type="import", quantity=total_qty - old,
                   user=user, note=f"Excel import updated '{name}' total {old} -> {total_qty}.")
            updated += 1
        else:
            comp = Component(name=name, category=category, total_qty=total_qty,
                             min_stock=min_stock, location=location)
            db.add(comp)
            db.flush()
            log_tx(db, component_id=comp.id, type="import", quantity=total_qty, user=user,
                   note=f"Excel import added '{name}' with {total_qty} units.")
            updated += 0
            created += 1
    db.commit()
    return {"created": created, "updated": updated, "errors": errors,
            "message": f"Import finished: {created} added, {updated} updated, {len(errors)} row(s) skipped."}


# ---------------------------------------------------------------- kits
class KitItemIn(BaseModel):
    component_id: str
    quantity: int = Field(ge=1)


class KitIn(BaseModel):
    name: str
    kit_code: str = ""
    location: str = ""
    notes: str = ""
    items: list[KitItemIn]


def next_kit_code(db) -> str:
    codes = [k.kit_code for k in db.query(Kit).all()]
    nums = []
    for code in codes:
        tail = code.rsplit("-", 1)[-1]
        if tail.isdigit():
            nums.append(int(tail))
    return f"TRC-KIT-{(max(nums) + 1 if nums else 1):03d}"


@app.get("/api/kits")
def list_kits(user: User = Depends(get_current_user), db: DBSession = Depends(get_db)):
    kits = db.query(Kit).filter(Kit.status != "retired").order_by(Kit.kit_code).all()
    return {"kits": [kit_dict(db, k) for k in kits]}


@app.post("/api/kits")
def create_kit(body: KitIn, user: User = Depends(require_role("admin", "staff")),
               db: DBSession = Depends(get_db)):
    if not body.name.strip():
        raise HTTPException(400, "Kit name is required.")
    if not body.items:
        raise HTTPException(400, "Add at least one component to the kit.")
    code = body.kit_code.strip().upper() or next_kit_code(db)
    if db.query(Kit).filter(Kit.kit_code == code).first():
        raise HTTPException(400, f"Kit code {code} already exists.")
    kit = Kit(kit_code=code, name=body.name.strip(), location=body.location.strip(),
              notes=body.notes.strip(), status="available")
    db.add(kit)
    db.flush()
    for item in body.items:
        comp = db.get(Component, item.component_id)
        if not comp or not comp.is_active:
            db.rollback()
            raise HTTPException(400, "One of the selected components was not found.")
        db.add(KitItem(kit_id=kit.id, component_id=comp.id, quantity=item.quantity))
    log_tx(db, kit_id=kit.id, type="kit_create", quantity=1, user=user,
           note=f"Kit {code} '{kit.name}' created.")
    db.commit()
    db.refresh(kit)
    return {"kit": kit_dict(db, kit)}


@app.get("/api/kits/by-code/{kit_code}")
def kit_by_code(kit_code: str, user: User = Depends(get_current_user),
                db: DBSession = Depends(get_db)):
    kit = db.query(Kit).filter(func.upper(Kit.kit_code) == kit_code.strip().upper()).first()
    if not kit or kit.status == "retired":
        raise HTTPException(404, f"Kit {kit_code} not found.")
    return {"kit": kit_dict(db, kit)}


def qr_png(url: str) -> bytes:
    img = qrcode.make(url, box_size=10, border=2)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def public_base(request: Request) -> str:
    return os.getenv("PUBLIC_BASE_URL", "").rstrip("/") or str(request.base_url).rstrip("/")


@app.get("/api/kits/{kit_id}/qr.png")
def kit_qr(kit_id: str, request: Request, user: User = Depends(get_current_user),
           db: DBSession = Depends(get_db)):
    kit = db.get(Kit, kit_id)
    if not kit:
        raise HTTPException(404, "Kit not found.")
    url = f"{public_base(request)}/k/{kit.kit_code}"
    return Response(qr_png(url), media_type="image/png",
                    headers={"Content-Disposition": f"inline; filename={kit.kit_code}-qr.png"})


@app.get("/api/kits/labels.pdf")
def kit_labels(request: Request, user: User = Depends(get_current_user),
               db: DBSession = Depends(get_db)):
    kits = db.query(Kit).filter(Kit.status != "retired").order_by(Kit.kit_code).all()
    base = public_base(request)
    data = make_kit_labels_pdf([(k.kit_code, k.name, qr_png(f"{base}/k/{k.kit_code}")) for k in kits])
    return Response(data, media_type="application/pdf",
                    headers={"Content-Disposition": "attachment; filename=kit-qr-labels.pdf"})


@app.post("/api/kits/{kit_id}/repair-complete")
def kit_repair_complete(kit_id: str, user: User = Depends(require_role("admin", "staff")),
                        db: DBSession = Depends(get_db)):
    kit = db.get(Kit, kit_id)
    if not kit:
        raise HTTPException(404, "Kit not found.")
    if kit.status != "repair":
        raise HTTPException(400, f"Kit {kit.kit_code} is not in repair (status: {kit.status}).")
    for item in kit.items:
        comp = item.component
        comp.repair_qty = max(0, comp.repair_qty - item.quantity)
        log_tx(db, component_id=comp.id, kit_id=kit.id, type="repair_done",
               quantity=item.quantity, user=user,
               note=f"Repair completed for {kit.kit_code}; {item.quantity} x {comp.name} back in stock.")
    kit.status = "available"
    db.commit()
    return {"kit": kit_dict(db, kit)}


@app.post("/api/kits/{kit_id}/resolve-incomplete")
def kit_resolve_incomplete(kit_id: str, user: User = Depends(require_role("admin", "staff")),
                           db: DBSession = Depends(get_db)):
    """Missing items have been replaced/restocked: clear the missing record."""
    kit = db.get(Kit, kit_id)
    if not kit:
        raise HTTPException(404, "Kit not found.")
    if kit.status != "incomplete":
        raise HTTPException(400, f"Kit {kit.kit_code} is not incomplete (status: {kit.status}).")
    for item in kit.items:
        comp = item.component
        cleared = min(comp.missing_qty, item.quantity)
        if cleared:
            comp.missing_qty -= cleared
            log_tx(db, component_id=comp.id, kit_id=kit.id, type="correction",
                   quantity=cleared, user=user,
                   note=f"Missing {cleared} x {comp.name} from {kit.kit_code} replaced/restocked; kit complete again.")
    kit.status = "available"
    db.commit()
    return {"kit": kit_dict(db, kit)}


@app.delete("/api/kits/{kit_id}")
def retire_kit(kit_id: str, user: User = Depends(require_role("admin")),
               db: DBSession = Depends(get_db)):
    kit = db.get(Kit, kit_id)
    if not kit or kit.status == "retired":
        raise HTTPException(404, "Kit not found.")
    if kit.status == "issued":
        raise HTTPException(400, "Cannot retire a kit that is currently issued. Return it first.")
    kit.status = "retired"
    log_tx(db, kit_id=kit.id, type="kit_retire", quantity=0, user=user,
           note=f"Kit {kit.kit_code} retired (history preserved).")
    db.commit()
    return {"ok": True, "message": f"Kit {kit.kit_code} retired. Its history is preserved."}


# ---------------------------------------------------------------- issues
class IssueIn(BaseModel):
    kit_code: str = ""
    kit_id: str = ""
    component_id: str = ""
    quantity: int = Field(default=1, ge=1)
    issued_to_name: str
    issued_to_phone: str = ""
    college: str = ""
    team: str = ""
    purpose: str = ""
    due_at: str


class ReturnIn(BaseModel):
    condition: str  # good|damaged|missing
    notes: str = ""


@app.post("/api/issues")
def create_issue(body: IssueIn, user: User = Depends(get_current_user),
                 db: DBSession = Depends(get_db)):
    if not body.issued_to_name.strip():
        raise HTTPException(400, "Issued-to name is required.")
    due_at = parse_dt(body.due_at)
    issued = issued_map(db)

    kit = None
    if body.kit_code.strip() or body.kit_id:
        if body.kit_id:
            kit = db.get(Kit, body.kit_id)
        else:
            kit = (db.query(Kit)
                   .filter(func.upper(Kit.kit_code) == body.kit_code.strip().upper()).first())
        if not kit or kit.status == "retired":
            raise HTTPException(404, "Kit not found.")
        if kit.status == "issued":
            active = (db.query(Issue).filter(Issue.kit_id == kit.id,
                                             Issue.returned_at.is_(None)).first())
            who = active.issued_to_name if active else "someone"
            raise HTTPException(409, f"Kit {kit.kit_code} is already issued to {who}. "
                                     "It cannot be issued again until returned.")
        if kit.status != "available":
            raise HTTPException(409, f"Kit {kit.kit_code} is not available (status: {kit.status}).")
        shortages = []
        for item in kit.items:
            avail = available_qty(item.component, issued)
            if avail < item.quantity:
                shortages.append(f"{item.component.name} (need {item.quantity}, available {avail})")
        if shortages:
            raise HTTPException(409, "Cannot issue this kit — components are short: "
                                     + "; ".join(shortages))
        issue = Issue(kit_id=kit.id, quantity=1,
                      issued_to_name=body.issued_to_name.strip(),
                      issued_to_phone=body.issued_to_phone.strip(),
                      college=body.college.strip(), team=body.team.strip(),
                      purpose=body.purpose.strip(), issued_by_id=user.id, due_at=due_at)
        kit.status = "issued"
        db.add(issue)
        db.flush()
        for item in kit.items:
            log_tx(db, component_id=item.component_id, kit_id=kit.id, type="issue",
                   quantity=item.quantity, user=user,
                   note=f"Kit {kit.kit_code} issued to {issue.issued_to_name} "
                        f"({item.quantity} x {item.component.name}).")
        db.commit()
        return {"issue": issue_dict(db, issue),
                "message": f"Kit {kit.kit_code} issued to {issue.issued_to_name}."}

    if body.component_id:
        comp = db.get(Component, body.component_id)
        if not comp or not comp.is_active:
            raise HTTPException(404, "Component not found.")
        avail = available_qty(comp, issued)
        if body.quantity > avail:
            raise HTTPException(409, f"Cannot issue {body.quantity} x {comp.name}: "
                                     f"only {avail} available.")
        issue = Issue(component_id=comp.id, quantity=body.quantity,
                      issued_to_name=body.issued_to_name.strip(),
                      issued_to_phone=body.issued_to_phone.strip(),
                      college=body.college.strip(), team=body.team.strip(),
                      purpose=body.purpose.strip(), issued_by_id=user.id, due_at=due_at)
        db.add(issue)
        db.flush()
        log_tx(db, component_id=comp.id, type="issue", quantity=body.quantity, user=user,
               note=f"{body.quantity} x {comp.name} issued to {issue.issued_to_name}.")
        db.commit()
        return {"issue": issue_dict(db, issue),
                "message": f"{body.quantity} x {comp.name} issued to {issue.issued_to_name}."}

    raise HTTPException(400, "Select a kit or a component to issue.")


@app.get("/api/issues")
def list_issues(status: str = "active", user: User = Depends(get_current_user),
                db: DBSession = Depends(get_db)):
    query = db.query(Issue)
    if status == "active":
        query = query.filter(Issue.returned_at.is_(None))
    elif status == "returned":
        query = query.filter(Issue.returned_at.isnot(None))
    elif status == "overdue":
        query = query.filter(Issue.returned_at.is_(None), Issue.due_at < now())
    elif status != "all":
        raise HTTPException(400, "status must be active, returned, overdue or all.")
    issues = query.order_by(Issue.issued_at.desc()).limit(500).all()
    return {"issues": [issue_dict(db, i) for i in issues]}


@app.post("/api/issues/{issue_id}/return")
def return_issue(issue_id: str, body: ReturnIn, user: User = Depends(get_current_user),
                 db: DBSession = Depends(get_db)):
    if body.condition not in ("good", "damaged", "missing"):
        raise HTTPException(400, "Condition must be good, damaged or missing.")
    issue = db.get(Issue, issue_id)
    if not issue:
        raise HTTPException(404, "Issue record not found.")
    if issue.returned_at is not None:
        raise HTTPException(409, "This issue has already been returned.")
    issue.returned_at = now()
    issue.returned_by_id = user.id
    issue.return_condition = body.condition
    issue.return_notes = body.notes.strip()

    if issue.kit_id:
        kit = issue.kit
        for item in kit.items:
            comp = item.component
            if body.condition == "damaged":
                comp.repair_qty += item.quantity
                log_tx(db, component_id=comp.id, kit_id=kit.id, type="damage",
                       quantity=item.quantity, user=user,
                       note=f"Kit {kit.kit_code} returned damaged by {issue.issued_to_name}; "
                            f"{item.quantity} x {comp.name} moved to repair.")
            elif body.condition == "missing":
                comp.missing_qty += item.quantity
                log_tx(db, component_id=comp.id, kit_id=kit.id, type="missing",
                       quantity=item.quantity, user=user,
                       note=f"Kit {kit.kit_code} returned with missing items by "
                            f"{issue.issued_to_name}; {item.quantity} x {comp.name} recorded missing.")
            else:
                log_tx(db, component_id=comp.id, kit_id=kit.id, type="return",
                       quantity=item.quantity, user=user,
                       note=f"Kit {kit.kit_code} returned in good condition by {issue.issued_to_name}.")
        kit.status = {"good": "available", "damaged": "repair", "missing": "incomplete"}[body.condition]
        message = f"Kit {kit.kit_code} returned ({body.condition})."
    else:
        comp = issue.component
        if body.condition == "damaged":
            comp.repair_qty += issue.quantity
            log_tx(db, component_id=comp.id, type="damage", quantity=issue.quantity, user=user,
                   note=f"{issue.quantity} x {comp.name} returned damaged by "
                        f"{issue.issued_to_name}; moved to repair.")
        elif body.condition == "missing":
            comp.missing_qty += issue.quantity
            log_tx(db, component_id=comp.id, type="missing", quantity=issue.quantity, user=user,
                   note=f"{issue.quantity} x {comp.name} recorded missing against "
                        f"{issue.issued_to_name}.")
        else:
            log_tx(db, component_id=comp.id, type="return", quantity=issue.quantity, user=user,
                   note=f"{issue.quantity} x {comp.name} returned in good condition by "
                        f"{issue.issued_to_name}.")
        message = f"{issue.quantity} x {comp.name} returned ({body.condition})."
    db.commit()
    return {"issue": issue_dict(db, issue), "message": message}


# ---------------------------------------------------------------- workshops
class WorkshopItemIn(BaseModel):
    component_id: str
    per_team_qty: int = Field(ge=1)


class WorkshopIn(BaseModel):
    college: str
    topic: str
    workshop_date: str
    students: int = Field(ge=1)
    team_size: int = Field(ge=1)
    spare_percent: int = Field(default=10, ge=0, le=100)
    items: list[WorkshopItemIn]


def packing_rows(db, workshop: Workshop) -> list:
    issued = issued_map(db)
    rows = []
    for item in workshop.items:
        comp = item.component
        avail = available_qty(comp, issued)
        needed = item.required_qty + item.spare_qty
        rows.append({
            "item_id": item.id, "component_id": comp.id, "component_name": comp.name,
            "category": comp.category, "location": comp.location,
            "per_team_qty": item.per_team_qty, "required_qty": item.required_qty,
            "spare_qty": item.spare_qty, "total_needed": needed,
            "available_qty": avail, "shortage": max(0, needed - avail),
            "packed_qty": item.packed_qty,
        })
    return rows


def workshop_dict(db, workshop: Workshop, with_items=False) -> dict:
    teams = math.ceil(workshop.students / workshop.team_size)
    data = {
        "id": workshop.id, "college": workshop.college, "topic": workshop.topic,
        "workshop_date": workshop.workshop_date, "students": workshop.students,
        "team_size": workshop.team_size, "teams": teams,
        "spare_percent": workshop.spare_percent, "created_at": iso(workshop.created_at),
    }
    if with_items:
        rows = packing_rows(db, workshop)
        data["items"] = rows
        data["shortages"] = [r for r in rows if r["shortage"] > 0]
        data["ready"] = len(data["shortages"]) == 0
    return data


@app.post("/api/workshops")
def create_workshop(body: WorkshopIn, user: User = Depends(require_role("admin", "staff")),
                    db: DBSession = Depends(get_db)):
    if not body.college.strip() or not body.topic.strip():
        raise HTTPException(400, "College and topic are required.")
    if not body.items:
        raise HTTPException(400, "Select at least one component for the per-team kit.")
    parse_dt(body.workshop_date)  # validates format
    teams = math.ceil(body.students / body.team_size)
    workshop = Workshop(college=body.college.strip(), topic=body.topic.strip(),
                        workshop_date=body.workshop_date, students=body.students,
                        team_size=body.team_size, spare_percent=body.spare_percent,
                        created_by_id=user.id)
    db.add(workshop)
    db.flush()
    for item in body.items:
        comp = db.get(Component, item.component_id)
        if not comp or not comp.is_active:
            db.rollback()
            raise HTTPException(400, "One of the selected components was not found.")
        required = item.per_team_qty * teams
        spare = math.ceil(required * body.spare_percent / 100)
        db.add(WorkshopItem(workshop_id=workshop.id, component_id=comp.id,
                            per_team_qty=item.per_team_qty, required_qty=required,
                            spare_qty=spare, packed_qty=0))
    db.commit()
    db.refresh(workshop)
    return {"workshop": workshop_dict(db, workshop, with_items=True)}


@app.get("/api/workshops")
def list_workshops(user: User = Depends(get_current_user), db: DBSession = Depends(get_db)):
    workshops = db.query(Workshop).order_by(Workshop.workshop_date.desc()).all()
    return {"workshops": [workshop_dict(db, w, with_items=True) for w in workshops]}


@app.get("/api/workshops/{workshop_id}")
def get_workshop(workshop_id: str, user: User = Depends(get_current_user),
                 db: DBSession = Depends(get_db)):
    workshop = db.get(Workshop, workshop_id)
    if not workshop:
        raise HTTPException(404, "Workshop not found.")
    return {"workshop": workshop_dict(db, workshop, with_items=True)}


class PackedIn(BaseModel):
    items: list[dict]


@app.put("/api/workshops/{workshop_id}/packed")
def update_packed(workshop_id: str, body: PackedIn,
                  user: User = Depends(require_role("admin", "staff", "intern")),
                  db: DBSession = Depends(get_db)):
    workshop = db.get(Workshop, workshop_id)
    if not workshop:
        raise HTTPException(404, "Workshop not found.")
    by_id = {item.id: item for item in workshop.items}
    for entry in body.items:
        item = by_id.get(entry.get("item_id"))
        if item is not None:
            item.packed_qty = max(0, int(entry.get("packed_qty", 0)))
    db.commit()
    return {"workshop": workshop_dict(db, workshop, with_items=True)}


def _packing_report_rows(db, workshop):
    rows = packing_rows(db, workshop)
    return [[r["component_name"], r["location"], r["per_team_qty"], r["required_qty"],
             r["spare_qty"], r["total_needed"], r["available_qty"],
             r["shortage"] if r["shortage"] else "OK", r["packed_qty"],
             "☐ Packed"] for r in rows]


PACKING_HEADERS = ["Component", "Location", "Per Team", "Required", "Spare",
                   "Total Needed", "Available", "Shortage", "Packed", "Check"]


@app.get("/api/workshops/{workshop_id}/packing.xlsx")
def packing_xlsx(workshop_id: str, user: User = Depends(get_current_user),
                 db: DBSession = Depends(get_db)):
    workshop = db.get(Workshop, workshop_id)
    if not workshop:
        raise HTTPException(404, "Workshop not found.")
    data = make_excel(f"Packing — {workshop.college}", PACKING_HEADERS,
                      _packing_report_rows(db, workshop))
    return Response(data, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f"attachment; filename=packing-{workshop_id[:8]}.xlsx"})


@app.get("/api/workshops/{workshop_id}/packing.pdf")
def packing_pdf(workshop_id: str, user: User = Depends(get_current_user),
                db: DBSession = Depends(get_db)):
    workshop = db.get(Workshop, workshop_id)
    if not workshop:
        raise HTTPException(404, "Workshop not found.")
    teams = math.ceil(workshop.students / workshop.team_size)
    subtitle = (f"{workshop.college} · {workshop.topic} · {workshop.workshop_date} · "
                f"{workshop.students} students · {teams} teams of {workshop.team_size} · "
                f"spare {workshop.spare_percent}%")
    data = make_pdf("Workshop Packing Checklist", subtitle, PACKING_HEADERS,
                    _packing_report_rows(db, workshop))
    return Response(data, media_type="application/pdf",
                    headers={"Content-Disposition": f"attachment; filename=packing-{workshop_id[:8]}.pdf"})


# ---------------------------------------------------------------- dashboard & audit
@app.get("/api/dashboard")
def dashboard(user: User = Depends(get_current_user), db: DBSession = Depends(get_db)):
    issued = issued_map(db)
    components = db.query(Component).filter(Component.is_active.is_(True)).all()
    comp_dicts = [component_dict(c, issued) for c in components]
    kits = db.query(Kit).filter(Kit.status != "retired").all()
    active_issues = db.query(Issue).filter(Issue.returned_at.is_(None)).all()
    overdue = [i for i in active_issues if aware(i.due_at) < now()]
    recent = (db.query(StockTransaction).order_by(StockTransaction.created_at.desc())
              .limit(12).all())
    user_names = {u.id: u.name for u in db.query(User).all()}
    return {
        "totals": {
            "component_types": len(components),
            "total_units": sum(c.total_qty for c in components),
            "available_units": sum(d["available_qty"] for d in comp_dicts),
            "issued_units": sum(d["issued_qty"] for d in comp_dicts),
            "kits_total": len(kits),
            "kits_available": sum(1 for k in kits if k.status == "available"),
            "kits_issued": sum(1 for k in kits if k.status == "issued"),
            "kits_repair": sum(1 for k in kits if k.status == "repair"),
            "kits_incomplete": sum(1 for k in kits if k.status == "incomplete"),
            "active_issues": len(active_issues),
            "overdue": len(overdue),
            "low_stock": sum(1 for d in comp_dicts if d["low_stock"]),
            "damaged_units": sum(c.damaged_qty + c.repair_qty for c in components),
            "missing_units": sum(c.missing_qty for c in components),
        },
        "alerts": {
            "overdue": [issue_dict(db, i) for i in sorted(overdue, key=lambda x: aware(x.due_at))],
            "low_stock": [d for d in comp_dicts if d["low_stock"]],
            "kits_needing_attention": [kit_dict(db, k) for k in kits
                                       if k.status in ("repair", "incomplete")],
        },
        "recent_activity": [{
            "id": t.id, "type": t.type, "quantity": t.quantity, "note": t.note,
            "component_name": t.component.name if t.component else None,
            "kit_code": t.kit.kit_code if t.kit else None,
            "done_by": user_names.get(t.done_by_id, "System"),
            "created_at": iso(t.created_at),
        } for t in recent],
        "sample_data_present": any(c.is_sample for c in components),
    }


@app.get("/api/audit")
def audit(limit: int = 200, user: User = Depends(require_role("admin", "staff")),
          db: DBSession = Depends(get_db)):
    rows = (db.query(StockTransaction).order_by(StockTransaction.created_at.desc())
            .limit(min(limit, 1000)).all())
    user_names = {u.id: u.name for u in db.query(User).all()}
    return {"transactions": [{
        "id": t.id, "type": t.type, "quantity": t.quantity, "note": t.note,
        "component_name": t.component.name if t.component else None,
        "kit_code": t.kit.kit_code if t.kit else None,
        "done_by": user_names.get(t.done_by_id, "System"),
        "created_at": iso(t.created_at),
    } for t in rows]}


# ---------------------------------------------------------------- reports
def report_data(db, kind: str):
    issued = issued_map(db)
    if kind == "stock":
        headers = ["Component", "Category", "Location", "Total", "Issued", "Damaged",
                   "In Repair", "Missing", "Available", "Min Stock", "Status"]
        rows = []
        for c in (db.query(Component).filter(Component.is_active.is_(True))
                  .order_by(Component.category, Component.name).all()):
            d = component_dict(c, issued)
            rows.append([d["name"], d["category"], d["location"], d["total_qty"],
                         d["issued_qty"], d["damaged_qty"], d["repair_qty"], d["missing_qty"],
                         d["available_qty"], d["min_stock"],
                         "LOW STOCK" if d["low_stock"] else "OK"])
        return "Stock Report", headers, rows
    if kind == "issues":
        headers = ["Item", "Quantity", "Issued To", "Phone", "College", "Team", "Purpose",
                   "Issued By", "Issued At", "Due At", "Returned At", "Condition", "Status"]
        rows = []
        for i in db.query(Issue).order_by(Issue.issued_at.desc()).all():
            d = issue_dict(db, i)
            item = (f"{d['kit_code']} — {d['kit_name']}" if d["kit_code"] else d["component_name"])
            rows.append([item, d["quantity"], d["issued_to_name"], d["issued_to_phone"],
                         d["college"], d["team"], d["purpose"], d["issued_by"],
                         (d["issued_at"] or "")[:16].replace("T", " "),
                         (d["due_at"] or "")[:16].replace("T", " "),
                         (d["returned_at"] or "")[:16].replace("T", " "),
                         d["return_condition"] or "", d["status"]])
        return "Issue & Return History", headers, rows
    if kind == "damage":
        headers = ["Date", "Type", "Component", "Kit", "Quantity", "Recorded By", "Note"]
        user_names = {u.id: u.name for u in db.query(User).all()}
        rows = []
        txs = (db.query(StockTransaction)
               .filter(StockTransaction.type.in_(["damage", "missing", "repair_start", "repair_done"]))
               .order_by(StockTransaction.created_at.desc()).all())
        for t in txs:
            rows.append([(iso(t.created_at) or "")[:16].replace("T", " "), t.type,
                         t.component.name if t.component else "",
                         t.kit.kit_code if t.kit else "", t.quantity,
                         user_names.get(t.done_by_id, "System"), t.note])
        return "Damage & Repair Report", headers, rows
    raise HTTPException(404, "Unknown report. Use stock, issues or damage.")


@app.get("/api/reports/{kind}.{fmt}")
def download_report(kind: str, fmt: str, user: User = Depends(get_current_user),
                    db: DBSession = Depends(get_db)):
    if fmt not in ("xlsx", "pdf"):
        raise HTTPException(404, "Format must be xlsx or pdf.")
    title, headers, rows = report_data(db, kind)
    if fmt == "xlsx":
        data = make_excel(title, headers, rows)
        return Response(data, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        headers={"Content-Disposition": f"attachment; filename={kind}-report.xlsx"})
    data = make_pdf(title, "", headers, rows)
    return Response(data, media_type="application/pdf",
                    headers={"Content-Disposition": f"attachment; filename={kind}-report.pdf"})


# ---------------------------------------------------------------- users & admin
class UserIn(BaseModel):
    name: str
    email: str
    role: str
    temporary_password: str


class ResetPasswordIn(BaseModel):
    temporary_password: str


@app.get("/api/users")
def list_users(user: User = Depends(require_role("admin")), db: DBSession = Depends(get_db)):
    return {"users": [user_dict(u) for u in db.query(User).order_by(User.role, User.name).all()]}


@app.post("/api/users")
def create_user(body: UserIn, user: User = Depends(require_role("admin")),
                db: DBSession = Depends(get_db)):
    if body.role not in ("admin", "staff", "intern"):
        raise HTTPException(400, "Role must be admin, staff or intern.")
    email = body.email.strip().lower()
    if "@" not in email:
        raise HTTPException(400, "Enter a valid email.")
    if db.query(User).filter(User.email == email).first():
        raise HTTPException(400, "A user with this email already exists.")
    problem = validate_password_strength(body.temporary_password)
    if problem:
        raise HTTPException(400, problem)
    new_user = User(name=body.name.strip(), email=email, role=body.role,
                    password_hash=hash_password(body.temporary_password),
                    must_change_password=True)
    db.add(new_user)
    db.commit()
    return {"user": user_dict(new_user),
            "message": f"User {email} created. They must change the temporary password on first login."}


@app.post("/api/users/{user_id}/reset-password")
def reset_user_password(user_id: str, body: ResetPasswordIn,
                        user: User = Depends(require_role("admin")),
                        db: DBSession = Depends(get_db)):
    target = db.get(User, user_id)
    if not target:
        raise HTTPException(404, "User not found.")
    problem = validate_password_strength(body.temporary_password)
    if problem:
        raise HTTPException(400, problem)
    target.password_hash = hash_password(body.temporary_password)
    target.must_change_password = True
    target.token_version += 1
    db.commit()
    return {"ok": True,
            "message": f"Temporary password set for {target.email}. "
                       "They must change it on next login."}


class ClearSampleIn(BaseModel):
    confirm: bool = False


@app.post("/api/admin/clear-sample-data")
def clear_sample_data(body: ClearSampleIn, user: User = Depends(require_role("admin")),
                      db: DBSession = Depends(get_db)):
    if not body.confirm:
        raise HTTPException(400, "Confirmation required.")
    sample_kits = db.query(Kit).filter(Kit.is_sample.is_(True)).all()
    sample_components = db.query(Component).filter(Component.is_sample.is_(True)).all()
    sample_kit_ids = [k.id for k in sample_kits]
    sample_comp_ids = [c.id for c in sample_components]
    # Refuse if real (non-sample) records reference sample items.
    real_issue_refs = (db.query(Issue)
                       .filter(Issue.is_sample.is_(False),
                               (Issue.kit_id.in_(sample_kit_ids)) |
                               (Issue.component_id.in_(sample_comp_ids))).count()) if (sample_kit_ids or sample_comp_ids) else 0
    if real_issue_refs:
        raise HTTPException(409, "Initial workspace items are referenced by newer issue records, "
                                 "so the workspace cannot be reset automatically.")
    counts = {"issues": 0, "kits": 0, "components": 0, "transactions": 0}
    counts["issues"] = db.query(Issue).filter(Issue.is_sample.is_(True)).delete(synchronize_session=False)
    counts["transactions"] = (db.query(StockTransaction)
                              .filter((StockTransaction.kit_id.in_(sample_kit_ids)) |
                                      (StockTransaction.component_id.in_(sample_comp_ids)))
                              .delete(synchronize_session=False)) if (sample_kit_ids or sample_comp_ids) else 0
    for kit in sample_kits:
        db.delete(kit)
        counts["kits"] += 1
    db.flush()
    # Workshop items referencing sample components would block deletion; remove those links.
    if sample_comp_ids:
        db.query(WorkshopItem).filter(WorkshopItem.component_id.in_(sample_comp_ids)).delete(synchronize_session=False)
        db.query(KitItem).filter(KitItem.component_id.in_(sample_comp_ids)).delete(synchronize_session=False)
    for comp in sample_components:
        db.delete(comp)
        counts["components"] += 1
    db.commit()
    return {"ok": True, "removed": counts,
            "message": "Workspace data reset. Your records were not touched."}


# ---------------------------------------------------------------- frontend
@app.get("/")
def index():
    return FileResponse(FRONTEND, media_type="text/html")


@app.get("/setup")
def setup_page():
    # One-time admin setup page. Deliberately not linked from the login
    # page; reachable only by direct URL while SETUP_TOKEN is configured.
    return FileResponse(FRONTEND, media_type="text/html")


@app.get("/k/{kit_code}")
def kit_deep_link(kit_code: str):
    # QR codes point here. The SPA reads the path, asks for login if needed,
    # then opens the issue/return screen for this kit.
    return FileResponse(FRONTEND, media_type="text/html")
