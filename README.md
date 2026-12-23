# Tarcin Lab Kit Manager

A company-level lab inventory system for a robotics training organisation:
component stock, QR-coded kit issue/return, workshop packing lists with
shortage checks, overdue/low-stock alerts, damage tracking, audit log and
Excel/PDF reports. Built as an internship project for Tarcin Robotics.

This is **not** a UI-only build. Every stock rule is enforced by the backend:
over-issuing and double-issuing are blocked server-side, availability is
derived from active issue records, and every stock change writes an
append-only audit transaction.

The site opens on a landing page presenting the system; **Login** leads to
the sign-in page, and signed-in users go straight to the dashboard.

## What it does

| Module | Real behaviour |
|---|---|
| Auth & roles | `admin` / `staff` / `intern`, PBKDF2-hashed passwords, signed session tokens, forced password change on first login, session invalidation on password change/reset |
| Components | CRUD, categories, shelf location, minimum stock, Excel import with per-row error reporting, soft-delete (history preserved) |
| Kits & QR | Auto kit codes (`TRC-KIT-001`), kit contents, QR code per kit, printable label sheet (PDF), repair/incomplete states |
| Issue / return | By QR deep link (`/k/TRC-KIT-001`) or manual search; issued-to name/phone/college/team, due date; return condition good / damaged / missing |
| Stock integrity | `available = total − issued − damaged − in repair − missing`; issued quantity is derived from active issues, never typed in |
| Workshops | College/topic/date/students/team size + per-team component template → teams, required qty, spare %, live shortage check, packed checklist, PDF/Excel packing list |
| Dashboard & alerts | Kits available/issued, overdue issues, low stock, kits in repair/incomplete, recent activity, stock-by-category and last-7-days charts, live auto-refresh (5s), instant cached first paint |
| Search | Global search across components, kits and issued-to names/colleges/teams |
| Interface | Frosted-glass sidebar (collapsible), night mode, liquid-glass mobile tab bar, 3D landing page with scroll reveals; slate-navy + cream, Plus Jakarta Sans, Tarcin logo |
| Reports | Stock, issue/return history, damage & repair, reorder list — Excel and PDF downloads; per-issue receipt PDF with QR |
| Audit log | Append-only `stock_transactions`: who changed what, when, and why; CSV export (admin/staff) |

## Initial workspace data

On first run with an empty database the app loads initial workspace data
(flagged `is_sample` in the database) so the system is ready to use:
12 robotics components (ESP32, Arduino Uno, HC-SR04, IR sensor, SG90 servo,
DC motors, L298N, battery packs, jumper wires, breadboard, OLED, tools),
5 kits, one **overdue** issue (TRC-KIT-005) and one **low-stock** item
(Servo Motor SG90). An admin removes it in one action:
**Settings → Reset workspace data** (records added later are never touched;
reset is refused if newer records reference the initial items).
Set `SEED_SAMPLE_DATA=0` to start completely clean.

## Architecture

```
frontend/index.html   Single-page app (English, mobile-friendly, no build step)
backend/main.py       FastAPI routes + business rules
backend/models.py     SQLAlchemy models; Postgres via DATABASE_URL, SQLite fallback
backend/security.py   PBKDF2 hashing + HMAC-signed tokens
backend/reports.py    Excel (openpyxl) and PDF (reportlab) builders
backend/seed.py       Env-based account seeding + initial workspace data
api/index.py          Vercel ASGI entrypoint
tests/test_core.py    26 automated tests for the core logic
```

Why PostgreSQL: inventory is transaction data — issue/return counts must
never mismatch, so a relational database protects integrity. SQLite is only
a local-development fallback; on serverless hosting it is ephemeral
(the `/api/health` endpoint reports `persistent: false`). Production runs
on PostgreSQL.

## Run locally

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt pytest
cp .env.example .env   # fill in seed passwords locally; never commit .env
set -a; source .env; set +a
.venv/bin/uvicorn backend.main:app --reload --port 8000
```

Open http://127.0.0.1:8000 and log in with a seed account from your `.env`.
You will be forced to change the temporary password on first login.
No default password exists in code, and no credential is printed or
prefilled anywhere in the UI.

Run tests:

```bash
.venv/bin/python -m pytest tests/ -q
```

## Deploy (Vercel + Neon Postgres, free tier)

1. Create a Neon Postgres database (free) and copy its connection string.
2. Create a Vercel project from this repo (`vercel.json` pins region `bom1`
   Mumbai and routes everything to `api/index.py`).
3. Set environment variables for Production + Preview:
   `DATABASE_URL` (Neon), `APP_SECRET` (long random string),
   `SEED_ADMIN_EMAIL/PASSWORD`, `SEED_STAFF_EMAIL/PASSWORD`,
   `SEED_INTERN_EMAIL/PASSWORD`, `SEED_SAMPLE_DATA=1`,
   optionally `PUBLIC_BASE_URL` (used inside QR codes).
4. Deploy, then verify: `/api/health` shows `"database":"postgres"` and
   `"persistent":true`; log in, change the temporary password, issue a kit
   via its QR link, confirm the dashboard reflects it and a report downloads.
5. After first login, seed passwords in env are only used when the users
   table is empty; rotate them in the app (Users → Reset password) as needed.
6. Optional one-time admin setup: instead of sharing a temporary admin
   password, set `SETUP_TOKEN` (long random string) in env, open `/setup`
   (direct URL only, not linked from login), and let the admin set their own
   password with the token. It works once, only while the admin still has a
   temporary password. Remove `SETUP_TOKEN` from env immediately after.

## API summary

```
GET  /api/health
POST /api/auth/login | /api/auth/change-password | /api/auth/logout   GET /api/auth/me
POST /api/setup/admin-password   (one-time, only while SETUP_TOKEN env is set)
GET  /setup                      one-time admin setup page (direct URL only)
GET/POST /api/components        PUT/DELETE /api/components/{id}
POST /api/components/import     GET /api/components/import-template.xlsx
GET/POST /api/kits              GET /api/kits/by-code/{code}
GET  /api/kits/{id}/qr.png      GET /api/kits/labels.pdf
POST /api/kits/{id}/repair-complete | /api/kits/{id}/resolve-incomplete
DELETE /api/kits/{id}           (admin, retire)
POST /api/issues                GET /api/issues?status=active|overdue|returned|all
POST /api/issues/{id}/return    {condition: good|damaged|missing}
POST/GET /api/workshops         GET /api/workshops/{id}
PUT  /api/workshops/{id}/packed
GET  /api/workshops/{id}/packing.xlsx | packing.pdf
GET  /api/dashboard             GET /api/audit   GET /api/audit/export.csv
GET  /api/search?q=             POST /api/issues/{id}/return (above)
GET  /api/issues/{id}/receipt.pdf
GET  /api/reports/{stock|issues|damage|reorder}.{xlsx|pdf}
GET/POST /api/users             POST /api/users/{id}/reset-password   (admin)
POST /api/admin/clear-sample-data                                     (admin)
GET  /k/{kit_code}              QR deep link into the app
```

## Walkthrough (90 seconds)

> "Sir/Ma'am, I noticed kits and components move between the lab, interns
> and workshops, so I built a small system for that. Each kit has a QR code.
> When I scan it, I can issue it to a student or team with a return date.
> If it is not returned, it shows in overdue alerts. For a workshop, I enter
> the college and number of students, and it prepares the packing list and
> shows any shortage before we leave. Stock, damage and reports are all in
> one dashboard."

Then hand them the phone and let them scan and issue a kit themselves.

## Mentor validation questions (ask before claiming this fills a gap)

1. How do you currently track lab kits and components when they are issued
   for workshops or to interns?
2. Do components or kits ever go missing, get damaged, or run short before
   a workshop?
3. Is there any existing software or register used for this?
4. If I build a small QR-based kit issue/return and stock system as my
   internship project, would it be useful for the team?
5. Which components or kits should I include first?

If a system already exists, build only the missing piece instead of
rebuilding it. This project does not claim adoption by Tarcin Robotics;
it is a working proposal to validate with the mentor.

## Known limits / Phase 2

- Overdue reminders open a prefilled WhatsApp (wa.me) message when a phone
  number is recorded; automated WhatsApp/email sending is Phase 2.
- No purchase orders/supplier management yet.
- No integration with Thiran/ChargeOne (needs company access and permission).
- Kit contents are counted within component totals; creating a kit does not
  reserve stock — issuing the kit does, with shortage checks at issue time.
