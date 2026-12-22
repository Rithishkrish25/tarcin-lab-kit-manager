"""First-run seeding: user accounts from environment + initial workspace data.

Accounts are ONLY created from SEED_* environment variables. No default or
default password exists in code, and nothing is printed on any public surface.
Seeded users must change their password on first login.

Initial inventory is flagged (is_sample=True), includes one overdue issue
and a low-stock item so alerts work from day one, and can be removed in one
action by an admin (POST /api/admin/clear-sample-data, "Reset workspace data").
"""
import os
from datetime import timedelta

from .models import Component, Issue, Kit, KitItem, StockTransaction, User, now
from .security import hash_password

INITIAL_COMPONENTS = [
    # name, category, total, min_stock, location
    ("ESP32 Dev Board", "controller", 25, 5, "Shelf A1"),
    ("Arduino Uno R3", "controller", 18, 4, "Shelf A1"),
    ("Ultrasonic Sensor HC-SR04", "sensor", 30, 8, "Shelf B1"),
    ("IR Sensor Module", "sensor", 28, 8, "Shelf B1"),
    ("Servo Motor SG90", "motor", 6, 10, "Shelf C1"),          # below minimum level
    ("DC Motor with Wheel", "motor", 40, 10, "Shelf C2"),
    ("L298N Motor Driver", "motor", 12, 4, "Shelf C2"),
    ("18650 Battery Pack", "battery", 20, 6, "Shelf D1"),
    ("Jumper Wires (set)", "cable", 35, 10, "Shelf D2"),
    ("Breadboard 830 points", "other", 22, 6, "Shelf D2"),
    ("OLED Display 0.96 inch", "display", 10, 3, "Shelf B2"),
    ("Screwdriver Set", "tool", 8, 2, "Tool Cabinet"),
]

INITIAL_KITS = [
    ("TRC-KIT-001", "Robotics Starter Kit A", "Lab Rack 1", [
        ("ESP32 Dev Board", 1), ("Ultrasonic Sensor HC-SR04", 1), ("IR Sensor Module", 2),
        ("DC Motor with Wheel", 2), ("L298N Motor Driver", 1), ("18650 Battery Pack", 1),
        ("Jumper Wires (set)", 1), ("Breadboard 830 points", 1)]),
    ("TRC-KIT-002", "Robotics Starter Kit B", "Lab Rack 1", [
        ("ESP32 Dev Board", 1), ("Ultrasonic Sensor HC-SR04", 1), ("IR Sensor Module", 2),
        ("DC Motor with Wheel", 2), ("L298N Motor Driver", 1), ("18650 Battery Pack", 1),
        ("Jumper Wires (set)", 1), ("Breadboard 830 points", 1)]),
    ("TRC-KIT-003", "IoT Sensor Kit", "Lab Rack 2", [
        ("ESP32 Dev Board", 1), ("Ultrasonic Sensor HC-SR04", 1),
        ("OLED Display 0.96 inch", 1), ("Jumper Wires (set)", 1), ("Breadboard 830 points", 1)]),
    ("TRC-KIT-004", "Arduino Basics Kit", "Lab Rack 2", [
        ("Arduino Uno R3", 1), ("Servo Motor SG90", 2), ("IR Sensor Module", 1),
        ("Jumper Wires (set)", 1), ("Breadboard 830 points", 1)]),
    ("TRC-KIT-005", "Robotics Starter Kit C", "Lab Rack 1", [
        ("ESP32 Dev Board", 1), ("Ultrasonic Sensor HC-SR04", 1), ("IR Sensor Module", 2),
        ("DC Motor with Wheel", 2), ("18650 Battery Pack", 1),
        ("Jumper Wires (set)", 1), ("Breadboard 830 points", 1)]),
]


def seed_users(db) -> list:
    created = []
    if db.query(User).count() > 0:
        return created
    for role in ("admin", "staff", "intern"):
        email = os.getenv(f"SEED_{role.upper()}_EMAIL", "").strip().lower()
        password = os.getenv(f"SEED_{role.upper()}_PASSWORD", "")
        name = os.getenv(f"SEED_{role.upper()}_NAME", role.title())
        if email and password:
            db.add(User(name=name, email=email, password_hash=hash_password(password),
                        role=role, must_change_password=True))
            created.append(email)
    if created:
        db.commit()
    return created


def seed_sample_data(db) -> bool:
    if os.getenv("SEED_SAMPLE_DATA", "1") != "1":
        return False
    if db.query(Component).count() > 0:
        return False
    admin = db.query(User).filter(User.role == "admin").first()
    by_name = {}
    for name, category, total, min_stock, location in INITIAL_COMPONENTS:
        comp = Component(name=name, category=category, total_qty=total,
                         min_stock=min_stock, location=location, is_sample=True,
                         notes="Initial workspace stock — update with current inventory.")
        db.add(comp)
        db.flush()
        by_name[name] = comp
        db.add(StockTransaction(component_id=comp.id, type="add", quantity=total,
                                done_by_id=admin.id if admin else None,
                                note="Initial stock loaded."))
    kits = {}
    for code, name, location, items in INITIAL_KITS:
        kit = Kit(kit_code=code, name=name, location=location, is_sample=True,
                  notes="Initial workspace kit — update with current kit contents.")
        db.add(kit)
        db.flush()
        kits[code] = kit
        for comp_name, qty in items:
            db.add(KitItem(kit_id=kit.id, component_id=by_name[comp_name].id, quantity=qty))
        db.add(StockTransaction(kit_id=kit.id, type="kit_create", quantity=1,
                                done_by_id=admin.id if admin else None,
                                note=f"Kit {code} created."))
    # One overdue issue so the overdue alert is visible from day one.
    if admin:
        kit = kits["TRC-KIT-005"]
        kit.status = "issued"
        issue = Issue(kit_id=kit.id, quantity=1, issued_to_name="Team Alpha",
                      issued_to_phone="", college="Partner College", team="Team Alpha",
                      purpose="Robotics workshop practice",
                      issued_by_id=admin.id, issued_at=now() - timedelta(days=5),
                      due_at=now() - timedelta(days=2), is_sample=True)
        db.add(issue)
        for item in kit.items:
            db.add(StockTransaction(component_id=item.component_id, kit_id=kit.id,
                                    type="issue", quantity=item.quantity,
                                    done_by_id=admin.id,
                                    note=f"Issue of {kit.kit_code} to Team Alpha."))
    db.commit()
    return True
