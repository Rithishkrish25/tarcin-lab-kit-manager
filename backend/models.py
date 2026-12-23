"""Database models for Tarcin Lab Kit Manager.

Stock integrity model
---------------------
For every component:
    available = total_qty - issued - damaged_qty - repair_qty - missing_qty

`issued` is never stored as a typed-in number; it is derived from active
(non-returned) issue records: direct component issues plus the contents of
kits that are currently issued. damaged / repair / missing quantities are
only changed inside return / repair / correction flows, and every change
writes a StockTransaction audit row in the same database transaction.
"""
import os
import uuid
from datetime import datetime, timezone
from pathlib import Path

from sqlalchemy import (Boolean, Column, DateTime, ForeignKey, Integer, String,
                        Text, create_engine)
from sqlalchemy.orm import declarative_base, relationship, sessionmaker

BASE = Path(__file__).resolve().parent.parent


def _database_url() -> str:
    url = os.getenv("DATABASE_URL", "").strip()
    if not url:
        # Local development fallback. On Vercel this is ephemeral /tmp and is
        # only acceptable for a clearly labelled demo (see README).
        if os.getenv("VERCEL"):
            return "sqlite:////tmp/labkit.db"
        return f"sqlite:///{BASE / 'labkit.db'}"
    if url.startswith("postgres://"):
        url = "postgresql://" + url[len("postgres://"):]
    if url.startswith("postgresql://"):
        url = "postgresql+psycopg://" + url[len("postgresql://"):]
    return url


DATABASE_URL = _database_url()
IS_POSTGRES = DATABASE_URL.startswith("postgresql")

if DATABASE_URL.startswith("sqlite"):
    engine = create_engine(DATABASE_URL, connect_args={"check_same_thread": False})
else:
    # Serverless-friendly pooling for Neon/Postgres.
    engine = create_engine(
        DATABASE_URL, pool_size=5, max_overflow=5, pool_recycle=300,
        connect_args={"connect_timeout": 10},
    )
Session = sessionmaker(bind=engine, autoflush=False)
Base = declarative_base()


def now():
    return datetime.now(timezone.utc)


def _id():
    return uuid.uuid4().hex


ROLES = ("admin", "staff", "intern")
CATEGORIES = ("controller", "sensor", "motor", "battery", "tool", "cable", "display", "other")


class User(Base):
    __tablename__ = "users"
    id = Column(String, primary_key=True, default=_id)
    name = Column(String, nullable=False)
    email = Column(String, unique=True, index=True, nullable=False)
    password_hash = Column(String, nullable=False)
    role = Column(String, default="intern", nullable=False)  # admin|staff|intern
    is_active = Column(Boolean, default=True, nullable=False)
    must_change_password = Column(Boolean, default=True, nullable=False)
    token_version = Column(Integer, default=1, nullable=False)
    created_at = Column(DateTime, default=now)


class Component(Base):
    __tablename__ = "components"
    id = Column(String, primary_key=True, default=_id)
    name = Column(String, nullable=False, index=True)
    category = Column(String, default="other", nullable=False)
    total_qty = Column(Integer, default=0, nullable=False)
    damaged_qty = Column(Integer, default=0, nullable=False)
    repair_qty = Column(Integer, default=0, nullable=False)
    missing_qty = Column(Integer, default=0, nullable=False)
    min_stock = Column(Integer, default=0, nullable=False)
    location = Column(String, default="")
    notes = Column(Text, default="")
    is_sample = Column(Boolean, default=False, nullable=False)
    is_active = Column(Boolean, default=True, nullable=False)
    created_at = Column(DateTime, default=now)
    updated_at = Column(DateTime, default=now, onupdate=now)


class Kit(Base):
    __tablename__ = "kits"
    id = Column(String, primary_key=True, default=_id)
    kit_code = Column(String, unique=True, index=True, nullable=False)
    name = Column(String, nullable=False)
    # available | issued | repair | incomplete | retired
    status = Column(String, default="available", nullable=False, index=True)
    location = Column(String, default="")
    notes = Column(Text, default="")
    is_sample = Column(Boolean, default=False, nullable=False)
    created_at = Column(DateTime, default=now)
    items = relationship("KitItem", back_populates="kit", cascade="all, delete-orphan")


class KitItem(Base):
    __tablename__ = "kit_items"
    id = Column(String, primary_key=True, default=_id)
    kit_id = Column(String, ForeignKey("kits.id"), index=True, nullable=False)
    component_id = Column(String, ForeignKey("components.id"), index=True, nullable=False)
    quantity = Column(Integer, default=1, nullable=False)
    kit = relationship("Kit", back_populates="items")
    component = relationship("Component")


class Issue(Base):
    """One issue record: either a whole kit or a quantity of one component."""
    __tablename__ = "issues"
    id = Column(String, primary_key=True, default=_id)
    kit_id = Column(String, ForeignKey("kits.id"), index=True, nullable=True)
    component_id = Column(String, ForeignKey("components.id"), index=True, nullable=True)
    quantity = Column(Integer, default=1, nullable=False)
    issued_to_name = Column(String, nullable=False)
    issued_to_phone = Column(String, default="")
    college = Column(String, default="")
    team = Column(String, default="")
    purpose = Column(String, default="")
    issued_by_id = Column(String, ForeignKey("users.id"), nullable=False)
    issued_at = Column(DateTime, default=now, nullable=False, index=True)
    due_at = Column(DateTime, nullable=False, index=True)
    returned_at = Column(DateTime, nullable=True, index=True)
    returned_by_id = Column(String, ForeignKey("users.id"), nullable=True)
    return_condition = Column(String, nullable=True)  # good|damaged|missing
    return_notes = Column(Text, default="")
    is_sample = Column(Boolean, default=False, nullable=False)
    kit = relationship("Kit")
    component = relationship("Component")
    issued_by = relationship("User", foreign_keys=[issued_by_id])


class StockTransaction(Base):
    """Append-only audit log. Rows are never edited or deleted by the API."""
    __tablename__ = "stock_transactions"
    id = Column(String, primary_key=True, default=_id)
    component_id = Column(String, ForeignKey("components.id"), index=True, nullable=True)
    kit_id = Column(String, ForeignKey("kits.id"), index=True, nullable=True)
    # add|issue|return|damage|missing|repair_start|repair_done|correction|import|kit_create|kit_retire
    type = Column(String, nullable=False, index=True)
    quantity = Column(Integer, default=0, nullable=False)
    done_by_id = Column(String, ForeignKey("users.id"), nullable=True)
    note = Column(Text, default="")
    created_at = Column(DateTime, default=now, index=True)
    component = relationship("Component")
    kit = relationship("Kit")


class Workshop(Base):
    __tablename__ = "workshops"
    id = Column(String, primary_key=True, default=_id)
    college = Column(String, nullable=False)
    topic = Column(String, nullable=False)
    workshop_date = Column(String, nullable=False)  # YYYY-MM-DD
    students = Column(Integer, nullable=False)
    team_size = Column(Integer, nullable=False)
    spare_percent = Column(Integer, default=10, nullable=False)
    created_by_id = Column(String, ForeignKey("users.id"), nullable=False)
    created_at = Column(DateTime, default=now)
    items = relationship("WorkshopItem", back_populates="workshop", cascade="all, delete-orphan")


class WorkshopItem(Base):
    __tablename__ = "workshop_items"
    id = Column(String, primary_key=True, default=_id)
    workshop_id = Column(String, ForeignKey("workshops.id"), index=True, nullable=False)
    component_id = Column(String, ForeignKey("components.id"), nullable=False)
    per_team_qty = Column(Integer, nullable=False)
    required_qty = Column(Integer, nullable=False)
    spare_qty = Column(Integer, default=0, nullable=False)
    packed_qty = Column(Integer, default=0, nullable=False)
    workshop = relationship("Workshop", back_populates="items")
    component = relationship("Component")
