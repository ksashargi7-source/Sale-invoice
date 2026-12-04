"""Database storage and authentication for Sale Matcher."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timezone
import time

import bcrypt
from sqlalchemy import DateTime, Integer, LargeBinary, String, create_engine, desc, func, select
from sqlalchemy.exc import OperationalError
from sqlalchemy.orm import DeclarativeBase, Mapped, Session, mapped_column


class Base(DeclarativeBase):
    """SQLAlchemy declarative base."""


class MatchingRun(Base):
    """Stores metadata and binary .xlsx output for each sales matching run."""

    __tablename__ = "sale_matching_runs"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    created_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True),
        default=lambda: datetime.now(timezone.utc),
        nullable=False,
    )


class SaleAppSetting(Base):
    """Key-value runtime configuration persisted for Sale Matcher."""

    __tablename__ = "sale_app_settings"

    key: Mapped[str] = mapped_column(String(100), primary_key=True)
    value: Mapped[str] = mapped_column(String(2000), nullable=False)
    updated_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True),
        default=lambda: datetime.now(timezone.utc),
        onupdate=lambda: datetime.now(timezone.utc),
        nullable=False,
    )
    original_filename: Mapped[str] = mapped_column(String(255), nullable=False)
    output_filename: Mapped[str] = mapped_column(String(255), nullable=False)
    total_rows: Mapped[int] = mapped_column(Integer, nullable=False)
    matched_count: Mapped[int] = mapped_column(Integer, nullable=False)
    red_count: Mapped[int] = mapped_column(Integer, nullable=False)
    yellow_count: Mapped[int] = mapped_column(Integer, nullable=False)
    output_excel: Mapped[bytes] = mapped_column(LargeBinary, nullable=False)


class User(Base):
    """Application user account with bcrypt-hashed password."""

    __tablename__ = "users"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    username: Mapped[str] = mapped_column(String(100), unique=True, nullable=False, index=True)
    password_hash: Mapped[str] = mapped_column(String(255), nullable=False)
    role: Mapped[str] = mapped_column(String(50), default="user", nullable=False)
    created_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True),
        default=lambda: datetime.now(timezone.utc),
        nullable=False,
    )


class SaleAppSetting(Base):
    """Key-value runtime configuration persisted for Sale Matcher."""

    __tablename__ = "sale_app_settings"

    key: Mapped[str] = mapped_column(String(100), primary_key=True)
    value: Mapped[str] = mapped_column(String(2000), nullable=False)
    updated_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True),
        default=lambda: datetime.now(timezone.utc),
        onupdate=lambda: datetime.now(timezone.utc),
        nullable=False,
    )


def hash_password(password: str) -> str:
    """Hash a plaintext password with bcrypt."""
    return bcrypt.hashpw(password.encode("utf-8"), bcrypt.gensalt()).decode("utf-8")


def verify_password(password: str, password_hash: str) -> bool:
    """Verify a plaintext password against a stored bcrypt hash."""
    return bcrypt.checkpw(password.encode("utf-8"), password_hash.encode("utf-8"))


@dataclass
class RunHistoryItem:
    """Lightweight summary record without loading binary Excel bytes."""

    id: int
    created_at: datetime
    original_filename: str
    output_filename: str
    total_rows: int
    matched_count: int
    red_count: int
    yellow_count: int


def normalize_database_url(database_url: str) -> str:
    """Ensure PostgreSQL URLs use the installed psycopg (v3) SQLAlchemy dialect."""
    url = database_url.strip()
    if url.startswith("postgresql://"):
        return url.replace("postgresql://", "postgresql+psycopg://", 1)
    if url.startswith("postgres://"):
        return url.replace("postgres://", "postgresql+psycopg://", 1)
    return url


class DatabaseStore:
    """Manages persistence of generated output Excel documents and user auth."""

    def __init__(self, database_url: str) -> None:
        self.database_url = normalize_database_url(database_url)
        self.engine = create_engine(self.database_url, pool_pre_ping=True)

    def init_db(self) -> None:
        """Create tables if they do not already exist, retrying transient DNS/network hiccups."""
        last_exc: Exception | None = None
        for attempt in range(3):
            try:
                Base.metadata.create_all(self.engine)
                return
            except OperationalError as exc:
                last_exc = exc
                if attempt < 2:
                    time.sleep(1.0)
        if last_exc is not None:
            raise last_exc

    def save_run(
        self,
        original_filename: str,
        output_filename: str,
        total_rows: int,
        matched_count: int,
        red_count: int,
        yellow_count: int,
        output_excel: bytes,
    ) -> int:
        """Persist a completed matching run and return its new record ID."""
        self.init_db()
        record = MatchingRun(
            original_filename=original_filename,
            output_filename=output_filename,
            total_rows=total_rows,
            matched_count=matched_count,
            red_count=red_count,
            yellow_count=yellow_count,
            output_excel=output_excel,
        )
        with Session(self.engine) as session:
            session.add(record)
            session.commit()
            session.refresh(record)
            return record.id

    def list_runs(self, limit: int = 20) -> list[RunHistoryItem]:
        """Return recent matching runs ordered newest-first."""
        self.init_db()
        stmt = (
            select(
                MatchingRun.id,
                MatchingRun.created_at,
                MatchingRun.original_filename,
                MatchingRun.output_filename,
                MatchingRun.total_rows,
                MatchingRun.matched_count,
                MatchingRun.red_count,
                MatchingRun.yellow_count,
            )
            .order_by(desc(MatchingRun.id))
            .limit(limit)
        )
        with Session(self.engine) as session:
            rows = session.execute(stmt).all()
            return [
                RunHistoryItem(
                    id=r.id,
                    created_at=r.created_at,
                    original_filename=r.original_filename,
                    output_filename=r.output_filename,
                    total_rows=r.total_rows,
                    matched_count=r.matched_count,
                    red_count=r.red_count,
                    yellow_count=r.yellow_count,
                )
                for r in rows
            ]

    def get_output_file(self, run_id: int) -> tuple[str, bytes] | None:
        """Fetch (output_filename, output_excel_bytes) for a given run ID."""
        stmt = select(MatchingRun.output_filename, MatchingRun.output_excel).where(
            MatchingRun.id == run_id
        )
        with Session(self.engine) as session:
            row = session.execute(stmt).first()
            if row is None:
                return None
            return row.output_filename, row.output_excel

    def ensure_user(self, username: str, password: str, role: str = "admin") -> bool:
        """Create a user if not present."""
        self.init_db()
        clean_user = username.strip()
        with Session(self.engine) as session:
            existing = session.execute(
                select(User).where(func.lower(User.username) == clean_user.lower())
            ).scalar_one_or_none()
            if existing is not None:
                return False
            session.add(
                User(
                    username=clean_user,
                    password_hash=hash_password(password),
                    role=role,
                )
            )
            session.commit()
            return True

    def authenticate_user(self, username: str, password: str) -> tuple[str, str] | None:
        """Validate credentials and return (username, role) if valid, else None."""
        self.init_db()
        clean_user = username.strip()
        if not clean_user or not password:
            return None
        with Session(self.engine) as session:
            user = session.execute(
                select(User).where(func.lower(User.username) == clean_user.lower())
            ).scalar_one_or_none()
            if user is None:
                return None
            if verify_password(password, user.password_hash):
                return user.username, user.role
            return None

    def list_users(self) -> list[tuple[str, str, datetime]]:
        """Return (username, role, created_at) for all users ordered by username."""
        self.init_db()
        stmt = select(User.username, User.role, User.created_at).order_by(func.lower(User.username))
        with Session(self.engine) as session:
            return [(r.username, r.role, r.created_at) for r in session.execute(stmt).all()]

    def upsert_user(self, username: str, password: str | None, role: str) -> str:
        """Create a new user or update an existing user's role/password. Returns 'created' or 'updated'."""
        self.init_db()
        clean_user = username.strip()
        clean_role = role.strip().lower() or "sales"
        with Session(self.engine) as session:
            existing = session.execute(
                select(User).where(func.lower(User.username) == clean_user.lower())
            ).scalar_one_or_none()
            if existing is None:
                if not password:
                    raise ValueError("Password is required when creating a new user.")
                session.add(
                    User(
                        username=clean_user,
                        password_hash=hash_password(password),
                        role=clean_role,
                    )
                )
                session.commit()
                return "created"
            existing.role = clean_role
            if password:
                existing.password_hash = hash_password(password)
            session.commit()
            return "updated"

    def delete_user(self, username: str) -> bool:
        """Delete a user by username. Returns True if deleted, False if not found."""
        self.init_db()
        clean_user = username.strip()
        with Session(self.engine) as session:
            existing = session.execute(
                select(User).where(func.lower(User.username) == clean_user.lower())
            ).scalar_one_or_none()
            if existing is None:
                return False
            session.delete(existing)
            session.commit()
            return True

    def get_settings(self) -> dict[str, str]:
        """Return all persisted Sale Matcher runtime settings."""
        self.init_db()
        with Session(self.engine) as session:
            rows = session.execute(select(SaleAppSetting.key, SaleAppSetting.value)).all()
            return {r.key: r.value for r in rows}

    def set_settings(self, values: dict[str, str]) -> None:
        """Upsert multiple runtime settings into sale_app_settings."""
        self.init_db()
        with Session(self.engine) as session:
            for key, val in values.items():
                existing = session.get(SaleAppSetting, key)
                if existing is None:
                    session.add(SaleAppSetting(key=key, value=val))
                else:
                    existing.value = val
            session.commit()
