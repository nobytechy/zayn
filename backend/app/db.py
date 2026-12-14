"""The database: SQLite on this PC while developing, PostgreSQL (Supabase) in the cloud.

DATABASE_URL picks it. Paste Supabase's "Session pooler" string as it is
(postgresql://postgres.<ref>:<password>@aws-…pooler.supabase.com:5432/postgres): it is IPv4,
which Render needs (Supabase's direct connection is IPv6 only). The same models and queries run
on both (SQLAlchemy), so moving to the cloud is a setting, not a rewrite.
"""
from __future__ import annotations

import os
from collections.abc import Iterator

from sqlalchemy import create_engine, event
from sqlalchemy.orm import DeclarativeBase, Session, sessionmaker


class Base(DeclarativeBase):
    pass


def database_url() -> str:
    return normalise(os.environ.get("DATABASE_URL", "sqlite:///./zayn.db"))


def normalise(url: str) -> str:
    """Supabase and Render give postgres:// or postgresql:// addresses; SQLAlchemy needs to be told
    to use psycopg 3, the driver we install."""
    url = url.strip()
    for prefix in ("postgres://", "postgresql://"):
        if url.startswith(prefix):
            return "postgresql+psycopg://" + url[len(prefix):]
    return url


def is_cloud(url: str | None = None) -> bool:
    return not (url or database_url()).startswith("sqlite")


def make_engine(url: str | None = None):
    url = normalise(url) if url else database_url()
    if url.startswith("sqlite"):
        engine = create_engine(url, connect_args={"check_same_thread": False})

        @event.listens_for(engine, "connect")
        def _sqlite_pragmas(connection, _record):     # safe concurrent writes on SQLite
            cursor = connection.cursor()
            cursor.execute("PRAGMA journal_mode=WAL")
            cursor.execute("PRAGMA foreign_keys=ON")
            cursor.close()

        return engine
    # Postgres through Supabase's pooler. Small pool: the free pooler allows few connections and
    # one server needs few. pre_ping + recycle: the network between Render and Supabase can drop
    # idle connections; a dead one is noticed and replaced instead of failing a request.
    return create_engine(url, pool_size=5, max_overflow=5, pool_pre_ping=True, pool_recycle=300,
                         pool_timeout=20, connect_args={"connect_timeout": 10, "application_name": "zayn-backend"})


class Database:
    def __init__(self, url: str | None = None):
        self.engine = make_engine(url)
        self.sessions = sessionmaker(self.engine, expire_on_commit=False)

    def create_all(self) -> None:
        from . import models  # noqa: F401  (registers the tables)
        Base.metadata.create_all(self.engine)

    def session(self) -> Iterator[Session]:
        with self.sessions() as s:
            yield s
