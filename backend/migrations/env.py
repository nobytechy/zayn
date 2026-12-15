"""Alembic: database upgrades that keep the data.

The server runs these itself at start (app.db.Database.upgrade), so a deploy with a new column
just works. By hand (from backend/):  alembic upgrade head  ·  new change:  alembic revision --autogenerate -m "…"
"""
from alembic import context
from sqlalchemy import engine_from_config, pool

from app import models  # noqa: F401  (registers the tables)
from app.db import Base, database_url

config = context.config
target_metadata = Base.metadata


def run() -> None:
    connection = config.attributes.get("connection")
    if connection is not None:                      # called by the server, on its own connection
        _migrate(connection)
        return
    engine = engine_from_config({"sqlalchemy.url": database_url()}, prefix="sqlalchemy.", poolclass=pool.NullPool)
    with engine.connect() as connection:
        _migrate(connection)
        connection.commit()


def _migrate(connection) -> None:
    context.configure(
        connection=connection,
        target_metadata=target_metadata,
        render_as_batch=connection.dialect.name == "sqlite",   # SQLite can't ALTER most things: copy-and-swap
        compare_type=True,
    )
    with context.begin_transaction():
        context.run_migrations()


run()
