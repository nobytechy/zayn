"""The migrations and the models must describe the same database, on SQLite and PostgreSQL."""
import os

from alembic.autogenerate import compare_metadata
from alembic.migration import MigrationContext
from sqlalchemy import inspect, text

from app import models  # noqa: F401
from app.db import Base, Database


def url(tmp_path):
    return os.environ.get("ZAYN_TEST_DATABASE_URL") or f"sqlite:///{tmp_path / 'm.db'}"


def fresh(tmp_path) -> Database:
    db = Database(url(tmp_path))
    Base.metadata.drop_all(db.engine)
    with db.engine.begin() as c:
        c.execute(text("DROP TABLE IF EXISTS alembic_version"))
    return db


def test_migrations_build_exactly_what_the_models_describe(tmp_path):
    db = fresh(tmp_path)
    db.upgrade()
    with db.engine.connect() as c:
        diff = compare_metadata(MigrationContext.configure(c, opts={"compare_type": True}), Base.metadata)
    assert diff == [], f"models changed without a migration: run  alembic revision --autogenerate -m '…'\n{diff}"


def test_a_database_from_before_migrations_keeps_its_data(tmp_path):
    db = fresh(tmp_path)
    # Exactly what 0.25 made with create_all: the baseline tables, and no version record.
    from alembic import command
    from alembic.config import Config
    from app.db import MIGRATIONS
    config = Config(str(MIGRATIONS.parent / "alembic.ini"))
    config.set_main_option("script_location", str(MIGRATIONS))
    with db.engine.begin() as c:
        config.attributes["connection"] = c
        command.upgrade(config, "0001")
        c.execute(text("DROP TABLE alembic_version"))
    with db.engine.begin() as c:
        c.execute(text("INSERT INTO settings (key, value) VALUES ('email', :v)"), {"v": '{"v": "owner@example.com"}'})
    db.upgrade()
    with db.engine.connect() as c:
        assert c.execute(text("SELECT count(*) FROM settings")).scalar() == 1
        assert c.execute(text("SELECT version_num FROM alembic_version")).scalar()


def test_upgrading_twice_changes_nothing(tmp_path):
    db = fresh(tmp_path)
    db.upgrade()
    db.upgrade()
    assert "alembic_version" in inspect(db.engine).get_table_names()
