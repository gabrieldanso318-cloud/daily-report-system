"""Database engine and session management (PostgreSQL production + SQLite dev)."""

from contextlib import contextmanager
from pathlib import Path
from typing import Iterator

from sqlalchemy import Engine, create_engine, event
from sqlalchemy.orm import Session, sessionmaker

from app.config import get_settings
from app.db.base import Base


def build_engine(database_url: str | None = None, echo: bool | None = None) -> Engine:
    """Create a SQLAlchemy engine tuned for either SQLite or PostgreSQL."""
    settings = get_settings()
    url = database_url or settings.database_url
    sql_echo = settings.sql_echo if echo is None else echo

    connect_args: dict = {}
    engine_kwargs: dict = {"echo": sql_echo, "future": True}

    if url.startswith("sqlite"):
        connect_args["check_same_thread"] = False
        # Ensure parent folder exists for file-backed SQLite databases.
        if url.startswith("sqlite:///") and not url.startswith("sqlite:///:memory:"):
            db_path = Path(url.removeprefix("sqlite:///"))
            db_path.parent.mkdir(parents=True, exist_ok=True)
    else:
        # Multi-user PostgreSQL pooling defaults.
        engine_kwargs["pool_pre_ping"] = True
        engine_kwargs["pool_size"] = 10
        engine_kwargs["max_overflow"] = 20

    engine = create_engine(url, connect_args=connect_args, **engine_kwargs)

    # SQLite disables foreign-key checks by default; turn them on explicitly
    # so dev tests catch broken links just like PostgreSQL does.
    if url.startswith("sqlite"):
        @event.listens_for(engine, "connect")
        def _set_sqlite_pragma(dbapi_connection, connection_record) -> None:
            cursor = dbapi_connection.cursor()
            cursor.execute("PRAGMA foreign_keys=ON")
            cursor.close()

    return engine


def build_session_factory(engine: Engine) -> sessionmaker[Session]:
    """Create a session factory bound to the given engine."""
    return sessionmaker(bind=engine, autoflush=False, autocommit=False, expire_on_commit=False)


def init_db(engine: Engine) -> None:
    """Create all tables defined in app.db.models if they do not yet exist."""
    # Import models so SQLAlchemy registers every table on Base.metadata.
    from app.db import models  # noqa: F401

    Base.metadata.create_all(bind=engine)


@contextmanager
def session_scope(session_factory: sessionmaker[Session]) -> Iterator[Session]:
    """Transactional session helper that rolls back automatically on error."""
    session = session_factory()
    try:
        yield session
        session.commit()
    except Exception:
        session.rollback()
        raise
    finally:
        session.close()
