import os
from collections.abc import Iterator

from sqlalchemy import Engine, event
from sqlmodel import Session, SQLModel, create_engine

DEFAULT_DATABASE_URL = "sqlite:///database.db"


def _configure_sqlite_connection(dbapi_connection, _connection_record) -> None:
    """Включает WAL, таймаут блокировки и проверку внешних ключей для каждого соединения SQLite."""
    cursor = dbapi_connection.cursor()
    try:
        cursor.execute("PRAGMA journal_mode=WAL;")
        cursor.execute("PRAGMA busy_timeout=5000;")
        cursor.execute("PRAGMA foreign_keys=ON;")
    finally:
        cursor.close()


def create_db_engine(database_url: str | None = None, *, echo: bool = False) -> Engine:
    """Создаёт движок БД с преднастройкой PRAGMA для SQLite."""
    url = database_url or os.getenv("DATABASE_URL", DEFAULT_DATABASE_URL)
    connect_args = {"check_same_thread": False} if url.startswith("sqlite") else {}
    db_engine = create_engine(url, echo=echo, connect_args=connect_args)
    if url.startswith("sqlite"):
        event.listen(db_engine, "connect", _configure_sqlite_connection)
    return db_engine


engine = create_db_engine(echo=os.getenv("SQL_ECHO", "0") == "1")


def create_db_and_tables(target_engine: Engine | None = None) -> None:
    """Регистрирует все модели и создаёт отсутствующие таблицы в БД."""
    from . import models as _models  # noqa: F401

    SQLModel.metadata.create_all(target_engine or engine)


def get_session() -> Iterator[Session]:
    """FastAPI-зависимость, выдающая сессию SQLModel на время запроса."""
    with Session(engine) as session:
        yield session
