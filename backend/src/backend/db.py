import os

from sqlmodel import Session, SQLModel, create_engine

database_url = os.getenv("DATABASE_URL", "sqlite:///database.db")
engine = create_engine(database_url, echo=True, connect_args={"check_same_thread": False})


def create_db_and_tables() -> None:
    SQLModel.metadata.create_all(engine)


def get_session():
    with Session(engine) as session:
        yield session
