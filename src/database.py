# SQLite + SQLAlchemy: подключение и сессии

from pathlib import Path

from sqlalchemy import create_engine
from sqlalchemy.orm import DeclarativeBase, sessionmaker

from src.config import BASE_DIR

DATA_DIR = Path(BASE_DIR) / "data"
DB_PATH = DATA_DIR / "app.db"

# SQLite из разных потоков (uvicorn + sync views)
engine = create_engine(
    f"sqlite:///{DB_PATH.resolve()}",
    connect_args={"check_same_thread": False},
)
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)


class Base(DeclarativeBase):
    pass


def init_db() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    from src.models import Work  # noqa: F401 — регистрация таблицы в metadata

    Base.metadata.create_all(bind=engine)


def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()
