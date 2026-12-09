from contextlib import asynccontextmanager

from fastapi import FastAPI

from .db import create_db_and_tables


@asynccontextmanager
async def lifespan(app: FastAPI):
    # --- Startup ---
    create_db_and_tables()
    yield
    # --- Shutdown ---


app = FastAPI(title="Backend", lifespan=lifespan)


@app.get("/health")
def health() -> dict[str, str]:
    return {"status": "ok"}
