"""Zayn backend (development edition): runs on the user's own PC.

Why a backend at all: the Gemini key must never be inside the add-in, because anyone can
extract files from an installed add-in. The add-in talks to this service on 127.0.0.1;
only this service knows the key.

Run (Windows):
    cd backend
    python -m venv .venv
    .venv\\Scripts\\activate
    pip install -r requirements.txt
    uvicorn app.main:app --host 127.0.0.1 --port 8765

It also receives the PCs' journals (/v1/sync) and serves the owner's dashboard (/v1/owner/...).
OWNER_PIN sets the first dashboard PIN (the owner changes it inside); DATABASE_URL the database
(default: zayn.db here); SMTP_* and DASHBOARD_URL the alert emails (see mailer.py).
"""
from __future__ import annotations

import asyncio
import logging
from contextlib import asynccontextmanager

import httpx
import os

from fastapi import Depends, FastAPI, Header, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse

from sqlalchemy.orm import Session

from . import account, daily, exports, mailer, owner, people, rules, security, sync, updates
from .brain import FakePlanner, GeminiPlanner
from .db import Database, is_cloud
from .config import Settings
from .schemas import BrainAnswer, BrainRequest

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s")
log = logging.getLogger("zayn")


@asynccontextmanager
async def lifespan(app: FastAPI):
    settings = Settings()
    security.secret_key()   # fail at start, not at the owner's first sign-in, if the cloud key is missing
    app.state.http = httpx.AsyncClient()
    app.state.db = Database()
    app.state.db.upgrade()
    if settings.fake_brain or not settings.gemini_api_key:
        app.state.planner = FakePlanner()
        log.warning("Using the FAKE planner (%s)", "ZAYN_FAKE_BRAIN=1" if settings.fake_brain else "GEMINI_API_KEY not set")
    else:
        app.state.planner = GeminiPlanner(settings, app.state.http)
        log.info("Using Gemini model %s", settings.gemini_model)
    outbox = asyncio.create_task(_send_outbox_forever(app))
    yield
    outbox.cancel()
    await app.state.http.aclose()


async def _send_outbox_forever(app: FastAPI) -> None:
    """Every minute: queues the daily summary when it's due, then sends (and retries) the outbox."""
    while True:
        try:
            await asyncio.to_thread(daily.queue_if_due, app.state.db)
            await asyncio.to_thread(mailer.deliver_pending, app.state.db)
        except Exception:
            log.exception("outbox round failed")
        await asyncio.sleep(60)


app = FastAPI(title="Zayn backend", lifespan=lifespan, docs_url=None, redoc_url=None)
app.include_router(sync.router)
app.include_router(owner.router)
app.include_router(account.router)
app.include_router(mailer.router)
app.include_router(rules.router)
app.include_router(people.router)
app.include_router(exports.router)
app.include_router(updates.router)

# The owner's dashboard runs on another address (Vite on :5173 while developing, Netlify later).
app.add_middleware(
    CORSMiddleware,
    allow_origins=[o.strip() for o in os.environ.get("DASHBOARD_ORIGINS", "http://localhost:5173,http://127.0.0.1:5173").split(",") if o.strip()],
    allow_methods=["GET", "POST", "PATCH", "DELETE"],
    allow_headers=["Authorization", "Content-Type"],
    expose_headers=["Content-Disposition"],   # so the dashboard can read an export's file name
)


@app.middleware("http")
async def limit_size(request: Request, call_next):
    length = request.headers.get("content-length")
    if request.url.path == "/v1/sync":
        limit = 20_000_000                    # a first sync sends the whole history
    elif request.url.path == "/v1/owner/release":
        limit = 60_000_000                    # an add-in build is a few MB
    else:
        limit = Settings().max_request_bytes
    if length and int(length) > limit:
        return JSONResponse({"detail": "request too large"}, status_code=413)
    return await call_next(request)


@app.get("/health")
async def health():
    return {"ok": True, "brain": type(app.state.planner).__name__}


def brain_caller(authorization: str = Header(default=""), s: Session = Depends(sync.db)) -> None:
    """On the internet, only connected PCs may use the brain: it spends the Gemini quota (and
    later money). On a PC's own backend (SQLite, localhost) the add-in calls it without a token."""
    if is_cloud():
        sync.device_of(authorization, s)


@app.post("/v1/brain", response_model=BrainAnswer, dependencies=[Depends(brain_caller)])
async def brain(request: BrainRequest) -> BrainAnswer:
    # Privacy rule: log the shape of the request, never the question or the sheet's contents.
    log.info("brain request: %d columns, %d history turns", len(request.sheet.columns), len(request.history))
    try:
        return await app.state.planner.plan(request)
    except RuntimeError:
        return BrainAnswer(type="reply", text="My AI brain didn't answer properly just now. Please try again in a moment.")
