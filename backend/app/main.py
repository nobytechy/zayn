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

Production will run this in the cloud with per-device authentication (step 8).
"""
from __future__ import annotations

import logging
from contextlib import asynccontextmanager

import httpx
from fastapi import FastAPI, Request
from fastapi.responses import JSONResponse

from .brain import FakePlanner, GeminiPlanner
from .config import Settings
from .schemas import BrainAnswer, BrainRequest

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s")
log = logging.getLogger("zayn")


@asynccontextmanager
async def lifespan(app: FastAPI):
    settings = Settings()
    app.state.http = httpx.AsyncClient()
    if settings.fake_brain or not settings.gemini_api_key:
        app.state.planner = FakePlanner()
        log.warning("Using the FAKE planner (%s)", "ZAYN_FAKE_BRAIN=1" if settings.fake_brain else "GEMINI_API_KEY not set")
    else:
        app.state.planner = GeminiPlanner(settings, app.state.http)
        log.info("Using Gemini model %s", settings.gemini_model)
    yield
    await app.state.http.aclose()


app = FastAPI(title="Zayn backend", lifespan=lifespan, docs_url=None, redoc_url=None)


@app.middleware("http")
async def limit_size(request: Request, call_next):
    length = request.headers.get("content-length")
    if length and int(length) > Settings().max_request_bytes:
        return JSONResponse({"detail": "request too large"}, status_code=413)
    return await call_next(request)


@app.get("/health")
async def health():
    return {"ok": True, "brain": type(app.state.planner).__name__}


@app.post("/v1/brain", response_model=BrainAnswer)
async def brain(request: BrainRequest) -> BrainAnswer:
    # Privacy rule: log the shape of the request, never the question or the sheet's contents.
    log.info("brain request: %d columns, %d history turns", len(request.sheet.columns), len(request.history))
    try:
        return await app.state.planner.plan(request)
    except RuntimeError:
        return BrainAnswer(type="reply", text="My AI brain didn't answer properly just now. Please try again in a moment.")
