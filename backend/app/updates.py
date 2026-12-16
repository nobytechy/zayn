"""Self-update: the owner uploads a new add-in build; connected PCs fetch and apply it themselves.

Flow:
1. Owner builds a new .xll and uploads it here (dashboard → Settings → App updates). The bytes are
   kept in the database so they survive a free-host restart (the disk is wiped; the database isn't).
2. Each PC learns the latest version from its normal sync answer (no extra call on the hot path).
   If it's behind, the add-in fetches /v1/update/latest (hash + size) and /v1/update/download
   (bytes), checks the hash, and swaps the file in when Excel next closes. No re-setup, no visit.

The download is served to connected PCs only (their device token), and the SHA-256 lets the add-in
reject a corrupt or partial download before swapping, so a bad download can't break Excel.
"""
from __future__ import annotations

import hashlib

from fastapi import APIRouter, Depends, File, Form, HTTPException, UploadFile
from fastapi.responses import Response
from sqlalchemy import select
from sqlalchemy.orm import Session

from .account import owner
from .models import Device, Release, now
from .sync import _aware, db, device_of

router = APIRouter()

KEEP = 5                         # keep the few newest builds; delete older bytes to save space
MAX_SIZE = 50 * 1024 * 1024      # an add-in is a few MB; cap well above that


def _parts(v: str) -> list[int]:
    out = []
    for piece in (v or "").split("."):
        try:
            out.append(int(piece))
        except ValueError:
            out.append(0)
    return out


def newer(candidate: str, current: str) -> bool:
    """True if `candidate` is a later version than `current`. Handles 0.26.1.0 vs 0.26.2."""
    a, b = _parts(candidate), _parts(current)
    n = max(len(a), len(b))
    return a + [0] * (n - len(a)) > b + [0] * (n - len(b))


def latest(s: Session) -> Release | None:
    return s.scalar(select(Release).order_by(Release.uploaded_at.desc()).limit(1))


def _view(r: Release, latest_version: str) -> dict:
    return {"version": r.version, "sha256": r.sha256, "size": r.size, "notes": r.notes,
            "uploaded_at": _aware(r.uploaded_at).isoformat(), "is_latest": r.version == latest_version}


# ───────────────────────────── owner ─────────────────────────────

@router.post("/v1/owner/release", dependencies=[Depends(owner)])
async def upload_release(version: str = Form(...), notes: str = Form(default=""), file: UploadFile = File(...),
                         s: Session = Depends(db)):
    version = version.strip()
    if not version:
        raise HTTPException(400, "Give the version, e.g. 0.26.2.")
    data = await file.read()
    if not data:
        raise HTTPException(400, "The file is empty.")
    if len(data) > MAX_SIZE:
        raise HTTPException(400, "That file is too big for an add-in.")
    if not (file.filename or "").lower().endswith(".xll"):
        raise HTTPException(400, "Upload the packed .xll add-in file.")
    sha = hashlib.sha256(data).hexdigest()

    row = s.scalar(select(Release).where(Release.version == version))
    if row is None:
        row = Release(version=version)
        s.add(row)
    row.sha256, row.size, row.notes = sha, len(data), notes.strip()[:2000]
    row.filename, row.data, row.uploaded_at = (file.filename or "Zayn-AddIn64-packed.xll")[:120], data, now()
    s.flush()

    old = s.scalars(select(Release).order_by(Release.uploaded_at.desc()).offset(KEEP)).all()
    for r in old:
        s.delete(r)
    s.commit()
    return _view(row, version)


@router.get("/v1/owner/releases", dependencies=[Depends(owner)])
def list_releases(s: Session = Depends(db)):
    rows = s.scalars(select(Release).order_by(Release.uploaded_at.desc())).all()
    top = rows[0].version if rows else ""
    return [_view(r, top) for r in rows]


@router.delete("/v1/owner/release/{version}", dependencies=[Depends(owner)])
def delete_release(version: str, s: Session = Depends(db)):
    r = s.scalar(select(Release).where(Release.version == version))
    if r is None:
        raise HTTPException(404, "Not found.")
    s.delete(r)
    s.commit()
    return {"ok": True}


# ───────────────────────────── the PCs ─────────────────────────────

@router.get("/v1/update/latest")
def update_latest(device: Device = Depends(device_of), s: Session = Depends(db)):
    r = latest(s)
    if r is None:
        return {"version": None}
    return {"version": r.version, "sha256": r.sha256, "size": r.size, "notes": r.notes, "filename": r.filename}


@router.get("/v1/update/download")
def update_download(device: Device = Depends(device_of), s: Session = Depends(db)):
    r = latest(s)
    if r is None:
        raise HTTPException(404, "No release yet.")
    return Response(content=r.data, media_type="application/octet-stream",
                    headers={"Content-Disposition": f'attachment; filename="{r.filename}"', "X-Zayn-Sha256": r.sha256,
                             "X-Zayn-Version": r.version})
