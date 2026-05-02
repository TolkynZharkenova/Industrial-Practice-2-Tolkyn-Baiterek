import os
import shutil
import time
import uuid
import logging
from pathlib import Path
from typing import Literal

from fastapi import FastAPI, UploadFile, File, HTTPException, Request, Query
from fastapi.responses import FileResponse, JSONResponse
from starlette.status import HTTP_413_REQUEST_ENTITY_TOO_LARGE

from app.create_final import process_folder

LOG_LEVEL = os.getenv("LOG_LEVEL", "INFO").upper()
logging.basicConfig(level=LOG_LEVEL, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger("pm-dashboard")

app = FastAPI(title="PM Dashboard Processor")

DATA_DIR = Path(os.getenv("DATA_DIR", "/data"))
RUNS_DIR = DATA_DIR / "runs"

MAX_UPLOAD_MB = int(os.getenv("MAX_UPLOAD_MB", "80"))  
MAX_UPLOAD_BYTES = MAX_UPLOAD_MB * 1024 * 1024

def run_dir(run_id: str) -> Path:
    return RUNS_DIR / run_id


@app.on_event("startup")
def startup():
    RUNS_DIR.mkdir(parents=True, exist_ok=True)

def safe_filename(name: str) -> str:
    base = Path(name).name
    base = base.replace("\x00", "")
    return base


def ensure_run_exists(run_id: str) -> Path:
    r = run_dir(run_id)
    do_dir = r / "do_files"
    out_dir = r / "out"
    if not do_dir.exists() or not out_dir.exists():
        raise HTTPException(404, "run_id not found")
    return r


@app.exception_handler(Exception)
async def unhandled_exc_handler(request: Request, exc: Exception):
    log.exception("Unhandled error on %s %s", request.method, request.url.path)
    return JSONResponse(status_code=500, content={"error": "internal_error", "detail": str(exc)})


@app.get("/health")
def health():
    return {"ok": True, "runs_dir": str(RUNS_DIR)}


@app.post("/run")
def create_run():
    run_id = f"run_{int(time.time() * 1000)}_{uuid.uuid4().hex[:8]}"
    r = run_dir(run_id)
    (r / "do_files").mkdir(parents=True, exist_ok=True)
    (r / "out").mkdir(parents=True, exist_ok=True)
    log.info("Created run_id=%s", run_id)
    return {"run_id": run_id}


@app.get("/run/{run_id}")
def run_info(run_id: str):
    r = ensure_run_exists(run_id)
    do_dir = r / "do_files"
    out_dir = r / "out"
    return {
        "run_id": run_id,
        "uploaded": [p.name for p in sorted(do_dir.glob("*.xlsx"))],
        "outputs": [p.name for p in sorted(out_dir.glob("*.xlsx"))],
        "mtime": r.stat().st_mtime,
    }


@app.post("/upload/do/{run_id}")
async def upload_do(run_id: str, file: UploadFile = File(...)):
    r = ensure_run_exists(run_id)
    do_dir = r / "do_files"

    if not file.filename:
        raise HTTPException(400, "Empty filename")

    if not file.filename.lower().endswith(".xlsx"):
        raise HTTPException(400, "Only .xlsx allowed")

    filename = safe_filename(file.filename)
    dst = do_dir / filename

    written = 0
    try:
        with dst.open("wb") as f:
            while True:
                chunk = await file.read(1024 * 1024)  
                if not chunk:
                    break
                written += len(chunk)
                if MAX_UPLOAD_BYTES and written > MAX_UPLOAD_BYTES:
                    raise HTTPException(
                        HTTP_413_REQUEST_ENTITY_TOO_LARGE,
                        f"File too large (> {MAX_UPLOAD_MB} MB)"
                    )
                f.write(chunk)
    finally:
        await file.close()

    log.info("Uploaded run_id=%s file=%s bytes=%s", run_id, filename, written)
    return {"saved_as": filename, "bytes": written}


@app.post("/process/{run_id}")
def process(run_id: str):
    r = ensure_run_exists(run_id)
    do_dir = r / "do_files"
    out_dir = r / "out"

    files = sorted(do_dir.glob("*.xlsx"))
    if not files:
        raise HTTPException(400, "No .xlsx files uploaded into do_files")

    out_final = out_dir / "Final_MASTER_Dashboard_CLEAN.xlsx"
    out_garbage = out_dir / "MASTER_GARBAGE.xlsx"

    t0 = time.time()
    log.info("Process start run_id=%s files=%s", run_id, [p.name for p in files])

    for p in [out_final, out_garbage]:
        if p.exists():
            try:
                p.unlink()
            except Exception:
                pass

    try:
        process_folder(
            input_dir=do_dir,
            out_final=out_final,
            out_garbage=out_garbage,
        )
    except HTTPException:
        raise
    except Exception as e:
        log.exception("Process failed run_id=%s", run_id)
        raise HTTPException(500, f"process failed: {e}")

    dt = round(time.time() - t0, 3)
    log.info("Process done run_id=%s seconds=%s", run_id, dt)

    return {
        "run_id": run_id,
        "seconds": dt,
        "outputs": {"final": out_final.name, "garbage": out_garbage.name},
    }


@app.get("/download/{run_id}/{kind}")
def download(run_id: str, kind: Literal["final", "garbage"]):
    r = ensure_run_exists(run_id)
    out_dir = r / "out"

    filename = "Final_MASTER_Dashboard_CLEAN.xlsx" if kind == "final" else "MASTER_GARBAGE.xlsx"
    path = out_dir / filename
    if not path.exists():
        raise HTTPException(404, f"{filename} not found. Run /process first")

    return FileResponse(
        str(path),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=filename,
        headers={"X-Run-Id": run_id},
    )


@app.delete("/delete/{run_id}")
def delete_run(run_id: str):
    r = run_dir(run_id)
    if not r.exists():
        raise HTTPException(404, "run_id not found")
    shutil.rmtree(r, ignore_errors=True)
    log.info("Deleted run_id=%s", run_id)
    return {"deleted": run_id}


@app.post("/cleanup")
def cleanup(older_than_hours: int = Query(24, ge=1, le=24 * 365)):
    cutoff = time.time() - older_than_hours * 3600
    deleted = []

    for p in RUNS_DIR.glob("run_*"):
        if not p.is_dir():
            continue
        try:
            if p.stat().st_mtime < cutoff:
                shutil.rmtree(p, ignore_errors=True)
                deleted.append(p.name)
        except Exception:
            continue

    log.info("Cleanup older_than_hours=%s deleted=%s", older_than_hours, len(deleted))
    return {"deleted": deleted, "older_than_hours": older_than_hours}