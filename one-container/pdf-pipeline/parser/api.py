import os
import subprocess
from pathlib import Path
from fastapi import FastAPI, HTTPException
from pydantic import BaseModel
from fastapi.responses import FileResponse
from fastapi import UploadFile, File, Form
import shutil
from fastapi import BackgroundTasks
import sys

from typing import Optional
from pydantic import BaseModel

from .download_from_excel import download_sections_from_xlsx
import re

# Регулярка для поиска PDF с ценами (например offer_appendix_9.pdf)
PRICE_PDF_RE = re.compile(r"offer[_-]?appendix(?:[_-]?\d+)?", re.IGNORECASE)

# Основные директории (берутся из ENV или по умолчанию /data)
DATA_DIR = Path(os.getenv("DATA_DIR", "/data"))
IN_DIR = DATA_DIR / "in"
OUT_DIR = DATA_DIR / "out"

app = FastAPI()

# Модель запроса для запуска парсинга
class RunReq(BaseModel):
    run_id: str
    docx: str
    pdf_subdir: str = "pdfs"
    price_pdf: Optional[str] = None
    download_attachments: bool = False
    embed_images: bool = False

# Модель запроса для скачивания zip
class ZipReq(BaseModel):
    run_id: str
    xlsx: Optional[str] = None
    out_root: Optional[str] = None
    zip_name: Optional[str] = None
    cleanup_after: bool = False


# Проверка, что сервис жив
@app.get("/health")
def health():
    return {"ok": True}


@app.post("/run")
def run(req: RunReq):
    # Проверка run_id
    run_id = (req.run_id or "").strip()
    if not run_id:
        raise HTTPException(400, "run_id is required")

    run_folder = IN_DIR / run_id
    if not run_folder.exists():
        raise HTTPException(404, f"run folder not found: {run_folder}")

    # Проверка docx файла
    docx_name = (req.docx or "").strip()
    if not docx_name:
        raise HTTPException(400, "docx is required")

    docx_path = run_folder / docx_name
    if not docx_path.exists():
        raise HTTPException(404, f"docx not found: {docx_path}")

    # Папка с PDF
    pdf_subdir = (getattr(req, "pdf_subdir", None) or "pdfs").strip()
    pdf_dir = run_folder / pdf_subdir
    if not pdf_dir.exists() or not pdf_dir.is_dir():
        raise HTTPException(404, f"pdfs folder not found: {pdf_dir}")

    price_pdf_name = (getattr(req, "price_pdf", None) or "").strip()

    # Если указан price_pdf — перемещаем его в корень run_folder
    if price_pdf_name:
        stuck = pdf_dir / price_pdf_name
        if stuck.exists():
            target = run_folder / price_pdf_name
            try:
                stuck.replace(target) 
            except Exception:
                shutil.copy2(stuck, target)
                stuck.unlink(missing_ok=True)

    # Автоматически ищем PDF с ценами по регулярке и переносим
    for p in pdf_dir.glob("*.pdf"):
        if PRICE_PDF_RE.search(p.name):
            target = run_folder / p.name
            if target.exists():
                continue
            try:
                p.replace(target)  
            except Exception:
                shutil.copy2(p, target)
                p.unlink(missing_ok=True)

    # Проверка, что PDF вообще есть
    pdf_files = list(pdf_dir.glob("*.pdf"))
    if not pdf_files:
        raise HTTPException(400, f"no pdf files in: {pdf_dir}")

    price_path = None
    if price_pdf_name:
        price_path = run_folder / price_pdf_name
        if not price_path.exists():
            raise HTTPException(404, f"price pdf not found: {price_path}")
        if not str(price_path).lower().endswith(".pdf"):
            raise HTTPException(400, f"price_pdf must be a .pdf file, got: {price_path.name}")

    # Создаем output директорию
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    out_file = OUT_DIR / f"{run_id}.xlsx"
    
    # Команда запуска CLI-парсера
    cmd = [
        sys.executable, "-m", "parser.checklist.cli",
        "--docx", str(docx_path),
        "--pdf", str(pdf_dir),
        "--out", str(out_file),
    ]

    # Дополнительные параметры
    if price_path is not None:
        cmd += ["--price-pdf", str(price_path)]

    if req.download_attachments:
        cmd += ["--download-attachments"]
    if req.embed_images:
        cmd += ["--embed-images"]

    # Запуск subprocess
    try:
        res = subprocess.run(cmd, capture_output=True, text=True, check=True)
    except subprocess.CalledProcessError as e:
        raise HTTPException(
            500,
            f"parser failed\nstdout:\n{e.stdout}\nstderr:\n{e.stderr}"
        )

    return {
        "ok": True,
        "run_id": run_id,
        "output": str(out_file),
        "stdout": res.stdout,
        "price_pdf_used": str(price_path) if price_path else None,
    }


@app.get("/result/{run_id}")
def result(run_id: str, background_tasks: BackgroundTasks, cleanup_after: bool = False):
    # Проверка run_id
    run_id = (run_id or "").strip()
    if not run_id:
        raise HTTPException(400, "run_id is required")

    out_file = OUT_DIR / f"{run_id}.xlsx"
    if not out_file.exists():
        raise HTTPException(404, f"result not found: {out_file}")

    # Удаление файла после скачивания (если нужно)
    if cleanup_after:
        background_tasks.add_task(lambda p: Path(p).unlink(missing_ok=True), str(out_file))

    return FileResponse(
        path=str(out_file),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=f"{run_id}.xlsx",
    )


@app.post("/upload")
async def upload(
    run_id: str = Form(...),
    file: UploadFile = File(...)
):
    # Создаем папку под run_id
    run_dir = IN_DIR / run_id
    run_dir.mkdir(parents=True, exist_ok=True)

    filename = (file.filename or "").strip()
    lower = filename.lower()

    is_pdf = lower.endswith(".pdf")
    is_price_pdf = is_pdf and PRICE_PDF_RE.search(lower) is not None

    # Определяем куда сохранять файл
    if is_price_pdf:
        target = run_dir / filename
    elif is_pdf:
        (run_dir / "pdfs").mkdir(exist_ok=True)
        target = run_dir / "pdfs" / filename
    else:
        target = run_dir / filename

    # Сохраняем файл
    with target.open("wb") as f:
        f.write(await file.read())

    return {"ok": True, "saved_to": str(target), "is_price_pdf": bool(is_price_pdf)}


@app.delete("/cleanup/{run_id}")
def cleanup(run_id: str):
    # Очистка всех файлов по run_id
    run_id = (run_id or "").strip()
    if not run_id:
        raise HTTPException(400, "run_id is required")

    run_folder = IN_DIR / run_id
    out_xlsx = OUT_DIR / f"{run_id}.xlsx"
    out_zip = OUT_DIR / f"{run_id}_downloaded_files.zip"
    out_folder = OUT_DIR / f"{run_id}_downloaded_files"

    if run_folder.exists():
        shutil.rmtree(run_folder, ignore_errors=True)

    if out_xlsx.exists():
        out_xlsx.unlink()

    if out_zip.exists():
        out_zip.unlink()

    if out_folder.exists():
        shutil.rmtree(out_folder, ignore_errors=True)

    return {
        "ok": True,
        "deleted_in": str(run_folder),
        "deleted_out_xlsx": str(out_xlsx),
        "deleted_out_zip": str(out_zip),
        "deleted_out_folder": str(out_folder),
    }


@app.post("/download-zip")
def download_zip(req: ZipReq, background_tasks: BackgroundTasks):
    # Проверка run_id
    run_id = (req.run_id or "").strip()
    if not run_id:
        raise HTTPException(400, "run_id is required")

    # Определяем путь к xlsx
    if req.xlsx:
        xlsx_path = Path(req.xlsx)
        if not xlsx_path.is_absolute():
            xlsx_path = OUT_DIR / req.xlsx
    else:
        xlsx_path = OUT_DIR / f"{run_id}.xlsx"

    if not xlsx_path.exists():
        raise HTTPException(404, f"xlsx not found: {xlsx_path}")

    OUT_DIR.mkdir(parents=True, exist_ok=True)

    # Куда складывать скачанные файлы
    out_root = Path(req.out_root) if req.out_root else (OUT_DIR / f"{run_id}_downloaded_files")
    if not out_root.is_absolute():
        out_root = OUT_DIR / out_root

    zip_name = req.zip_name or f"{run_id}_downloaded_files.zip"
    zip_path = OUT_DIR / zip_name

    # Скачивание файлов из Excel и упаковка в zip
    try:
        download_sections_from_xlsx(
            xlsx_path=str(xlsx_path),
            out_root=str(out_root),
            zip_name=zip_name,
        )
    except Exception as e:
        raise HTTPException(500, f"download_from_excel failed: {e}")

    if not zip_path.exists():
        raise HTTPException(500, f"zip was not created: {zip_path}")

    # Очистка после скачивания
    if req.cleanup_after:
        def _cleanup():
            try:
                if out_root.exists():
                    shutil.rmtree(out_root, ignore_errors=True)
                zip_path.unlink(missing_ok=True)
            except Exception:
                pass

        background_tasks.add_task(_cleanup)

    return FileResponse(
        path=str(zip_path),
        media_type="application/zip",
        filename=zip_name,
    )