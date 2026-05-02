from __future__ import annotations

import os
import uuid
from datetime import date, datetime, timedelta
from pathlib import Path

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse
import shutil

from .skud_pg_pipeline import fetch_skud_holding
from .skud_processor import process_skud_data
from .load_to_postgres import load_excel_to_postgres


BASE_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = BASE_DIR.parent

TMP_DIR = Path(os.getenv("TMP_DIR", "/data/tmp"))
RAW_DIR = Path(os.getenv("RAW_DIR", "/data/raw"))
PROCESSED_DIR = Path(os.getenv("PROCESSED_DIR", "/data/processed"))

TMP_DIR.mkdir(parents=True, exist_ok=True)
RAW_DIR.mkdir(parents=True, exist_ok=True)
PROCESSED_DIR.mkdir(parents=True, exist_ok=True)

DIRECTORY_FILE = Path(os.getenv("DIRECTORY_FILE", "/reference_data.xlsx"))
DEFAULT_COMPARISON_FILE = Path(os.getenv("COMPARISON_FILE", "/data/employee_schedule_map.xlsx"))

# если comparison файл отсутствует в volume - скопировать дефолтный
if not DEFAULT_COMPARISON_FILE.exists():
    source_default = PROJECT_ROOT / "employee_schedule_map.xlsx"
    if source_default.exists():
        DEFAULT_COMPARISON_FILE.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy(source_default, DEFAULT_COMPARISON_FILE)
        print(f"Default employee_schedule_map.xlsx copied to {DEFAULT_COMPARISON_FILE}")
    else:
        print(f"Default employee_schedule_map.xlsx not found at {source_default}")

app = FastAPI(title="SKUD Processor API")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
    expose_headers=["Content-Disposition", "X-Run-Id"],
)


@app.get("/health")
def health():
    return {"status": "ok"}


@app.post("/process")
async def process_skud(
    employee_schedule_map: UploadFile | None = File(None),
    target_date: str | None = Form(None),
    return_excel: bool = Form(False),
):
    run_id = uuid.uuid4().hex[:12]

    if target_date:
        try:
            parsed_date = datetime.strptime(target_date, "%Y-%m-%d").date()
        except ValueError:
            raise HTTPException(
                status_code=400,
                detail="target_date должен быть в формате YYYY-MM-DD",
            )
    else:
        parsed_date = date.today() - timedelta(days=1)

    raw_csv_path = RAW_DIR / f"{run_id}_skud_raw.csv"
    result_excel_path = PROCESSED_DIR / f"{run_id}_skud_result.xlsx"

    if not DIRECTORY_FILE.exists():
        raise HTTPException(
            status_code=400,
            detail=f"Файл справочника не найден: {DIRECTORY_FILE}",
        )

    if employee_schedule_map is not None:
        filename = employee_schedule_map.filename or ""
        if not filename.lower().endswith(".xlsx"):
            raise HTTPException(
                status_code=400,
                detail="Нужен .xlsx файл со справочником",
            )

        comparison_path = TMP_DIR / f"{run_id}_employee_schedule_map.xlsx"

        try:
            with open(comparison_path, "wb") as f:
                while True:
                    chunk = await employee_schedule_map.read(1024 * 1024)
                    if not chunk:
                        break
                    f.write(chunk)
        finally:
            await employee_schedule_map.close()

        comparison_source = "uploaded"
    else:
        comparison_path = DEFAULT_COMPARISON_FILE
        if not comparison_path.exists():
            raise HTTPException(
                status_code=400,
                detail=f"Файл справочника не найден: {comparison_path}",
            )

        comparison_source = "default"

    try:
        csv_path = fetch_skud_holding(
            target_date=parsed_date,
            output_csv=raw_csv_path,
        )

        process_skud_data(
            input_excel=str(csv_path),
            directory_excel=str(DIRECTORY_FILE),
            output_excel=str(result_excel_path),
            csv_file=None,
            comparison_excel=str(comparison_path),
        )

        inserted_rows = load_excel_to_postgres(
            excel_path=str(result_excel_path),
            report_date=parsed_date,
            run_id=run_id,
        )

        if return_excel:
            return FileResponse(
                path=result_excel_path,
                filename=f"skud_result_{parsed_date}.xlsx",
                media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                headers={"X-Run-Id": run_id},
            )

        return JSONResponse(
            {
                "status": "ok",
                "message": "Обработка завершена успешно",
                "run_id": run_id,
                "target_date": str(parsed_date),
                "comparison_source": comparison_source,
                "comparison_file_used": str(comparison_path),
                "raw_csv": str(csv_path),
                "result_excel": str(result_excel_path),
                "inserted_rows": inserted_rows,
            },
            headers={"X-Run-Id": run_id},
        )

    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Ошибка обработки: {str(e)}")
    

@app.post("/update_skud_list")
async def update_skud_list(
    employee_schedule_map: UploadFile = File(...),
):
    filename = employee_schedule_map.filename or ""

    if not filename.lower().endswith(".xlsx"):
        raise HTTPException(
            status_code=400,
            detail="Нужен .xlsx файл",
        )

    target_path = DEFAULT_COMPARISON_FILE
    target_path.parent.mkdir(parents=True, exist_ok=True)

    try:
        await employee_schedule_map.seek(0)

        with open(target_path, "wb") as buffer:
            while True:
                chunk = await employee_schedule_map.read(1024 * 1024)
                if not chunk:
                    break
                buffer.write(chunk)

        print(f"employee_schedule_map.xlsx saved to {target_path}")

    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Ошибка сохранения файла: {str(e)}",
        )

    finally:
        await employee_schedule_map.close()

    return {
        "status": "ok",
        "message": "Файл employee_schedule_map.xlsx успешно обновлен",
        "comparison_file_used": str(target_path),
    }