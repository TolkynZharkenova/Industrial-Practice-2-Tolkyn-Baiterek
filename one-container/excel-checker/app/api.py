#!/usr/bin/env python3
"""
REST API сервис для агрегации данных о проектах из Excel-файлов.
"""

import os
import shutil
import uuid
from pathlib import Path
from datetime import datetime
from typing import Optional, List
from dataclasses import dataclass
import re

from fastapi import FastAPI, File, UploadFile, HTTPException, BackgroundTasks, Query
from fastapi.responses import FileResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware
import pandas as pd
import uvicorn

# Импортируем функции из основного скрипта
from app.aggregate_projects import (
    extract_company_from_filename,
    read_projects_sheet,
    add_company_metadata,
    get_project_key,
    normalize_columns,
    detect_changes,
    find_problematic_rows,
    create_output,
)

app = FastAPI(
    title="PM Project Aggregation API",
    description="API для агрегации данных о проектах из Excel-файлов разных компаний",
    version="1.0.0"
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Хранилище временных файлов
UPLOAD_DIR = Path("/tmp/pm_aggregation")
UPLOAD_DIR.mkdir(exist_ok=True)

# Статус обработки
processing_status = {}


@dataclass
class FileInfo:
    """Информация о файле компании"""
    path: Path
    company: str
    date: str


def aggregate_projects_task(files: List[FileInfo], job_id: str, output_path: Path):
    """Фоновая задача агрегации проектов."""
    try:
        processing_status[job_id] = {"status": "processing", "message": "Начало обработки"}

        all_projects = []
        projects_by_company = {}

        # Читаем данные из каждого файла
        for i, file_info in enumerate(files):
            processing_status[job_id] = {
                "status": "processing",
                "message": f"Обработка {file_info.company} ({i+1}/{len(files)})"
            }

            df = read_projects_sheet(file_info.path)

            # Фильтруем: оставляем только строки, где ДО совпадает с компанией из имени файла
            if 'ДО' in df.columns:
                df = df[df['ДО'].astype(str).str.strip() == file_info.company]

            df = add_company_metadata(df, file_info.company, file_info.date, file_info.path.name)
            df['_project_key'] = df.apply(get_project_key, axis=1)

            all_projects.append(df)
            projects_by_company[file_info.company] = df

        # Объединяем все проекты
        aggregated = pd.concat(all_projects, ignore_index=True)

        # Удаляем полные дубликаты
        cols_for_dup_check = [c for c in aggregated.columns
                              if not c.startswith('_') and c != '№']
        aggregated = aggregated.drop_duplicates(subset=cols_for_dup_check, keep='first')

        # Определяем изменения
        changes = detect_changes(projects_by_company, aggregated)

        # Находим проблемные строки
        processing_status[job_id] = {"status": "processing", "message": "Проверка на проблемы"}
        problematic = find_problematic_rows(aggregated)

        # Создаем выходной файл (все 5 листов)
        create_output_file(aggregated, changes, problematic, output_path)

        processing_status[job_id] = {
            "status": "completed",
            "message": "Обработка завершена",
            "result": {
                "total_projects": len(aggregated),
                "unique_projects": aggregated['_project_key'].nunique(),
                "duplicates": len(changes),
                "problematic": len(problematic) if not problematic.empty else 0,
                "output_file": str(output_path)
            }
        }

    except Exception as e:
        processing_status[job_id] = {"status": "error", "message": str(e)}


def create_output_file(aggregated: pd.DataFrame, changes: pd.DataFrame, problematic: pd.DataFrame, output_path: Path):
    """Создает итоговый Excel-файл со всеми 5 листами."""
    # Используем полную функцию из aggregate_projects.py
    create_output(aggregated, changes, problematic, output_path)


@app.get("/")
async def root():
    """Корневой endpoint с информацией об API."""
    return {
        "service": "PM Project Aggregation API",
        "version": "1.0.0",
        "endpoints": {
            "upload": "POST /upload - Загрузка Excel файла",
            "process": "POST /process - Запуск агрегации",
            "status": "GET /status/{job_id} - Статус обработки",
            "download": "GET /download/{job_id} - Скачать результат",
            "problematic": "GET /problematic/{job_id} - Просмотр проблемных строк (JSON)"
        }
    }


@app.post("/upload")
async def upload_file(file: UploadFile = File(...)):
    """
    Загрузка Excel-файла для агрегации.
    Возвращает временный идентификатор файла.
    """
    if not file.filename.endswith(('.xlsx', '.xls')):
        raise HTTPException(400, "Только Excel файлы (.xlsx, .xls)")

    # Создаем уникальный ID для загрузки
    upload_id = str(uuid.uuid4())
    upload_subdir = UPLOAD_DIR / upload_id
    upload_subdir.mkdir(exist_ok=True)

    # Сохраняем файл
    file_path = upload_subdir / file.filename
    with open(file_path, "wb") as f:
        shutil.copyfileobj(file.file, f)

    return {
        "upload_id": upload_id,
        "filename": file.filename,
        "message": "Файл загружен. Используйте /process для обработки."
    }


@app.post("/upload-multiple")
async def upload_multiple_files(files: List[UploadFile] = File(...)):
    """
    Загрузка нескольких Excel-файлов для агрегации.
    Возвращает временный идентификатор сессии.
    """
    for file in files:
        if not file.filename.endswith(('.xlsx', '.xls')):
            raise HTTPException(400, f"Файл {file.filename} не Excel")

    # Создаем уникальный ID для сессии
    session_id = str(uuid.uuid4())
    session_dir = UPLOAD_DIR / session_id
    session_dir.mkdir(exist_ok=True)

    uploaded = []
    for file in files:
        file_path = session_dir / file.filename
        with open(file_path, "wb") as f:
            shutil.copyfileobj(file.file, f)
        uploaded.append(file.filename)

    return {
        "session_id": session_id,
        "files": uploaded,
        "message": f"Загружено {len(uploaded)} файлов. Используйте /process/{{session_id}} для обработки."
    }


@app.post("/process/{session_id}")
async def process_files(session_id: str, background_tasks: BackgroundTasks):
    """
    Запуск агрегации загруженных файлов.
    Возвращает job_id для отслеживания статуса.
    """
    session_dir = UPLOAD_DIR / session_id
    if not session_dir.exists():
        raise HTTPException(404, "Сессия не найдена")

    # Находим все Excel файлы в сессии
    excel_files = list(session_dir.glob("*.xlsx")) + list(session_dir.glob("*.xls"))
    if not excel_files:
        raise HTTPException(400, "В сессии нет Excel файлов")

    # Создаем список FileInfo
    files = []
    for file_path in excel_files:
        company, date = extract_company_from_filename(file_path.name)
        files.append(FileInfo(path=file_path, company=company, date=date))

    # Создаем job_id и путь для результата
    job_id = str(uuid.uuid4())
    output_path = session_dir / f"result_{job_id}.xlsx"

    # Запускаем фоновую задачу
    background_tasks.add_task(aggregate_projects_task, files, job_id, output_path)

    return {
        "job_id": job_id,
        "session_id": session_id,
        "files_count": len(files),
        "companies": [f.company for f in files],
        "message": "Обработка запущена. Используйте /status/{job_id} для проверки."
    }


@app.get("/status/{job_id}")
async def get_status(job_id: str):
    """Проверка статуса обработки."""
    if job_id not in processing_status:
        raise HTTPException(404, "Job не найден")
    return processing_status[job_id]


@app.get("/download/{job_id}")
async def download_result(job_id: str):
    """
    Скачать итоговый файл агрегации.
    """
    if job_id not in processing_status:
        raise HTTPException(404, "Job не найден")

    status = processing_status[job_id]
    if status["status"] != "completed":
        raise HTTPException(400, f"Обработка не завершена. Статус: {status['status']}")

    output_path = Path(status["result"]["output_file"])
    if not output_path.exists():
        raise HTTPException(404, "Файл не найден")

    return FileResponse(
        output_path,
        filename=f"Aggregated_Projects_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.get("/problematic/{job_id}")
async def get_problematic(job_id: str):
    """
    Получить список проблемных строк в формате JSON.
    """
    if job_id not in processing_status:
        raise HTTPException(404, "Job не найден")

    status = processing_status[job_id]
    if status["status"] != "completed":
        raise HTTPException(400, f"Обработка не завершена. Статус: {status['status']}")

    # Находим сессию и читаем проблемные строки из Excel
    output_path = Path(status["result"]["output_file"])
    session_dir = output_path.parent

    # Ищем исходные файлы и пересчитываем проблемные строки
    excel_files = list(session_dir.glob("*.xlsx")) + list(session_dir.glob("*.xls"))
    excel_files = [f for f in excel_files if not f.name.startswith("result_")]

    files = []
    for file_path in excel_files:
        company, date = extract_company_from_filename(file_path.name)
        files.append(FileInfo(path=file_path, company=company, date=date))

    all_projects = []
    for file_info in files:
        df = read_projects_sheet(file_info.path)
        if 'ДО' in df.columns:
            df = df[df['ДО'].astype(str).str.strip() == file_info.company]
        df = add_company_metadata(df, file_info.company, file_info.date, file_info.path.name)
        df['_project_key'] = df.apply(get_project_key, axis=1)
        all_projects.append(df)

    if not all_projects:
        return {"problematic": []}

    aggregated = pd.concat(all_projects, ignore_index=True)
    cols_for_dup_check = [c for c in aggregated.columns if not c.startswith('_') and c != '№']
    aggregated = aggregated.drop_duplicates(subset=cols_for_dup_check, keep='first')

    problematic = find_problematic_rows(aggregated)

    if problematic.empty:
        return {"problematic": [], "count": 0}

    # Конвертируем в JSON
    prob_export = problematic.copy()
    prob_service_cols = [c for c in prob_export.columns if c.startswith('_') and c != '_issues']
    prob_export = prob_export.drop(columns=prob_service_cols)

    # Оставляем только ключевые поля
    key_fields = ['№', 'ДО', 'Заемщик', 'БИН', 'Наименование проекта / программы', '_issues', '_company']
    available_fields = [f for f in key_fields if f in prob_export.columns]
    prob_export = prob_export[available_fields]

    return {
        "count": len(prob_export),
        "problematic": prob_export.to_dict(orient='records')
    }


@app.get("/jobs")
async def list_jobs():
    """Список всех активных и завершенных задач."""
    return {
        "jobs": [
            {"job_id": k, **v} for k, v in processing_status.items()
        ]
    }


@app.delete("/cleanup/{session_id}")
async def cleanup_session(session_id: str):
    """Очистить сессию и удалить временные файлы."""
    session_dir = UPLOAD_DIR / session_id
    if session_dir.exists():
        shutil.rmtree(session_dir)
        return {"message": f"Сессия {session_id} удалена"}
    return {"message": "Сессия не найдена"}


if __name__ == "__main__":
    uvicorn.run(app, host="0.0.0.0", port=8000)
