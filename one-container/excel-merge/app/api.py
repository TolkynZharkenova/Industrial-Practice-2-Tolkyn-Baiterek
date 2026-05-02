import shutil
from pathlib import Path
from typing import List

from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import FileResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware

from app.script import check_and_merge, get_excel_files, OUTPUT_NAME

# Базовая директория для хранения данных (Docker volume)
DATA_DIR = Path("/data")

# Папка для входящих файлов
INPUT_DIR = DATA_DIR / "input"

# Папка для результатов обработки
OUTPUT_DIR = DATA_DIR / "output"

# Создаем папки, если их нет
INPUT_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# Инициализация FastAPI приложения
app = FastAPI(title="Excel Merge API")


# Настройка CORS (разрешаем любые запросы — нужно для n8n / фронта)
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


def clear_folder(folder: Path) -> None:
    """
    Полностью очищает папку (удаляет все файлы и подпапки)
    """
    folder.mkdir(parents=True, exist_ok=True)

    for item in folder.iterdir():
        if item.is_file():
            item.unlink()  # удаляем файл
        elif item.is_dir():
            shutil.rmtree(item)  # удаляем папку целиком


@app.get("/")
def root():
    """
    Проверка, что API работает
    """
    return {
        "success": True,
        "message": "API работает",
    }


@app.post("/reset")
def reset():
    """
    Очистка input и output папок
    """
    clear_folder(INPUT_DIR)
    clear_folder(OUTPUT_DIR)

    return {
        "success": True,
        "message": "input и output очищены",
    }


@app.post("/upload")
async def upload_files(files: List[UploadFile] = File(...)):
    """
    Загрузка Excel файлов (.xlsx) в папку input
    """
    if not files:
        raise HTTPException(status_code=400, detail="Файлы не переданы")

    saved_files = []

    for file in files:
        # Защита от путей типа ../../
        filename = Path(file.filename).name

        # Проверяем формат файла
        if not filename.lower().endswith(".xlsx"):
            raise HTTPException(
                status_code=400,
                detail=f"Файл {filename} не является .xlsx",
            )

        destination = INPUT_DIR / filename

        # Сохраняем файл на диск
        with destination.open("wb") as buffer:
            shutil.copyfileobj(file.file, buffer)

        saved_files.append(filename)

    return {
        "success": True,
        "message": "Файлы загружены в Docker volume",
        "files": saved_files,
        "input_dir": str(INPUT_DIR),
    }


@app.get("/files")
def list_files():
    """
    Получить список загруженных Excel файлов
    """
    files = [f.name for f in get_excel_files(INPUT_DIR)]

    return {
        "success": True,
        "files": files,
        "count": len(files),
        "input_dir": str(INPUT_DIR),
    }


@app.post("/process")
def process_files():
    """
    Запуск обработки файлов (проверка и merge)
    """
    try:
        result = check_and_merge(INPUT_DIR, OUTPUT_DIR)

        # Если обработка успешна — добавляем ссылку на скачивание
        if result.get("success"):
            result["download_url"] = "/download"

        return JSONResponse(content=result)

    except ValueError as exc:
        # Ошибки валидации (например, формат файлов)
        raise HTTPException(status_code=400, detail=str(exc))

    except Exception as exc:
        # Любая другая ошибка
        raise HTTPException(status_code=500, detail=f"Ошибка обработки: {exc}")


@app.get("/download")
def download_file():
    """
    Скачать итоговый Excel файл
    """
    output_path = OUTPUT_DIR / OUTPUT_NAME

    # Проверяем, что файл существует
    if not output_path.exists():
        raise HTTPException(status_code=404, detail="Готовый файл не найден")

    return FileResponse(
        path=output_path,
        filename=OUTPUT_NAME,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )