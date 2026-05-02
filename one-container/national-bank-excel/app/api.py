from fastapi import FastAPI
from pydantic import BaseModel
import subprocess
from pathlib import Path
import sys
from fastapi.responses import FileResponse

# создаем приложение FastAPI
app = FastAPI()

# базовая директория текущего файла
BASE_DIR = Path(__file__).parent

# пути до скриптов
RATINGS_SCRIPT = BASE_DIR / "download_bank_ratings.py"
EXCEL_SCRIPT = BASE_DIR / "create_excel.py"

# путь до итогового файла
OUTPUT_FILE = Path("/data/output/Анализ_auto.xlsx")


# модель данных для входящего запроса
class RequestData(BaseModel):
    year: int       # год
    month: int      # месяц
    interval: int   # период (например, квартал или другой интервал)


# простой health-check
@app.get("/")
def root():
    return {"status": "ok"}


# запускает скрипт скачивания рейтингов банков
@app.get("/ratings")
def get_ratings():
    try:
        result = subprocess.run(
            [sys.executable, str(RATINGS_SCRIPT)],  # запускаем python-скрипт
            capture_output=True,  # ловим stdout/stderr
            text=True
        )

        # если скрипт завершился с ошибкой
        if result.returncode != 0:
            return {
                "status": "error",
                "stderr": result.stderr
            }

        # успешный результат
        return {
            "status": "ratings_created",
            "log": result.stdout
        }

    except Exception as e:
        return {"error": str(e)}


# создает Excel файл на основе переданных параметров
@app.post("/excel")
def create_excel(data: RequestData):
    try:
        result = subprocess.run(
            [
                sys.executable,
                str(EXCEL_SCRIPT),
                str(data.year),
                str(data.interval),
                str(data.month)
            ],
            capture_output=True,
            text=True
        )

        # проверка на ошибку выполнения скрипта
        if result.returncode != 0:
            return {
                "status": "error",
                "stderr": result.stderr
            }

        return {
            "status": "excel_created",
            "file": str(OUTPUT_FILE),  # путь до результата
            "log": result.stdout
        }

    except Exception as e:
        return {"error": str(e)}


# полный запуск: сначала рейтинги, потом Excel
@app.post("/run")
def full_run(data: RequestData):
    try:
        # шаг 1: скачивание рейтингов
        ratings = subprocess.run(
            [sys.executable, str(RATINGS_SCRIPT)],
            capture_output=True,
            text=True
        )

        if ratings.returncode != 0:
            return {
                "step": "ratings",
                "error": ratings.stderr
            }

        # шаг 2: создание Excel
        excel = subprocess.run(
            [
                sys.executable,
                str(EXCEL_SCRIPT),
                str(data.year),
                str(data.interval),
                str(data.month)
            ],
            capture_output=True,
            text=True
        )

        if excel.returncode != 0:
            return {
                "step": "excel",
                "error": excel.stderr
            }

        # если все ок
        return {
            "status": "done",
            "file": str(OUTPUT_FILE),
            "ratings_log": ratings.stdout,
            "excel_log": excel.stdout
        }

    except Exception as e:
        return {"error": str(e)}


# скачивание готового файла
@app.get("/download")
def download_file():
    # проверяем, существует ли файл
    if OUTPUT_FILE.exists():
        return FileResponse(
            path=OUTPUT_FILE,
            filename="Анализ_auto.xlsx",
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    return {"error": "file not found"}