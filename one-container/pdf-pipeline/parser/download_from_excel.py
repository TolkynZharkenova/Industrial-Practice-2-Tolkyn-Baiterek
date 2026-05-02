import re
import zipfile
from pathlib import Path
from urllib.parse import urlparse

import requests
from openpyxl import load_workbook
import browser_cookie3

# Секции, которые нас интересуют (из Excel)
SECTION_CODES = ["4.1", "4.2", "4.3", "4.4"]
SUPPLIERS_TITLE = "Потенциальные поставщики"

# Регулярка для определения секций вида 4.1.1, 4.2.3 и т.д.
SECTION_PREFIX_RE = re.compile(r"^(4\.[1-4])(?:\.\d+)*$")


def safe_name(s: str, max_len: int = 120) -> str:
    """Очищает имя файла от запрещённых символов"""
    s = (s or "").strip()
    s = re.sub(r"[\\/:*?\"<>|]+", "_", s)
    s = re.sub(r"\s+", " ", s).strip()
    if not s:
        return "UNKNOWN"
    return s[:max_len]


def guess_filename_from_url(url: str, fallback: str = "file") -> str:
    """Пытается извлечь имя файла из URL"""
    try:
        path = urlparse(url).path or ""
        base = path.split("/")[-1]
        if base:
            return safe_name(base, 180)
    except Exception:
        pass
    return safe_name(fallback, 180)


def _is_probably_html(resp: requests.Response) -> bool:
    """Проверяет, что ответ — это HTML (например, страница логина вместо файла)"""
    ctype = (resp.headers.get("Content-Type") or "").lower()
    if "text/html" in ctype:
        return True
    head = (resp.content or b"")[:500].lstrip().lower()
    return head.startswith(b"<!doctype html") or head.startswith(b"<html") or b"<html" in head[:200]


def download_file(url: str, out_path: Path) -> tuple[bool, str | None, bool]:
    """Скачивает файл по URL"""
    try:
        cj = None
        try:
            # Пытаемся взять cookies из Chrome (для авторизации)
            cj = browser_cookie3.chrome(domain_name="eep.mitwork.kz")
        except Exception as e:
            print(f"[WARN] browser_cookie3 failed, continue without cookies: {e}")

        resp = requests.get(
            url,
            cookies=cj,
            timeout=60,
            allow_redirects=True,
            headers={"User-Agent": "Mozilla/5.0", "Referer": "https://eep.mitwork.kz/"},
        )
        resp.raise_for_status()

        # Если получили HTML вместо файла — скорее всего нужна авторизация
        if _is_probably_html(resp):
            return False, "Got HTML page instead of file (auth required?)", True

        out_path.write_bytes(resp.content)
        return True, None, False

    except Exception as e:
        return False, str(e), False


def zip_folder(folder: Path, zip_path: Path) -> Path:
    """Архивирует папку в zip"""
    if zip_path.exists():
        zip_path.unlink()

    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for fp in folder.rglob("*"):
            if fp.is_file():
                zf.write(fp, arcname=str(fp.relative_to(folder.parent)))
    return zip_path


def _append_skip_log(sec_dir: Path, line: str) -> None:
    """Логирует пропущенные файлы (например HTML вместо PDF)"""
    log_path = sec_dir / "skipped_html.txt"
    with open(log_path, "a", encoding="utf-8") as f:
        f.write(line.rstrip() + "\n")


def find_suppliers(ws, max_scan_rows: int = 40) -> tuple[int, int, list[tuple[int, str]]]:
    """
    Находит строку с заголовком "Потенциальные поставщики",
    затем читает имена поставщиков справа.
    """
    title_row = None
    title_col = None

    # Ищем заголовок
    for r in range(1, min(ws.max_row, max_scan_rows) + 1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if not v:
                continue
            if str(v).strip().lower() == SUPPLIERS_TITLE.lower():
                title_row, title_col = r, c
                break
        if title_row:
            break

    if not title_row:
        raise RuntimeError(f"Не нашёл заголовок '{SUPPLIERS_TITLE}' в первых {max_scan_rows} строках.")

    supplier_row = title_row + 1
    supplier_col_start = title_col

    suppliers: list[tuple[int, str]] = []
    c = supplier_col_start

    # Читаем поставщиков вправо
    while c <= ws.max_column:
        v = ws.cell(row=supplier_row, column=c).value
        if v is None or str(v).strip() == "":
            break
        suppliers.append((c, safe_name(str(v))))
        c += 1

    if not suppliers:
        raise RuntimeError("Нашёл строку поставщиков, но имена пустые.")

    return supplier_row, supplier_col_start, suppliers


def get_section_prefix(cell_value) -> str | None:
    """Определяет секцию (4.1, 4.2, ...) из значения ячейки"""
    if cell_value is None:
        return None
    s = str(cell_value).strip()
    m = SECTION_PREFIX_RE.match(s)
    if not m:
        return None
    prefix = m.group(1)
    return prefix if prefix in SECTION_CODES else None


def download_sections_from_xlsx(
    xlsx_path: str,
    out_root: str = "downloaded_files",
    zip_name: str = "downloaded_files.zip",
    code_col: int = 1,
):
    """Основная функция: читает Excel и скачивает файлы по ссылкам"""
    xlsx = Path(xlsx_path)
    if not xlsx.exists():
        raise FileNotFoundError(f"Excel not found: {xlsx}")

    out_root_p = Path(out_root)
    out_root_p.mkdir(parents=True, exist_ok=True)

    wb = load_workbook(xlsx, data_only=True)
    ws = wb.active

    # Находим поставщиков
    supplier_row, supplier_col_start, suppliers = find_suppliers(ws)
    print("Supplier header row:", supplier_row, "start_col:", supplier_col_start)
    print("Suppliers:", [name for _, name in suppliers])

    # Начинаем после строки с поставщиками
    CODE_START_ROW = supplier_row + 1

    # Проходим по каждому поставщику
    for col_idx, supplier_name in suppliers:
        supplier_dir = out_root_p / supplier_name
        supplier_dir.mkdir(parents=True, exist_ok=True)

        # Статистика скачивания
        stats = {code: {"downloaded": 0, "skipped_html": 0, "failed": 0} for code in SECTION_CODES}
        seen_urls_per_section = {code: set() for code in SECTION_CODES}

        for r in range(CODE_START_ROW, ws.max_row + 1):
            prefix = get_section_prefix(ws.cell(row=r, column=code_col).value)
            if not prefix:
                continue

            cell = ws.cell(row=r, column=col_idx)
            hl = cell.hyperlink
            if not hl:
                continue

            url = hl.target
            if not url:
                continue

            # Защита от дубликатов
            if url in seen_urls_per_section[prefix]:
                continue
            seen_urls_per_section[prefix].add(url)

            sec_dir = supplier_dir / prefix
            sec_dir.mkdir(parents=True, exist_ok=True)

            label = cell.value
            label = str(label).strip() if label is not None else ""

            # Формируем имя файла
            fname = safe_name(label, 180) if label else guess_filename_from_url(
                url, fallback=f"download_{stats[prefix]['downloaded'] + 1}"
            )
            target = sec_dir / fname

            ok, err, was_html = download_file(url, target)

            # Обработка результата
            if not ok:
                if was_html:
                    stats[prefix]["skipped_html"] += 1
                    _append_skip_log(sec_dir, f"[HTML] {url}")
                    print(f"[SKIP HTML] {supplier_name} {prefix}: {url}")
                else:
                    stats[prefix]["failed"] += 1
                    print(f"[FAILED] {supplier_name} {prefix}: {url} | {err}")
            else:
                stats[prefix]["downloaded"] += 1

        # Вывод статистики
        for code in SECTION_CODES:
            s = stats[code]
            print(f"{supplier_name} / {code}: downloaded={s['downloaded']}, skipped_html={s['skipped_html']}, failed={s['failed']}")

    # Архивируем результат
    zip_path = Path(out_root).parent / zip_name
    zip_folder(out_root_p, zip_path)
    print("DONE ZIP:", zip_path)


if __name__ == "__main__":
    import argparse

    # CLI запуск
    p = argparse.ArgumentParser()
    p.add_argument("--xlsx", required=True, help="Path to exported checklist.xlsx")
    p.add_argument("--out-root", default="downloaded_files")
    p.add_argument("--zip-name", default="downloaded_files.zip")
    p.add_argument("--code-col", type=int, default=1, help="Column with codes like 4.1.1 (1=A, 2=B, ...)")
    args = p.parse_args()

    download_sections_from_xlsx(
        xlsx_path=args.xlsx,
        out_root=args.out_root,
        zip_name=args.zip_name,
        code_col=args.code_col,
    )