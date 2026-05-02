import copy
import shutil
from pathlib import Path
from openpyxl import load_workbook

# Сколько строк сканировать в начале файла для определения "формата"
SCAN_ROWS = 30

# Минимальное количество текстовых ячеек, чтобы строка считалась "осмысленной"
MIN_TEXT = 1

# Имя итогового файла
OUTPUT_NAME = "merged.xlsx"


def get_excel_files(folder: Path) -> list[Path]:
    """
    Получает список всех .xlsx файлов в папке,
    кроме итогового файла (чтобы не зациклиться)
    """
    folder = Path(folder)
    return sorted(
        f for f in folder.glob("*.xlsx")
        if f.name != OUTPUT_NAME
    )


def get_meaningful_rows(filepath: Path) -> tuple[tuple[str, ...], tuple[str, ...]]:
    """
    Находит первые 1-2 "осмысленные" строки файла (по текстовым значениям)
    Используется для сравнения форматов файлов
    """
    wb = load_workbook(filepath, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    meaningful = []

    for row in ws.iter_rows(min_row=1, max_row=SCAN_ROWS, values_only=True):
        # Берем только текстовые ячейки
        text_cells = [
            v.strip().lower()
            for v in row
            if isinstance(v, str) and v.strip()
        ]

        # Если строка содержит текст — считаем её осмысленной
        if len(text_cells) >= MIN_TEXT:
            meaningful.append(tuple(text_cells))

        # Берем максимум 2 строки
        if len(meaningful) == 2:
            break

    wb.close()

    # Возвращаем 1-ю и 2-ю строки (если есть)
    first = meaningful[0] if len(meaningful) > 0 else ()
    second = meaningful[1] if len(meaningful) > 1 else ()
    return first, second


def row_key(row: tuple) -> tuple:
    """
    Приводит строку к нормализованному виду
    (для поиска дубликатов)
    """
    def norm(v):
        if v is None:
            return ""
        if isinstance(v, str):
            return v.strip().lower()
        return v

    return tuple(norm(v) for v in row)


def read_all_rows(filepath: Path) -> list[tuple]:
    """
    Читает все строки из Excel файла
    Убирает пустые хвостовые ячейки
    """
    wb = load_workbook(filepath, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    rows = []

    for row in ws.iter_rows(values_only=True):
        values = list(row)

        # Убираем пустые значения в конце строки
        while values and values[-1] is None:
            values.pop()

        # Добавляем только непустые строки
        if any(v is not None for v in values):
            rows.append(tuple(values))

    wb.close()
    return rows


def get_last_filled_row(ws) -> int:
    """
    Находит последнюю заполненную строку в листе
    """
    for row_idx in range(ws.max_row, 0, -1):
        for col_idx in range(1, ws.max_column + 1):
            value = ws.cell(row=row_idx, column=col_idx).value
            if value is not None and str(value).strip() != "":
                return row_idx
    return 1


def get_template_row_styles(ws, row_index: int) -> list:
    """
    Копирует стили строки (чтобы сохранить формат при добавлении новых строк)
    """
    styles = []
    for cell in ws[row_index]:
        styles.append(copy.copy(cell._style))
    return styles


def append_row_with_style(ws, values: tuple, template_styles: list, max_col: int, target_row: int) -> None:
    """
    Добавляет строку в таблицу с сохранением стилей
    """
    for col_idx in range(1, max_col + 1):
        cell = ws.cell(row=target_row, column=col_idx)

        # Записываем значение
        cell.value = values[col_idx - 1] if col_idx <= len(values) else None

        # Применяем стиль
        if col_idx <= len(template_styles):
            cell._style = copy.copy(template_styles[col_idx - 1])


def check_and_merge(input_dir: str | Path, output_dir: str | Path) -> dict:
    """
    Основная функция:
    - проверяет, что файлы одного формата
    - объединяет их
    - удаляет дубликаты
    - сохраняет результат
    """
    input_dir = Path(input_dir)
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    # Получаем список файлов
    xlsx_files = get_excel_files(input_dir)

    if not xlsx_files:
        return {"success": False, "message": "В input нет .xlsx файлов"}

    # Первый файл — эталон
    reference_path = xlsx_files[0]

    try:
        ref_first, _ = get_meaningful_rows(reference_path)
    except Exception as exc:
        return {"success": False, "message": f"Не удалось прочитать эталонный файл: {exc}"}

    if not ref_first:
        return {"success": False, "message": "В эталонном файле не найдена осмысленная строка"}

    ok_files = []
    bad_files = []

    # Проверяем остальные файлы на совпадение формата
    for filepath in xlsx_files:
        if filepath == reference_path:
            ok_files.append(filepath)
            continue

        try:
            first, _ = get_meaningful_rows(filepath)
        except Exception:
            bad_files.append(filepath.name)
            continue

        # Сравниваем первую осмысленную строку
        if first == ref_first:
            ok_files.append(filepath)
        else:
            bad_files.append(filepath.name)

    # Если есть файлы другого формата — ошибка
    if bad_files:
        return {
            "success": False,
            "message": "Форматы разные, проверьте формат",
            "bad_files": bad_files
        }

    # Копируем эталонный файл как основу
    output_path = output_dir / OUTPUT_NAME
    shutil.copy2(reference_path, output_path)

    # Читаем строки и запоминаем уже существующие
    existing_rows = read_all_rows(reference_path)
    seen_keys = {row_key(r) for r in existing_rows}

    # Открываем итоговый файл
    wb_out = load_workbook(output_path)
    ws_out = wb_out.worksheets[0]

    # Находим последнюю строку и стили
    last_filled_row = get_last_filled_row(ws_out)
    template_styles = get_template_row_styles(ws_out, last_filled_row)
    max_col = ws_out.max_column

    total_added = 0

    # Проходим по остальным файлам
    for filepath in ok_files[1:]:
        rows = read_all_rows(filepath)

        for row in rows:
            key = row_key(row)

            # Если строки еще нет — добавляем
            if key not in seen_keys:
                seen_keys.add(key)
                last_filled_row += 1

                append_row_with_style(
                    ws_out,
                    row,
                    template_styles,
                    max_col,
                    last_filled_row
                )

                total_added += 1

    # Сохраняем результат
    wb_out.save(output_path)

    return {
        "success": True,
        "message": "Файлы успешно объединены",
        "output_file": OUTPUT_NAME,
        "total_files": len(ok_files),
        "added_rows": total_added,
        "total_rows": len(seen_keys)
    }