import os
import shutil

from openpyxl import load_workbook

FILES_FOLDER = "/data/input"
OUTPUT_FOLDER = "/data/output"


def get_excel_files(folder: str) -> list[str]:
    if not os.path.exists(folder):
        raise FileNotFoundError(f"Папка не найдена: {folder}")

    files = [
        os.path.join(folder, file_name)
        for file_name in os.listdir(folder)
        if file_name.endswith(".xlsx") and not file_name.startswith("~$")
    ]

    if not files:
        raise FileNotFoundError(f"В папке {folder} нет Excel-файлов")

    return files


def ensure_output_folder(folder: str):
    os.makedirs(folder, exist_ok=True)


def is_number(value) -> bool:
    return isinstance(value, (int, float))


def to_number(value):
    return value if is_number(value) else 0


def is_formula_cell(cell) -> bool:
    return isinstance(cell.value, str) and cell.value.startswith("=")


def copy_single_file(source_file: str, output_file: str):
    shutil.copy2(source_file, output_file)
    print(f"Скопирован без изменений: {output_file}")


def compare_files_structure(files: list[str]) -> str:
    sheet_structures = []

    for file in files:
        wb = load_workbook(file)
        sheet_structures.append(
            [(ws.title, ws.max_row, ws.max_column) for ws in wb.worksheets]
        )
        wb.close()

    common_structure = max(
        set(tuple(structure) for structure in sheet_structures),
        key=sheet_structures.count,
    )

    for index, structure in enumerate(sheet_structures):
        if tuple(structure) != common_structure:
            print(f"Файл отличается по структуре: {files[index]}")
            return files[index]

    return "same"


def delete_mismatched_files(files: list[str], mismatched_file: str):
    if mismatched_file != "same":
        files.remove(mismatched_file)
        os.remove(mismatched_file)
        print(f"Удален файл с отличной структурой: {mismatched_file}")


def compare_file_contents(file: str, main_file: str) -> bool:
    wb_main = load_workbook(main_file, data_only=False)
    wb_current = load_workbook(file, data_only=False)

    try:
        for sheet_main, sheet_current in zip(wb_main.worksheets, wb_current.worksheets):
            if (
                sheet_main.max_row != sheet_current.max_row
                or sheet_main.max_column != sheet_current.max_column
            ):
                return False

            for row in range(1, sheet_main.max_row + 1):
                for col in range(1, sheet_main.max_column + 1):
                    cell_main = sheet_main.cell(row=row, column=col)
                    cell_current = sheet_current.cell(row=row, column=col)

                    if cell_main.value != cell_current.value:
                        return False
    finally:
        wb_main.close()
        wb_current.close()

    return True


def merge_numeric_cells(files: list[str], output_file: str):
    if len(files) == 1:
        copy_single_file(files[0], output_file)
        return

    # Keep formulas/styles from the first workbook and only sum plain numeric cells.
    wb_result = load_workbook(files[0], data_only=False)

    for file in files[1:]:
        wb = load_workbook(file, data_only=True)

        print(f"Суммируем: {file}")

        for ws_result, ws in zip(wb_result.worksheets, wb.worksheets):
            max_row = max(ws_result.max_row, ws.max_row)
            max_col = max(ws_result.max_column, ws.max_column)

            for row in range(1, max_row + 1):
                for col in range(1, max_col + 1):
                    cell_result = ws_result.cell(row=row, column=col)

                    # Preserve formula cells in the result workbook.
                    if is_formula_cell(cell_result):
                        continue

                    cell_current = ws.cell(row=row, column=col)
                    v1 = cell_result.value
                    v2 = cell_current.value

                    if is_number(v1) or is_number(v2):
                        cell_result.value = to_number(v1) + to_number(v2)

        wb.close()

    wb_result.save(output_file)
    wb_result.close()

    print(f"Файл сохранен: {output_file}")


def main():
    ensure_output_folder(OUTPUT_FOLDER)

    files = get_excel_files(FILES_FOLDER)

    print("Найденные файлы:")
    for file in files:
        print("-", file)

    if not files:
        raise ValueError("Нет файлов для обработки")

    main_file = files[0]
    files_to_remove = []

    for file in files[1:]:
        if not compare_file_contents(file, main_file):
            print(f"Файл {file} отличается по содержанию и будет удален.")
            files_to_remove.append(file)

    for file in files_to_remove:
        files.remove(file)
        os.remove(file)

    if not files:
        raise ValueError("После удаления отличающихся файлов не осталось файлов для обработки")

    merge_numeric_cells(files, os.path.join(OUTPUT_FOLDER, "result.xlsx"))


if __name__ == "__main__":
    main()
