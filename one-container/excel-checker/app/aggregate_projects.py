#!/usr/bin/env python3
"""
Агрегация данных о проектах из Excel-файлов разных компаний.
Создает итоговый файл с двумя листами:
  1. Агрегированные данные по всем проектам
  2. Изменения (добавленные, удаленные, измененные проекты)
"""

import pandas as pd
import re
from pathlib import Path
from dataclasses import dataclass
from typing import Optional
from datetime import datetime


@dataclass
class FileInfo:
    """Информация о файле компании"""
    path: Path
    company: str
    date: str


def extract_company_from_filename(filename: str) -> tuple[Optional[str], Optional[str]]:
    """Извлекает название компании и дату из имени файла.

    Компания ищется по списку известных ДО (БРК, ФРП, QIC и т.д.)
    в любом месте имени файла.
    """
    # Список известных ДО
    known_companies = ['БРК', 'ФРП', 'QIC', 'АКК', 'ЭКА']

    # Ищем компанию в имени файла (без учета регистра)
    filename_upper = filename.upper()
    company = None
    for comp in known_companies:
        if comp.upper() in filename_upper:
            company = comp
            break

    # Извлекаем дату (любой формат YYYY.MM.DD или YYYY-MM-DD)
    date_pattern = r'(\d{4}[\.\-]\d{2}[\.\-]\d{2})'
    date_match = re.search(date_pattern, filename)
    date = date_match.group(1) if date_match else None

    return company, date


def get_company_from_do_column(df: pd.DataFrame) -> Optional[str]:
    """Извлекает компанию из колонки ДО (первое непустое значение)."""
    if 'ДО' not in df.columns:
        return None

    # Берём первое непустое значение из колонки ДО
    do_values = df['ДО'].dropna().astype(str).str.strip()
    do_values = do_values[do_values != '']

    if len(do_values) > 0:
        return do_values.iloc[0]

    return None


def find_project_files(directory: Path) -> list[FileInfo]:
    """Находит все Excel-файлы с проектами в директории."""
    files = []
    # Ищем любые Excel файлы, кроме результатов агрегации
    for file in directory.glob("*.xlsx"):
        # Пропускаем файлы результатов и временные файлы Excel (~$)
        if file.name.startswith('Aggregated') or file.name.startswith('result_') or file.name.startswith('~$'):
            continue
        # Пробуем извлечь компанию и дату из имени
        company, date = extract_company_from_filename(file.name)
        files.append(FileInfo(path=file, company=company or "Unknown", date=date or "Unknown"))
    return files


def read_projects_sheet(file_path: Path) -> pd.DataFrame:
    """Читает лист 'Перечень' из файла Excel."""
    # Читаем без заголовка сначала, чтобы найти реальную строку заголовка
    df_raw = pd.read_excel(file_path, sheet_name='Перечень', header=None)

    # Ищем строку с заголовком (где в колонке 0 значение '№')
    header_row = None
    for idx, row in df_raw.iterrows():
        if str(row.iloc[0]).strip() == '№':
            header_row = idx
            break

    if header_row is None:
        raise ValueError(f"Не найдена строка заголовка (№) в файле {file_path}")

    # Перечитываем с правильным заголовком
    df = pd.read_excel(file_path, sheet_name='Перечень', header=header_row)

    # Нормализуем названия колонок (убираем лишние пробелы)
    df = normalize_columns(df)

    # Удаляем строки, где № пустой или не является числом (это не проекты)
    df = df[pd.to_numeric(df['№'], errors='coerce').notna()]

    return df


def add_company_metadata(df: pd.DataFrame, company: str, date: str, source_file: str) -> pd.DataFrame:
    """Добавляет метаданные компании к датафрейму."""
    df = df.copy()
    df['_company'] = company
    df['_date'] = date
    df['_source_file'] = source_file
    return df


def get_project_key(row) -> str:
    """Создает уникальный ключ проекта для сравнения."""
    # Используем комбинацию: БИН + Наименование проекта
    bin_value = str(row.get('БИН', '')).strip()
    name = str(row.get('Наименование проекта / программы', '')).strip()
    return f"{bin_value}_{name}"


def aggregate_projects(files: list[FileInfo]) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Агрегирует проекты из всех файлов и определяет изменения.

    Возвращает:
        - aggregated_df: DataFrame со всеми проектами
        - changes_df: DataFrame с изменениями
    """
    all_projects = []
    projects_by_company = {}

    # Читаем данные из каждого файла
    for file_info in files:
        print(f"Обработка файла: {file_info.path.name}")

        df = read_projects_sheet(file_info.path)

        # Определяем компанию: сначала из имени файла, если нет — из колонки ДО
        company = file_info.company
        if company == "Unknown" or company is None:
            company_from_do = get_company_from_do_column(df)
            if company_from_do:
                company = company_from_do
                print(f"  Компания определена из колонки ДО: {company}")
            else:
                company = "Unknown"

        # Фильтруем: оставляем только строки, где ДО совпадает с определенной компанией
        original_count = len(df)
        if 'ДО' in df.columns and company != "Unknown":
            df = df[df['ДО'].astype(str).str.strip() == company]
            filtered_count = original_count - len(df)
            if filtered_count > 0:
                print(f"  Отфильтровано {filtered_count} строк, где ДО != {company}")

        df = add_company_metadata(df, company, file_info.date, file_info.path.name)

        # Добавляем ключ проекта
        df['_project_key'] = df.apply(get_project_key, axis=1)

        all_projects.append(df)
        projects_by_company[company] = df

    # Объединяем все проекты
    aggregated = pd.concat(all_projects, ignore_index=True)

    # Удаляем полные дубликаты (все колонки одинаковые, кроме служебных и №)
    before_dedup = len(aggregated)
    cols_for_dup_check = [c for c in aggregated.columns
                          if not c.startswith('_') and c != '№']
    aggregated = aggregated.drop_duplicates(subset=cols_for_dup_check, keep='first')
    after_dedup = len(aggregated)
    if before_dedup != after_dedup:
        print(f"  Удалено {before_dedup - after_dedup} полных дубликатов")

    # Определяем изменения (межкомпанийные дубликаты)
    changes = detect_changes(projects_by_company, aggregated)

    # Находим проблемные строки
    problematic = find_problematic_rows(aggregated)

    return aggregated, changes, problematic


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Очищает названия колонок от лишних пробелов."""
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df


def detect_changes(projects_by_company: dict[str, pd.DataFrame], aggregated: pd.DataFrame) -> pd.DataFrame:
    """
    Определяет изменения между файлами компаний.

    Логика:
    - Проекты разных компаний не сравниваются между собой
    - Если один проект есть в файлах разных компаний — это межкомпанийный дубликат
    """
    changes = []

    # 1. Находим проекты, которые есть у нескольких компаний (межкомпанийные дубликаты)
    grouped = aggregated.groupby('_project_key')

    for project_key, group in grouped:
        companies = group['_company'].unique()
        if len(companies) > 1:
            # Проект есть у нескольких компаний — записываем как "межкомпанийный"
            for _, row in group.iterrows():
                changes.append({
                    'Тип изменения': 'Межкомпанийный проект',
                    'Ключ проекта': project_key,
                    'Компания': row['_company'],
                    'Наименование проекта': row.get('Наименование проекта / программы', row.get('Наименование проекта', '')),
                    'БИН': row.get('БИН', ''),
                    'Дополнительно': f'Присутствует в файлах: {", ".join(companies)}',
                    'Файл': row['_source_file']
                })

    return pd.DataFrame(changes)


def find_problematic_rows(df: pd.DataFrame) -> pd.DataFrame:
    """
    Находит проблемные строки:
    - БИН пустой, 'н/д', 'не применимо' или начинается с маленькой буквы
    - В числовых колонках не-цифровые значения
    - Слова начинаются с маленькой буквы (в текстовых полях)
    - В наименовании заемщика есть "(N сделка)" или "(N-сделка)"
    """
    problematic = []
    numeric_cols = [
        'Стоимость проекта, млн тенге',
        'Запрашиваемая / одобренная сумма займа, млн тенге',
        'Освоение в 2025 (план)', 'Освоение в 2025 (факт)',
        'Освоение в 2026 (план)', 'Освоение в 2026 (факт)',
        'Освоение в 2027 (план)', 'Освоение в 2028 (план)'
    ]

    for idx, row in df.iterrows():
        issues = []

        # Проверяем БИН
        bin_val = str(row.get('БИН', '')).strip().lower()
        if bin_val in ['', 'н/д', 'не применимо', 'nan', 'none'] or not bin_val:
            issues.append('Пустой или недопустимый БИН')
        elif bin_val[0].islower():
            issues.append('БИН начинается с маленькой буквы')

        # Проверяем наименование проекта на регистр
        name = str(row.get('Наименование проекта / программы', '')).strip()
        if name and name[0].islower():
            issues.append('Название проекта начинается с маленькой буквы')

        # Проверяем наименование заемщика на паттерны (N сделка), (N-сделка), транш
        borrower = str(row.get('Наименование заемщика',
                               row.get('Заемщик',
                               row.get('Контрагент',
                               row.get('Наименование Заявителя', ''))))).strip()
        if borrower:
            # Паттерны: (10 сделка), (9-сделка), (транш 1), и т.п.
            import re
            deal_pattern = r'\(\s*\d+\s*[-\s]?сделка\s*\)|\(\s*\d+\s*[-\s]?транш\s*\)|\(\s*сделка\s*\d+\s*\)|\(\s*транш\s*\d+\s*\)'
            if re.search(deal_pattern, borrower, re.IGNORECASE):
                issues.append('В наименовании заемщика указан номер сделки/транша — укажите это в наименовании проекта, а не заемщика')

        # Проверяем числовые колонки
        for col in numeric_cols:
            if col in df.columns:
                val = row.get(col)
                val_str = str(val).strip() if pd.notna(val) else ''

                # Проверяем на пусто, прочерк, тире
                if val_str in ['', '-', '—', '–', 'н/д', 'н/б', 'nan', 'none']:
                    issues.append(f'Пустое значение в колонке "{col}"')
                else:
                    # Пытаемся конвертировать в число
                    try:
                        float(val_str.replace(',', '').replace(' ', ''))
                    except (ValueError, TypeError):
                        issues.append(f'Не число в колонке "{col}": {val}')

        if issues:
            row_data = row.to_dict()
            row_data['_issues'] = '; '.join(issues)
            problematic.append(row_data)

    if not problematic:
        return pd.DataFrame()

    return pd.DataFrame(problematic)


def create_validation_checks(df: pd.DataFrame) -> pd.DataFrame:
    """
    Создает лист с проверками (арифметические расчеты).

    Проверки:
    1. Стоимость_сумма займа = Стоимость проекта - Запрашиваемая/одобренная сумма займа
    2. План 2026_факт 2026 = Освоение в 2026 (план) - Освоение в 2026 (факт)
    3. Сумма займа_план 2026 = Запрашиваемая/одобренная сумма займа - Освоение в 2026 (план)
    4. Остаток = Запрашиваемая/одобренная сумма займа - Освоение 2026(план) - Освоение 2026(факт) - Освоение 2027(план) - Освоение 2028(план)
    """
    if df.empty:
        return pd.DataFrame({'Информация': ['Нет данных для проверок']})

    def safe_numeric(val):
        """Безопасное преобразование в число"""
        if pd.isna(val) or val == '':
            return 0.0
        try:
            return float(str(val).replace(',', '').replace(' ', ''))
        except (ValueError, TypeError):
            return None

    # Колонки для отображения (ключевые идентификаторы)
    key_cols = ['№', 'Наименование проекта / программы', 'БИН', 'Наименование заемщика']

    # Колонки с суммами для отображения
    amount_cols = [
        'Стоимость проекта, млн тенге',
        'Запрашиваемая / одобренная сумма займа, млн тенге',
        'Освоение в 2025 (план)',
        'Освоение в 2025 (факт)',
        'Освоение в 2026 (план)',
        'Освоение в 2026 (факт)',
        'Освоение в 2027 (план)',
        'Освоение в 2028 (план)'
    ]

    checks = []

    for idx, row in df.iterrows():
        # Получаем значения
        cost = safe_numeric(row.get('Стоимость проекта, млн тенге'))
        loan = safe_numeric(row.get('Запрашиваемая / одобренная сумма займа, млн тенге'))
        plan_2026 = safe_numeric(row.get('Освоение в 2026 (план)'))
        fact_2026 = safe_numeric(row.get('Освоение в 2026 (факт)'))
        plan_2027 = safe_numeric(row.get('Освоение в 2027 (план)'))
        plan_2028 = safe_numeric(row.get('Освоение в 2028 (план)'))

        # Вычисляем проверки (если все значения числовые)
        check1 = None
        if cost is not None and loan is not None:
            check1 = round(cost - loan, 2)

        check2 = None
        if plan_2026 is not None and fact_2026 is not None:
            check2 = round(plan_2026 - fact_2026, 2)

        check3 = None
        if loan is not None and plan_2026 is not None:
            check3 = round(loan - plan_2026, 2)

        check4 = None
        if all(v is not None for v in [loan, plan_2026, fact_2026, plan_2027, plan_2028]):
            check4 = round(loan - plan_2026 - fact_2026 - plan_2027 - plan_2028, 2)

        # Формируем строку результата
        row_data = {}

        # Ключевые поля
        for col in key_cols:
            if col in df.columns:
                row_data[col] = row.get(col, '')

        # Компания (переименовываем _company)
        row_data['Компания'] = row.get('_company', '')

        # Все суммы
        for col in amount_cols:
            if col in df.columns:
                row_data[col] = row.get(col, '')

        # Результаты проверок
        row_data['Проверка: Стоимость - Сумма займа'] = check1
        row_data['Проверка: План 2026 - Факт 2026'] = check2
        row_data['Проверка: Сумма займа - План 2026'] = check3
        row_data['Проверка: Остаток (займ - все освоения)'] = check4

        checks.append(row_data)

    return pd.DataFrame(checks)


def add_formulas_to_validation_sheet(output_path: Path):
    """Заменяет значения проверок на формулы Excel (для отображения при наведении)."""
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter

    wb = load_workbook(output_path)
    if 'Проверки' not in wb.sheetnames:
        wb.close()
        return

    ws = wb['Проверки']

    # Находим индексы колонок по заголовкам
    headers = {}
    for col_idx, cell in enumerate(ws[1], start=1):
        if cell.value:
            headers[cell.value] = col_idx

    # Колонки с исходными данными
    cost_col = headers.get('Стоимость проекта, млн тенге')
    loan_col = headers.get('Запрашиваемая / одобренная сумма займа, млн тенге')
    plan_2026_col = headers.get('Освоение в 2026 (план)')
    fact_2026_col = headers.get('Освоение в 2026 (факт)')
    plan_2027_col = headers.get('Освоение в 2027 (план)')
    plan_2028_col = headers.get('Освоение в 2028 (план)')

    # Колонки проверок
    check1_col = headers.get('Проверка: Стоимость - Сумма займа')
    check2_col = headers.get('Проверка: План 2026 - Факт 2026')
    check3_col = headers.get('Проверка: Сумма займа - План 2026')
    check4_col = headers.get('Проверка: Остаток (займ - все освоения)')

    # Заменяем значения на формулы для каждой строки
    for row_idx in range(2, ws.max_row + 1):
        # Проверка 1: Стоимость - Сумма займа
        if check1_col and cost_col and loan_col:
            cost_letter = get_column_letter(cost_col)
            loan_letter = get_column_letter(loan_col)
            check1_letter = get_column_letter(check1_col)
            ws[f'{check1_letter}{row_idx}'] = f'={cost_letter}{row_idx}-{loan_letter}{row_idx}'

        # Проверка 2: План 2026 - Факт 2026
        if check2_col and plan_2026_col and fact_2026_col:
            plan_letter = get_column_letter(plan_2026_col)
            fact_letter = get_column_letter(fact_2026_col)
            check2_letter = get_column_letter(check2_col)
            ws[f'{check2_letter}{row_idx}'] = f'={plan_letter}{row_idx}-{fact_letter}{row_idx}'

        # Проверка 3: Сумма займа - План 2026
        if check3_col and loan_col and plan_2026_col:
            loan_letter = get_column_letter(loan_col)
            plan_letter = get_column_letter(plan_2026_col)
            check3_letter = get_column_letter(check3_col)
            ws[f'{check3_letter}{row_idx}'] = f'={loan_letter}{row_idx}-{plan_letter}{row_idx}'

        # Проверка 4: Остаток = Займ - План 2026 - Факт 2026 - План 2027 - План 2028
        if check4_col and loan_col and plan_2026_col and fact_2026_col and plan_2027_col and plan_2028_col:
            loan_letter = get_column_letter(loan_col)
            plan_2026_letter = get_column_letter(plan_2026_col)
            fact_2026_letter = get_column_letter(fact_2026_col)
            plan_2027_letter = get_column_letter(plan_2027_col)
            plan_2028_letter = get_column_letter(plan_2028_col)
            check4_letter = get_column_letter(check4_col)
            ws[f'{check4_letter}{row_idx}'] = f'={loan_letter}{row_idx}-{plan_2026_letter}{row_idx}-{fact_2026_letter}{row_idx}-{plan_2027_letter}{row_idx}-{plan_2028_letter}{row_idx}'

    wb.save(output_path)
    wb.close()


def create_detailed_sheet(df: pd.DataFrame) -> pd.DataFrame:
    """Создает детальный лист с указанными колонками."""
    if df.empty:
        return pd.DataFrame({'Информация': ['Нет данных']})

    # Определяем маппинг колонок (целевое название -> возможные исходные названия)
    column_mapping = {
        'ДО': ['ДО', '_company'],
        '№': ['№'],
        'Заемщик': ['Наименование заемщика', 'Заемщик', 'Заявитель', 'Контрагент', 'Наименование Заявителя'],
        'БИН': ['БИН'],
        'Наименование проекта / программы': ['Наименование проекта / программы', 'Наименование проекта'],
        'Области': ['Области', 'Область', 'Регион'],
        'Валюта займа': ['Валюта займа', 'Валюта', 'Валюта кредита'],
        'Стоимость проекта, млн тенге': ['Стоимость проекта, млн тенге', 'Стоимость проекта'],
        'Запрашиваемая / одобренная сумма займа, млн тенге': ['Запрашиваемая / одобренная сумма займа, млн тенге', 'Сумма займа', 'Запрашиваемая сумма'],
        'Освоение в 2025 (план)': ['Освоение в 2025 (план)'],
        'Освоение в 2025 (факт)': ['Освоение в 2025 (факт)'],
        'Освоение в 2026 (план)': ['Освоение в 2026 (план)'],
        'Освоение в 2026 (факт)': ['Освоение в 2026 (факт)'],
        'Освоение в 2027 (план)': ['Освоение в 2027 (план)'],
        'Освоение в 2028 (план)': ['Освоение в 2028 (план)'],
        'Ожидаемая дата подписания СОКЛ / иных документов подтверждеющих фин-е': ['Ожидаемая дата подписания СОКЛ / иных документов подтверждеющих фин-е', 'Ожидаемая дата подписания СОКЛ', 'Дата подписания СОКЛ', 'Дата СОКЛ'],
        'Статус вероятности одобрения Статус по проекту (полный)': ['Статус вероятности одобрения', 'Статус по проекту (полный)', 'Статус проекта'],
        'Статус по проекту (по шаблону)': ['Статус по проекту (по шаблону)', 'Статус шаблон'],
        'Отрасль (по шаблону)': ['Отрасль (по шаблону)', 'Отрасль'],
        'Тип проекта': ['Тип проекта', 'Тип'],
        'Является ли заявитель СЕМ (субъектом естеств. монополии) Да / Нет': ['Является ли заявитель СЕМ (субъектом естеств. монополии) Да / Нет', 'Является ли заявитель СЕМ', 'СЕМ', 'Субъект естественной монополии'],
        'Стадия проекта': ['Статус по проекту (по шаблону)', 'Стадия проекта', 'Стадия'],
        'Дата отчета': ['Дата отчета', '_date'],
        'Освоение в 2028 (план)': ['Освоение в 2028 (план)', 'Освоение в 2028', 'Освоение 2028']
    }

    # Создаем результирующий DataFrame
    result = pd.DataFrame()

    for target_col, possible_sources in column_mapping.items():
        # Ищем первую существующую колонку из возможных
        found_col = None
        for src_col in possible_sources:
            if src_col in df.columns:
                found_col = src_col
                break

        if found_col:
            result[target_col] = df[found_col]
        else:
            result[target_col] = ''  # Пустая колонка если не найдена

    # Создаем корректную нумерацию (1, 2, 3, ...)
    result['№'] = range(1, len(result) + 1)

    return result


def create_output(aggregated: pd.DataFrame, changes: pd.DataFrame, problematic: pd.DataFrame, output_path: Path):
    """Создает итоговый Excel-файл с пятью листами."""

    # Подготавливаем лист 1: Агрегированные данные (убираем служебные колонки)
    agg_export = aggregated.copy()
    service_cols = [c for c in agg_export.columns if c.startswith('_')]
    agg_export = agg_export.drop(columns=service_cols)

    # Подготавливаем лист 2: Дубликаты проектов
    changes_export = changes if not changes.empty else pd.DataFrame({
        'Информация': ['Дубликатов не обнаружено']
    })

    # Подготавливаем лист 3: Проблемные строки
    if not problematic.empty:
        # Убираем служебные колонки из проблемных строк
        prob_export = problematic.copy()
        prob_service_cols = [c for c in prob_export.columns if c.startswith('_') and c != '_issues']
        prob_export = prob_export.drop(columns=prob_service_cols)
    else:
        prob_export = pd.DataFrame({'Информация': ['Проблемных строк не обнаружено']})

    # Подготавливаем лист 4: Проверки
    validation_export = create_validation_checks(aggregated)

    # Подготавливаем лист 5: Детальный лист
    detailed_export = create_detailed_sheet(aggregated)

    # Записываем в Excel с новыми названиями листов
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        agg_export.to_excel(writer, sheet_name='Проекты', index=False)
        changes_export.to_excel(writer, sheet_name='Дубликаты по компаниям', index=False)
        prob_export.to_excel(writer, sheet_name='Проблемные строки', index=False)
        validation_export.to_excel(writer, sheet_name='Проверки', index=False)
        detailed_export.to_excel(writer, sheet_name='Для дэшборда ПМ', index=False)

    # Заменяем значения проверок на формулы Excel (чтобы при наведении показывалась формула)
    add_formulas_to_validation_sheet(output_path)

    print(f"\nИтоговый файл создан: {output_path}")
    print(f"  - Всего проектов: {len(aggregated)}")
    print(f"  - Уникальных проектов: {aggregated['_project_key'].nunique()}")
    print(f"  - Дубликатов по компаниям: {len(changes)}")
    print(f"  - Проблемных строк: {len(problematic) if not problematic.empty else 0}")


def main():
    # Директория с файлами
    base_dir = Path('/Users/abdr/Dev/work/n8ndocker/PMProjectlist')

    # Находим все файлы
    files = find_project_files(base_dir)
    print(f"Найдено файлов: {len(files)}")
    for f in files:
        print(f"  - {f.company} ({f.date}): {f.path.name}")

    if not files:
        print("Файлы не найдены!")
        return

    # Агрегируем данные
    aggregated, changes, problematic = aggregate_projects(files)

    # Создаем итоговый файл
    timestamp = datetime.now().strftime('%Y.%m.%d_%H.%M')
    output_path = base_dir / f'Aggregated_Projects_{timestamp}.xlsx'
    create_output(aggregated, changes, problematic, output_path)


if __name__ == '__main__':
    main()
