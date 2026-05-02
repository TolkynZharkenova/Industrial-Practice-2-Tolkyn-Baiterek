import re
import shutil
import pandas as pd
from datetime import datetime
from calendar import monthrange
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from pathlib import Path
from download_several_files import YEAR_RUBRICS
from download_several_files import download_target, _session, TARGET_UI_NAME, SECOND_TARGET_UI_NAME
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
import sys
from copy import copy

DATA_DIR = Path("/data")

# папки для входных/промежуточных/итоговых файлов
RATINGS_DIR = DATA_DIR / "ratings"
NBRK_DIR = DATA_DIR / "nbrk"
OUTPUT_DIR = DATA_DIR / "output"

for d in [RATINGS_DIR, NBRK_DIR, OUTPUT_DIR]:
    d.mkdir(parents=True, exist_ok=True)

# Excel-шаблон, на основе которого собирается итоговый файл
template_file = Path("/srv/national-bank-excel/template/Анализ_ 01.02.26.xlsx")

# ожидаем аргументы запуска: год, интервал, месяц
if len(sys.argv) < 4:
    raise ValueError("Usage: python create_excel.py <year> <interval> <month>")

year = int(sys.argv[1])
interval = int(sys.argv[2])
month = int(sys.argv[3])


def build_rubric_url(year: int) -> str:
    # формирует ссылку на нужную рубрику НБРК по году
    rubric_id = YEAR_RUBRICS.get(year)
    if rubric_id is None:
        raise ValueError(f"Unknown year: {year}")

    return f"https://nationalbank.kz/ru/news/banks-performance/rubrics/{rubric_id}"


curr_year = year
curr_month = month

# переводим дату в "общее число месяцев", чтобы удобно отнять интервал
total_months = year * 12 + (month - 1)
prev_total = total_months - interval

prev_year = prev_total // 12
prev_month = (prev_total % 12) + 1

# даты для поиска нужных листов в Excel-файлах
curr_date = f"01.{curr_month:02d}.{curr_year}"
prev_date = f"01.{prev_month:02d}.{prev_year}"

print("curr_date:", curr_date)
print("prev_date:", prev_date)

session = _session()

print("Downloading NBRK files...")

# скачиваем текущие файлы по капиталу и prudential-показателям
capital_curr_file = download_target(
    TARGET_UI_NAME,
    year=curr_year,
    rubric_url=build_rubric_url(curr_year),
    session=session
)

prud_curr_file = download_target(
    SECOND_TARGET_UI_NAME,
    year=curr_year,
    rubric_url=build_rubric_url(curr_year),
    session=session
)

# если предыдущий период попал в другой год — скачиваем файлы и для него
if prev_year != curr_year:
    capital_prev_file = download_target(
        TARGET_UI_NAME,
        year=prev_year,
        rubric_url=build_rubric_url(prev_year),
        session=session
    )

    prud_prev_file = download_target(
        SECOND_TARGET_UI_NAME,
        year=prev_year,
        rubric_url=build_rubric_url(prev_year),
        session=session
    )
else:
    # если год тот же, используем уже скачанные файлы
    capital_prev_file = capital_curr_file
    prud_prev_file = prud_curr_file

ratings_file = RATINGS_DIR / "bank_ratings.csv"
output_file = OUTPUT_DIR / "Анализ_auto.xlsx"


# словарь для приведения разных вариантов названий банков к одному каноническому виду
CANONICAL_BANKS = {
    "народный": 'АО "Народный Банк Казахстана"',
    "kaspi": 'АО "Kaspi Bank"',
    "центркредит": 'АО "Банк ЦентрКредит"',
    "центр кредит": 'АО "Банк ЦентрКредит"',
    "отбасы": 'АО "Отбасы банк"',
    "forte": 'АО "ForteBank"',
    "alatau": 'АО "Alatau City Bank"',
    "евразийский": 'АО "Евразийский банк"',
    "bereke": 'АО "Bereke Bank"',
    "rbk": 'АО "Банк "Bank RBK"',
    "фридом": 'АО "Фридом Банк Казахстан"',
    "freedom": 'АО "Фридом Банк Казахстан"',
    "altyn": 'АО "Altyn Bank"',
    "home credit": 'АО "Home Credit Bank"',
    "ситибанк": 'АО "Ситибанк Казахстан"',
    "shinhan": 'АО "Шинхан Банк Казахстан"',

    # ICBC
    "тпб китая": 'АО "Торгово-промышленный Банк Китая в Алматы"',
    "торгово": 'АО "Торгово-промышленный Банк Китая в Алматы"',
    "промышленный": 'АО "Торгово-промышленный Банк Китая в Алматы"',

    # BANK OF CHINA
    "банк китая": 'АО ДБ "Банк Китая в Казахстане"',

    # NURBANK
    "нурбанк": 'АО "Нурбанк"',

    # KMF
    "kmf": 'АО "KMF Банк"',

    # ZIRAAT / КЗИ
    "кзи": 'АО "ДОЧЕРНИЙ БАНК "КАЗАХСТАН-ЗИРААТ ИНТЕРНЕШНЛ БАНК"',
    "зираат": 'АО "ДОЧЕРНИЙ БАНК "КАЗАХСТАН-ЗИРААТ ИНТЕРНЕШНЛ БАНК"',

    # VTB
    "втб": 'ДО АО "Банк ВТБ" (Казахстан)',

    # ISLAMIC
    "adcb": 'АО "Исламский Банк "ADCB"',
    "заман": 'АО "Исламский банк "Заман-Банк"',

    # BNK
    "биэнкей": 'АО "Коммерческий Банк БиЭнКей"',
}


def extract_date(name):
    # вытаскивает дату формата dd.mm.yyyy из имени листа/строки
    m = re.search(r"\d{2}\.\d{2}\.\d{4}", str(name))
    if m:
        return datetime.strptime(m.group(), "%d.%m.%Y")
    return None


def sheet_date_map(xls):
    # строит словарь: дата -> имя листа
    mapping = {}
    for s in xls.sheet_names:
        dt = extract_date(s)
        if dt:
            mapping[dt.strftime("%d.%m.%Y")] = s
    return mapping


def normalize_bank_name(name):
    # нормализует название банка, чтобы потом корректно матчить рейтинги и строки
    if pd.isna(name):
        return ""

    s = str(name).lower()
    s = re.sub(r'\s+', ' ', s)
    s = s.replace('"', '').replace('«', '').replace('»', '')

    for k, v in CANONICAL_BANKS.items():
        if k in s:
            return v

    return name


def write_df_to_sheet(wb, df, sheet_name):
    # полностью перезаписывает лист данными из DataFrame
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]

    ws = wb.create_sheet(sheet_name)

    start_row = 2
    start_col = 1

    for r, (_, row) in enumerate(df.iterrows()):
        for c, value in enumerate(row):
            # во втором столбце обычно лежит название банка — нормализуем
            if c == 1:
                value = normalize_bank_name(value)

            ws.cell(row=start_row + r, column=start_col + c).value = value


def unmerge_bank_cells(ws, bank_col):
    # снимает merge у ячеек в колонке с названиями банков,
    # чтобы потом можно было безопасно записывать значения
    merged_ranges = list(ws.merged_cells.ranges)

    for merged in merged_ranges:
        if merged.min_col <= bank_col <= merged.max_col:
            try:
                ws.unmerge_cells(range_string=str(merged))
            except KeyError:
                pass


# читаем Excel-файлы через xlrd
capital_prev_xls = pd.ExcelFile(capital_prev_file, engine="xlrd")
capital_curr_xls = pd.ExcelFile(capital_curr_file, engine="xlrd")
prud_prev_xls = pd.ExcelFile(prud_prev_file, engine="xlrd")
prud_curr_xls = pd.ExcelFile(prud_curr_file, engine="xlrd")

# находим, какой лист соответствует нужной дате
capital_prev_map = sheet_date_map(capital_prev_xls)
capital_curr_map = sheet_date_map(capital_curr_xls)
prud_prev_map = sheet_date_map(prud_prev_xls)
prud_curr_map = sheet_date_map(prud_curr_xls)

print("capital_prev_map:", capital_prev_map)
print("capital_curr_map:", capital_curr_map)
print("prud_prev_map:", prud_prev_map)
print("prud_curr_map:", prud_curr_map)

# загружаем именно нужные листы по датам
capital_prev = pd.read_excel(
    capital_prev_file,
    sheet_name=capital_prev_map[prev_date],
    engine="xlrd"
)

capital_curr = pd.read_excel(
    capital_curr_file,
    sheet_name=capital_curr_map[curr_date],
    engine="xlrd"
)

prud_prev = pd.read_excel(
    prud_prev_file,
    sheet_name=prud_prev_map[prev_date],
    engine="xlrd"
)

prud_curr = pd.read_excel(
    prud_curr_file,
    sheet_name=prud_curr_map[curr_date],
    engine="xlrd"
)

# нормализуем названия банков во всех таблицах
capital_prev.iloc[:, 1] = capital_prev.iloc[:, 1].apply(normalize_bank_name)
capital_curr.iloc[:, 1] = capital_curr.iloc[:, 1].apply(normalize_bank_name)
prud_prev.iloc[:, 1] = prud_prev.iloc[:, 1].apply(normalize_bank_name)
prud_curr.iloc[:, 1] = prud_curr.iloc[:, 1].apply(normalize_bank_name)

# собираем список банков из текущей capital-таблицы
banks_raw = (
    capital_curr.iloc[5:, 1]
    .dropna()
    .apply(normalize_bank_name)
)

banks = []

for b in banks_raw:
    s = str(b).lower().strip()

    # пропускаем пустые строки, заголовки, итоги и служебный текст
    if (
        s == "" or
        s == "наименование банка" or
        s.startswith("итого") or
        "информация" in s
    ):
        continue

    # на этой строке начинается блок примечаний, дальше банки не нужны
    if "кредиты включают" in s:
        break

    banks.append(b)

# убираем дубли с сохранением порядка
banks = list(dict.fromkeys(banks))
bank_count = len(banks)

print("Banks detected:", bank_count)


def clear_table_values(ws, start_row, bank_col):
    # очищает старые значения в шаблонной таблице,
    # но не трогает формулы и merged-ячейки
    avg_row = None

    for r in range(start_row, ws.max_row + 1):
        val = ws.cell(row=r, column=bank_col).value
        if val and "среднее" in str(val).lower():
            avg_row = r
            break

    if not avg_row:
        avg_row = ws.max_row

    for r in range(start_row, avg_row):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)

            if isinstance(cell, MergedCell):
                continue

            val = cell.value

            if isinstance(val, str) and val.startswith("="):
                continue

            cell.value = None


print("Предыдущая дата:", prev_date)
print("Текущая дата:", curr_date)

# копируем шаблон в итоговый файл и открываем его для редактирования
shutil.copy(template_file, output_file)
wb = load_workbook(output_file, keep_links=False)

# очищаем основные таблицы от старых данных
for sheet in ["Таблица 1", "Таблица 2"]:
    if sheet not in wb.sheetnames:
        continue

    ws = wb[sheet]

    header = {}
    for cell in ws[3]:
        if cell.value:
            header[str(cell.value).strip()] = cell.column

    bank_col = header.get("Наименование банка")
    clear_table_values(ws, start_row=5, bank_col=bank_col)

# читаем CSV с рейтингами банков
ratings_df = pd.read_csv(ratings_file)
ratings_df["bank"] = ratings_df["bank"].apply(normalize_bank_name)

ratings_map = {
    row["bank"]: row["rating"]
    for _, row in ratings_df.iterrows()
    if str(row["bank"]).strip() != ""
}

# записываем сырые таблицы на отдельные листы
write_df_to_sheet(wb, capital_prev, f"{prev_date}_фп")
write_df_to_sheet(wb, capital_curr, f"{curr_date}_фп")
write_df_to_sheet(wb, prud_prev, f"{prev_date}_пруд")
write_df_to_sheet(wb, prud_curr, f"{curr_date}_пруд")

# удаляем лишние колонки в листах фп
for sheet_name in [f"{prev_date}_фп", f"{curr_date}_фп"]:
    if sheet_name not in wb.sheetnames:
        continue

    ws = wb[sheet_name]
    ws.delete_cols(8, 2)
    ws.delete_cols(10, 2)

date_pattern = re.compile(r"\d{2}\.\d{2}\.\d{4}")
sheet_link_pattern = re.compile(r"'((?:\[[^\]]+\])?[^']+)'!")


def detect_ref_type(ref_text: str):
    # определяет тип ссылки по имени листа: пруд или фп
    s = ref_text.lower()
    if "пруд" in s:
        return "пруд"
    if "фп" in s:
        return "фп"
    return None


def extract_ref_date(ref_text: str):
    # вытаскивает дату из текста ссылки/формулы
    m = re.search(r"\d{2}\.\d{2}\.\d{4}", ref_text)
    if m:
        return m.group()

    m = re.search(r"\[(\d{2}\.\d{2}\.\d{4})[^\]]*\]", ref_text)
    if m:
        return m.group(1)

    return None


def month_diff(a: datetime, b: datetime) -> int:
    # разница в месяцах между двумя датами без учёта дня
    return (a.year - b.year) * 12 + (a.month - b.month)


def add_months(dt: datetime, months: int) -> datetime:
    # сдвигает дату на нужное число месяцев
    total_months = dt.year * 12 + (dt.month - 1) + months
    year = total_months // 12
    month = (total_months % 12) + 1
    day = min(dt.day, monthrange(year, month)[1])
    return dt.replace(year=year, month=month, day=day)


def copy_row_style(ws, source_row, target_row):
    # копирует только стиль строки без значения
    for col in range(1, ws.max_column + 1):
        src = ws.cell(row=source_row, column=col)
        dst = ws.cell(row=target_row, column=col)

        if src.has_style:
            dst.font = copy(src.font)
            dst.border = copy(src.border)
            dst.fill = copy(src.fill)
            dst.number_format = copy(src.number_format)
            dst.protection = copy(src.protection)
            dst.alignment = copy(src.alignment)


def clone_row(ws, source_row, target_row):
    # полностью клонирует строку: и значения, и стили
    for col in range(1, ws.max_column + 1):
        src = ws.cell(row=source_row, column=col)
        dst = ws.cell(row=target_row, column=col)

        dst.value = src.value

        if src.has_style:
            dst.font = copy(src.font)
            dst.border = copy(src.border)
            dst.fill = copy(src.fill)
            dst.number_format = copy(src.number_format)
            dst.protection = copy(src.protection)
            dst.alignment = copy(src.alignment)


white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
gray_fill = PatternFill(start_color="E7E6E6", end_color="E7E6E6", fill_type="solid")


def apply_row_striping(ws, start_row, end_row):
    # красит строки таблицы "зеброй" для читаемости
    for r in range(start_row, end_row + 1):
        fill = gray_fill if (r - start_row) % 2 else white_fill

        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            if cell.row >= start_row:
                cell.fill = fill


# ищем даты, которые уже зашиты в шаблоне
template_dates = set()

for sheet in ["Таблица 1", "Таблица 2"]:
    ws = wb[sheet]

    for row in ws.iter_rows():
        for cell in row:
            if not isinstance(cell.value, str):
                continue

            text = cell.value

            for d in date_pattern.findall(text):
                template_dates.add(d)

            for m in sheet_link_pattern.finditer(text):
                inner_text = m.group(1)
                ref_date = extract_ref_date(inner_text)
                if ref_date:
                    template_dates.add(ref_date)

template_dates = sorted(
    template_dates,
    key=lambda x: datetime.strptime(x, "%d.%m.%Y")
)

# определяем, какая дата в шаблоне считается "предыдущей", а какая "текущей"
if len(template_dates) >= 2:
    template_prev = template_dates[0]
    template_curr = template_dates[-1]
elif len(template_dates) == 1:
    template_prev = template_dates[0]
    template_curr = template_dates[0]
else:
    template_prev = None
    template_curr = None

# маппинг старых шаблонных дат на реальные даты запуска
template_date_map = {}
if template_prev:
    template_date_map[template_prev] = prev_date
if template_curr:
    template_date_map[template_curr] = curr_date

print("Даты шаблона:", template_dates)
print("Маппинг дат шаблона:", template_date_map)

template_prev_dt = (
    datetime.strptime(template_prev, "%d.%m.%Y")
    if template_prev else None
)
template_curr_dt = (
    datetime.strptime(template_curr, "%d.%m.%Y")
    if template_curr else None
)
prev_date_dt = datetime.strptime(prev_date, "%d.%m.%Y")
curr_date_dt = datetime.strptime(curr_date, "%d.%m.%Y")

# оставляем только нужные листы
keep_sheets = {
    "Таблица 1", "Таблица 2",
    f"{prev_date}_фп", f"{curr_date}_фп",
    f"{prev_date}_пруд", f"{curr_date}_пруд"
}

for sheet in list(wb.sheetnames):
    if sheet not in keep_sheets:
        del wb[sheet]

# обновляем текст и формулы в шаблонных листах под реальные даты
for sheet in ["Таблица 1", "Таблица 2"]:
    ws = wb[sheet]

    for row in ws.iter_rows():
        for cell in row:
            if not isinstance(cell.value, str):
                continue

            text = cell.value

            # если это не формула — просто меняем даты в тексте
            if not text.startswith("="):
                for old_date, new_date in template_date_map.items():
                    text = text.replace(old_date, new_date)

                cell.value = text
                continue

            # если это формула — отдельно обновляем ссылки на листы
            formula = text
            refs = list(sheet_link_pattern.finditer(formula))

            for m in refs:
                full_match = m.group(0)
                inner_text = m.group(1)

                ref_type = detect_ref_type(inner_text)
                ref_date_str = extract_ref_date(inner_text)

                if not ref_type or not ref_date_str:
                    continue

                target_date = template_date_map.get(ref_date_str)

                if not target_date:
                    continue

                new_ref = f"'{target_date}_{ref_type}'!"
                formula = formula.replace(full_match, new_ref, 1)

            for old_date, new_date in template_date_map.items():
                formula = formula.replace(old_date, new_date)

            # фиксируем диапазоны в формулах для пруденциальных данных
            formula = re.sub(
                r"(_пруд'!\$[A-Z]\$\d+:\$[A-Z]\$)\d+",
                r"\g<1>31",
                formula
            )

            cell.value = formula


def write_merged(ws, row, col, value):
    # записывает значение даже если ячейка входит в merged-диапазон
    cell = ws.cell(row=row, column=col)

    if not isinstance(cell, MergedCell):
        cell.value = value
        return

    for merged in ws.merged_cells.ranges:
        if cell.coordinate in merged:
            top_row = merged.min_row
            left_col = merged.min_col
            ws.cell(row=top_row, column=left_col).value = value
            return


def normalize_table1_header_dates(ws):
    # в шапке Таблицы 1 даты лежат как datetime, не как строки,
    # поэтому обновляем их отдельно по смещению от шаблонных дат
    if not template_prev_dt or not template_curr_dt:
        return

    for row in ws.iter_rows():
        for cell in row:
            if not isinstance(cell.value, datetime):
                continue

            value = cell.value
            diff_from_prev = month_diff(value, template_prev_dt)
            diff_from_curr = month_diff(value, template_curr_dt)

            if abs(diff_from_prev) <= abs(diff_from_curr):
                cell.value = add_months(prev_date_dt, diff_from_prev)
            else:
                cell.value = add_months(curr_date_dt, diff_from_curr)


# наполняем основные таблицы банками, рейтингами и формулами
for sheet_name in ["Таблица 1", "Таблица 2"]:
    if sheet_name not in wb.sheetnames:
        continue

    ws = wb[sheet_name]

    start_row = 5
    template_last_bank_row = 21
    template_avg_row = 22

    template_bank_count = template_last_bank_row - start_row + 1
    extra_rows = bank_count - template_bank_count

    header = {}
    for cell in ws[3]:
        if cell.value:
            header[str(cell.value).strip()] = cell.column

    bank_col = header.get("Наименование банка")
    rating_col = header.get("Рейтинг")

    unmerge_bank_cells(ws, bank_col)

    # если банков больше, чем было в шаблоне, добавляем строки-клоны
    if extra_rows > 0:
        ws.insert_rows(template_avg_row, extra_rows)

        for i in range(extra_rows):
            clone_row(
                ws,
                template_last_bank_row,
                template_last_bank_row + 1 + i
            )

    # заполняем список банков и рейтинги
    for i, bank in enumerate(banks):
        row = start_row + i
        ws.cell(row=row, column=1).value = i + 1

        write_merged(ws, row, bank_col, normalize_bank_name(bank))

        if rating_col:
            rating = ratings_map.get(normalize_bank_name(bank))
            ws.cell(row=row, column=rating_col).value = rating

    template_row = 8

    # размножаем формулы из шаблонной строки на все банки
    for col in range(4, ws.max_column + 1):
        template_formula = ws.cell(row=template_row, column=col).value

        if not isinstance(template_formula, str):
            continue

        if not template_formula.startswith("="):
            continue

        for r in range(start_row, start_row + bank_count):
            formula = template_formula

            # подставляем актуальный диапазон банков
            formula = re.sub(r"(\$B\$5:\$B\$)\d+", rf"\g<1>{start_row + bank_count - 1}", formula)

            # меняем строку шаблона на строку текущего банка
            formula = re.sub(r'([A-Z]+)8', lambda m: f"{m.group(1)}{r}", formula)

            # корректируем ссылки на строку итога/среднего
            formula = re.sub(
                r"(/)([A-Z]+)\$(\d+)",
                lambda m: f"{m.group(1)}{m.group(2)}${start_row + bank_count}",
                formula
            )

            ws.cell(row=r, column=col).value = formula

    # ищем, где начинаются примечания, чтобы убрать лишние пустые строки
    first_note_row = None

    for r in range(start_row, ws.max_row + 1):
        text = ws.cell(row=r, column=bank_col).value
        if text and "Кредиты включают" in str(text):
            first_note_row = r
            break

    if first_note_row:
        rows_to_delete = first_note_row - (start_row + bank_count)

        if rows_to_delete > 0:
            ws.delete_rows(start_row + bank_count, rows_to_delete)

    avg_row = start_row + bank_count

    # копируем стиль строки среднего/суммы
    copy_row_style(ws, template_avg_row, avg_row)

    ws.cell(row=avg_row, column=1).value = ""

    if sheet_name == "Таблица 2":
        write_merged(ws, avg_row, bank_col, "Сумма")
    else:
        write_merged(ws, avg_row, bank_col, "Среднее")

    apply_row_striping(ws, start_row, avg_row - 1)

    if sheet_name == "Таблица 2":
        ws["D4"] = prev_date
        ws["E4"] = curr_date
        end_col = ws.max_column
    else:
        end_col = 10

    # формируем итоговую строку: либо SUM, либо AVERAGE
    for col in range(4, end_col + 1):
        cell = ws.cell(row=avg_row, column=col)
        col_letter = get_column_letter(col)

        if sheet_name == "Таблица 2":
            formula = cell.value

            if isinstance(formula, str) and formula.startswith("="):
                if any(func in formula.upper() for func in ["SUM", "СУММ", "AVERAGE", "СРЗНАЧ"]):
                    formula = re.sub(
                        rf"{col_letter}\d+:{col_letter}\d+",
                        f"{col_letter}{start_row}:{col_letter}{avg_row-1}",
                        formula
                    )
                else:
                    formula = re.sub(
                        r"([A-Z]+)\d+",
                        lambda m: f"{m.group(1)}{avg_row}",
                        formula
                    )

                cell.value = formula
        else:
            formula = f"=AVERAGE({col_letter}{start_row}:{col_letter}{avg_row-1})"
            cell.value = formula

    # двигаем примечания ниже итоговой строки, если нужно
    notes_start = None

    for r in range(avg_row + 1, ws.max_row + 1):
        text = ws.cell(row=r, column=bank_col).value

        if text and "Кредиты включают" in str(text):
            notes_start = r
            break

    if notes_start:
        offset = (avg_row + 2) - notes_start

        if offset > 0:
            ws.move_range(
                f"A{notes_start}:Z{ws.max_row}",
                rows=offset,
                cols=0
            )

    if sheet_name == "Таблица 1":
        normalize_table1_header_dates(ws)

# сохраняем готовый файл
wb.save(output_file)

print("Готово:", output_file)
print("Использованы даты:", prev_date, "и", curr_date)
