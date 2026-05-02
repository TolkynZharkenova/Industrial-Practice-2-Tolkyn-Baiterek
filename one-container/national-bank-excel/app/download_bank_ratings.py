from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import csv
import re
import time
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from pathlib import Path

DATA_DIR = Path("/data")

# рабочие папки для сохранения файлов
RATINGS_DIR = DATA_DIR / "ratings"
NBRK_DIR = DATA_DIR / "nbrk"
OUTPUT_DIR = DATA_DIR / "output"

for d in [RATINGS_DIR, NBRK_DIR, OUTPUT_DIR]:
    d.mkdir(parents=True, exist_ok=True)

# страница с рейтингами банков
url = "https://kdif.kz/ru/banks-rating"

# настройки Chrome для запуска в контейнере / без интерфейса
options = Options()
options.add_argument("--headless")
options.add_argument("--no-sandbox")
options.add_argument("--disable-dev-shm-usage")

# запускаем webdriver
driver = webdriver.Chrome(
    service=Service("/usr/bin/chromedriver"),
    options=options
)
driver.get(url)

# явное ожидание элементов на странице
wait = WebDriverWait(driver, 15)

# словарь для приведения названий банков к единому виду
bank_reference = {
    "ситибанк": 'АО "Ситибанк Казахстан"',
    "adcb": 'АО "Исламский Банк "ADCB"',
    "народный": 'АО "Народный Банк Казахстана"',
    "bereke": 'АО "Bereke Bank"',
    "kaspi": 'АО "KASPI BANK"',
    "fortebank": 'АО "ForteBank"',
    "евразий": 'АО "Евразийский Банк"',
    "bank rbk": 'АО "Банк "Bank RBK"',
    "центркредит": 'АО "Банк ЦентрКредит"',
    "home credit": 'АО "Home Credit Bank"',
    "alatau": 'АО "Alatau City Bank"',
    "altyn": 'АО "Altyn Bank"',
    "нурбанк": 'АО "Нурбанк"',
    "фридом": 'АО "Фридом Банк Казахстан"',
    "kmf": 'АО "KMF Банк"',
    "кзи": 'АО "ДБ "КЗИ БАНК"',
    "промышленный банк китая": 'АО "ТПБ Китая"',
    "банк китая": 'АО "ТПБ Китая"'
}

def clean_text(text):
    # очищает текст: заменяет кавычки и убирает лишние пробелы
    text = text.replace("«", '"').replace("»", '"')
    text = re.sub(r'\s+', ' ', text)
    return text.strip()

def normalize_bank(name):
    # приводит название банка к каноническому виду
    name = clean_text(name)
    name_lower = name.lower()

    for key, value in bank_reference.items():
        if key in name_lower:
            return value

    return name


def parse_table():
    # парсит текущую отображаемую таблицу рейтингов на странице
    rows = wait.until(
        EC.presence_of_all_elements_located((By.CSS_SELECTOR, "table tbody tr"))
    )

    result = {}

    for row in rows:
        cols = row.find_elements(By.TAG_NAME, "td")

        if len(cols) >= 2:
            bank = cols[0].text.strip()
            rating = cols[1].text.strip()

            if bank and rating:
                bank = normalize_bank(bank)
                result[bank] = rating

    return result


# открываем вкладку S&P и собираем данные
sp_button = wait.until(EC.element_to_be_clickable((By.ID, "SP")))
sp_button.click()
time.sleep(1)

sp_data = parse_table()

# открываем вкладку Fitch и собираем данные
fitch_button = wait.until(EC.element_to_be_clickable((By.ID, "Fitch")))
fitch_button.click()
time.sleep(1)

fitch_data = parse_table()

# закрываем браузер после завершения парсинга
driver.quit()

final_data = {}

# объединяем банки из обеих таблиц
all_banks = set(sp_data.keys()) | set(fitch_data.keys())

for bank in all_banks:
    sp_rating = sp_data.get(bank)
    fitch_rating = fitch_data.get(bank)

    # приоритет отдаем рейтингу S&P, если он есть
    if sp_rating:
        final_data[bank] = sp_rating
    elif fitch_rating:
        final_data[bank] = fitch_rating

# путь к итоговому CSV-файлу
output_file = RATINGS_DIR / "bank_ratings.csv"

# сохраняем результат в CSV
with open(output_file, "w", newline="", encoding="utf-8-sig") as f:
    writer = csv.writer(
        f,
        delimiter=",",
        quotechar='"',
        quoting=csv.QUOTE_MINIMAL,
        escapechar="\\"
    )

    writer.writerow(["bank", "rating"])

    for bank, rating in final_data.items():
        writer.writerow([bank, rating])

print("CSV файл сохранен: bank_ratings.csv")