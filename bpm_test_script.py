from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from urllib.parse import urlparse, parse_qs
import time

options = webdriver.ChromeOptions()
options.add_argument("--no-sandbox")
options.add_argument("--disable-dev-shm-usage")

driver = webdriver.Chrome(
    service=Service(ChromeDriverManager().install()),
    options=options
)

wait = WebDriverWait(driver, 60)

USERNAME = "a.asan"
PASSWORD = "5756Z2gDRmgA"

def js_click(xpath):
    el = wait.until(EC.presence_of_element_located((By.XPATH, xpath)))
    driver.execute_script("arguments[0].click();", el)


def wait_save_done():
    try:
        btn = driver.find_element(By.NAME, "save")
    except:
        btn = driver.find_element(By.NAME, "save_close")
    wait.until(EC.staleness_of(btn))


def bpm_set_select(field, value):
    driver.execute_script(f"""
        var sel = document.querySelector("select[name='{field}']");
        if (!sel) throw "Field {field} not found";
        sel.value = "{value}";
        sel.dispatchEvent(new Event('change', {{ bubbles: true }}));
    """)


def bpm_set_language(value):
    driver.execute_script(f"""
        var sel = document.querySelector("select[name='of_402']");
        if (!sel) throw "Language field not found";

        sel.value = "{value}";

        if (typeof window.fpFieldChanged === 'function') {{
            fpFieldChanged(sel);
        }}

        sel.dispatchEvent(new Event('change', {{ bubbles: true }}));
        sel.dispatchEvent(new Event('blur', {{ bubbles: true }}));
    """)


def enter_edit_mode():
    """Click exact BPM Edit button"""
    try:
        edit_btn = wait.until(EC.presence_of_element_located((
            By.CSS_SELECTOR,
            "a.edit.button[title='Редактировать']"
        )))
        driver.execute_script("arguments[0].click();", edit_btn)
        print("Clicked EDIT")
    except:
        pass

    wait.until(
        EC.any_of(
            EC.presence_of_element_located((By.NAME, "save")),
            EC.presence_of_element_located((By.NAME, "save_close"))
        )
    )
    print("EDIT MODE ENABLED")

# LOGIN

driver.get("https://bpm-test.baiterek.gov.kz/")

wait.until(EC.presence_of_element_located((By.ID, "focus"))).send_keys(USERNAME)
driver.find_element(By.ID, "pwd").send_keys(PASSWORD)
driver.find_element(By.NAME, "submit").click()

# NAVIGATION

js_click("//a[@title='Портфель']")
js_click("//a[text()='Документооборот']")
js_click("//a[text()='Исходящий документ']")
js_click("//a[contains(@class,'add')]")

# PHASE 1 — CREATE

bpm_set_select("of_805", "571")

bpm_set_select("of_401", "449")

bpm_set_select("of_412", "239458")
bpm_set_select("of_404", "423")
bpm_set_select("of_780", "929")
bpm_set_select("of_61782", "ДО")
bpm_set_select("of_66235", "467")

# SAVE #1

driver.execute_script("""
    document.querySelector("[name='save'], [name='save_close']").click();
""")
wait_save_done()
print("PHASE 1 SAVED")

# GET OBJECT ID

wait.until(lambda d: "id=" in d.current_url)
query = parse_qs(urlparse(driver.current_url).query)
object_id = query.get("id", [None])[0]
print("REAL Object ID:", object_id)

# REOPEN SAME PAGE

driver.get(f"https://bpm-test.baiterek.gov.kz/?s=obj_c&id={object_id}&gid=21&reset_page=1")
wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))

enter_edit_mode()

# PHASE 2 — LANGUAGE SELECTION

bpm_set_language("428")

assert driver.execute_script(
    "return document.querySelector(\"select[name='of_402']\").value;"
) == "428", "Language not applied"

time.sleep(0.5)

# SAVE #2

driver.execute_script("""
    document.querySelector("[name='save'], [name='save_close']").click();
""")
wait_save_done()

print("LANGUAGE SAVED SUCCESSFULLY")
driver.quit()