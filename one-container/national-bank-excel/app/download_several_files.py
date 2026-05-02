from __future__ import annotations

import os
import re
import ssl
import sys
import time
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Iterable
from urllib.parse import urljoin, urlparse

import requests
from requests.adapters import HTTPAdapter
from bs4 import BeautifulSoup

DATA_DIR = Path("/data")

RATINGS_DIR = DATA_DIR / "ratings"
NBRK_DIR = DATA_DIR / "nbrk"
OUTPUT_DIR = DATA_DIR / "output"

# создаем папки если нет
for d in [RATINGS_DIR, NBRK_DIR, OUTPUT_DIR]:
    d.mkdir(parents=True, exist_ok=True)


# соответствие года и id рубрики на сайте НБРК
YEAR_RUBRICS = {
    2026: 2381,
    2025: 2283,
    2024: 2186,
    2023: 1956,
    2022: 1955,
    2021: 1954,
    2020: 1953,
    2019: 1952,
    2018: 1951,
    2017: 1949,
    2016: 1950,
    2015: 1948
}

TARGET_DIR = Path("/data/nbrk")
TARGET_DIR.mkdir(parents=True, exist_ok=True)

TARGET_UI_NAME = "Сведения о собственном капитале, обязательствах и активах"
SECOND_TARGET_UI_NAME = "Сведения о выполнении пруденциальных нормативов"

# стандартные заголовки, чтобы сайт отдавал страницу как обычному браузеру
DEFAULT_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/122.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "ru-RU,ru;q=0.9,en;q=0.8",
}

# поддерживаемые типы файлов, которые считаются целевыми вложениями
FILE_EXTENSIONS = (".xlsx", ".xls", ".csv", ".pdf")


@dataclass(frozen=True)
# структура для хранения данных о найденной ссылке
class Link:
    url: str
    text: str
    title: str


def sanitize_filename(name: str) -> str:
    # приводит имя файла к безопасному виду для сохранения в файловой системе
    # Windows filename constraints
    name = unicodedata.normalize("NFKC", name).strip()
    name = re.sub(r"\s+", "_", name)
    name = re.sub(r"[<>:\\/*?\"|]", "_", name)
    name = name.rstrip(". ")
    if not name:
        return "file"
    # Avoid reserved names
    reserved = {
        "CON",
        "PRN",
        "AUX",
        "NUL",
        *(f"COM{i}" for i in range(1, 10)),
        *(f"LPT{i}" for i in range(1, 10)),
    }
    base = name.split(".")[0]
    if base.upper() in reserved:
        name = f"_{name}"
    return name


def _session() -> requests.Session:
    # создает HTTP-сессию с общими заголовками и при необходимости включает ослабленный SSL-режим
    s = requests.Session()
    s.headers.update(DEFAULT_HEADERS)

    legacy_ssl_env = os.environ.get("NBRK_LEGACY_SSL", "").strip().lower() in {"1", "true", "yes"}
    if legacy_ssl_env:
        _enable_legacy_ssl_on_session(s)

    return s


def _is_ssl_key_too_weak_error(exc: BaseException) -> bool:
    # проверяет, связана ли ошибка SSL со слишком слабым сертификатом сервера
    msg = str(exc).lower()
    return "key too weak" in msg or "ee certificate key too weak" in msg


def _enable_legacy_ssl_on_session(session: requests.Session) -> None:
    # включает более мягкие SSL-настройки для сайтов со старыми сертификатами
    if getattr(session, "_nbrk_legacy_ssl", False):
        return

        # кастомный адаптер requests, чтобы передать свой SSL-контекст в urllib3
    class _SSLContextAdapter(HTTPAdapter):
        def __init__(self, ssl_context: ssl.SSLContext, **kwargs: Any):
            self._ssl_context = ssl_context
            super().__init__(**kwargs)

        def init_poolmanager(self, connections: int, maxsize: int, block: bool = False, **pool_kwargs: Any) -> None:
            import urllib3

            self.poolmanager = urllib3.poolmanager.PoolManager(
                num_pools=connections,
                maxsize=maxsize,
                block=block,
                ssl_context=self._ssl_context,
                **pool_kwargs,
            )

        def proxy_manager_for(self, proxy: str, **proxy_kwargs: Any):
            import urllib3

            proxy_kwargs["ssl_context"] = self._ssl_context
            return super().proxy_manager_for(proxy, **proxy_kwargs)

    ctx = ssl.create_default_context()
    try:
        ctx.set_ciphers("DEFAULT:@SECLEVEL=1")
    except ssl.SSLError:
        pass

    adapter = _SSLContextAdapter(ctx)
    session.mount("https://", adapter)
    session._nbrk_legacy_ssl = True  # type: ignore[attr-defined]


def fetch_page(url: str, *, session: requests.Session | None = None, timeout_s: float = 30.0) -> str:
    """Fetch HTML with retries on network errors and 5xx."""
    sess = session or _session()

    last_exc: Exception | None = None
    for attempt in range(1, 4):
        try:
            resp = sess.get(url, timeout=timeout_s, allow_redirects=True)
            if 500 <= resp.status_code <= 599:
                raise requests.HTTPError(f"Server error: {resp.status_code}")
            resp.raise_for_status()
            resp.encoding = resp.encoding or "utf-8"
            return resp.text
        except (requests.RequestException, requests.HTTPError) as exc:
            if isinstance(exc, requests.exceptions.SSLError) and _is_ssl_key_too_weak_error(exc):
                if not getattr(sess, "_nbrk_legacy_ssl", False):
                    print("[fetch_page] SSL key too weak: enabling legacy SSL (SECLEVEL=1) and retrying")
                    _enable_legacy_ssl_on_session(sess)
            last_exc = exc
            backoff = 2 ** (attempt - 1)
            print(f"[fetch_page] attempt={attempt}/3 failed for {url}: {exc}. backoff={backoff}s")
            time.sleep(backoff)

    raise RuntimeError(f"Failed to fetch {url} after 3 attempts") from last_exc


def extract_links(html: str, base_url: str) -> list[dict[str, str]]:
    # собирает все ссылки со страницы и сразу превращает относительные пути в абсолютные
    soup = BeautifulSoup(html, "html.parser")
    links: list[dict[str, str]] = []

    for a in soup.find_all("a"):
        href = (a.get("href") or "").strip()
        if not href:
            continue
        full_url = urljoin(base_url, href)
        text = " ".join(a.get_text(" ", strip=True).split())
        title = " ".join((a.get("title") or a.get("aria-label") or "").split())
        links.append({"url": full_url, "text": text, "title": title})

    return links


def _normalize(s: str) -> str:
    # нормализует текст для более надежного сравнения строк
    return re.sub(r"\s+", " ", (s or "").strip()).lower()


def _looks_like_file_url(url: str) -> bool:
    # проверяет, похож ли URL на прямую ссылку на файл
    path = urlparse(url).path.lower()
    return any(path.endswith(ext) for ext in FILE_EXTENSIONS)


def _get_needles(target_ui_name: str) -> list[str]:
    # подготавливает набор фраз, по которым будем искать нужный документ на странице
    target_norm = _normalize(target_ui_name)

    if "собственном капитале" in target_norm:
        return [
            "сведения о собственном капитале",
            "обязательствах и активах",
        ]

    if "пруденциальных нормативов" in target_norm:
        return [
            "сведения о выполнении пруденциальных нормативов",
            "выполнении пруденциальных нормативов",
            "пруденциальных нормативов",
        ]

    return [target_norm]


def find_target_link(links: list[dict[str, str]], target_ui_name: str) -> dict[str, str] | None:
    # выбирает наиболее подходящую ссылку по системе баллов
    """Return best matching link by applying multiple strategies."""

    if not links:
        return None

    target_norm = _normalize(target_ui_name)
    needles = _get_needles(target_ui_name)

    candidates: list[tuple[int, dict[str, str], str]] = []  # (score, link, reason)

    for link in links:
        url = link.get("url", "")
        text = link.get("text", "")
        title = link.get("title", "")

        if not url:
            continue

        text_n = _normalize(text)
        title_n = _normalize(title)
        url_n = url.lower()

        # для каждой ссылки считаем рейтинг релевантности
        score = 0
        reasons: list[str] = []

        # Strategy A: exact/nearby UI name in anchor text/title
        if target_norm and (target_norm in text_n or target_norm in title_n):
            score += 100
            reasons.append("ui_name_match")

        # Strategy B: partial matches
        if any(n in text_n for n in needles) or any(n in title_n for n in needles):
            score += 70
            reasons.append("partial_text_match")

        # Strategy C: extension
        if _looks_like_file_url(url):
            score += 40
            reasons.append("file_extension")

        # Strategy D: download-ish URL
        if any(x in url_n for x in ("download", "/file/", "/uploads/")):
            score += 20
            reasons.append("downloadish_url")

        # De-prioritize obvious navigational/empty anchors
        if urlparse(url).fragment and not _looks_like_file_url(url):
            score -= 20
            reasons.append("fragment_penalty")

        if score > 0:
            candidates.append((score, link, ",".join(reasons)))

    if not candidates:
        print(f"[find_target_link] candidates for '{target_ui_name}': none")
        return None

    candidates.sort(key=lambda x: x[0], reverse=True)

    print(f"[find_target_link] candidates for '{target_ui_name}':")
    for score, link, reason in candidates[:15]:
        print(f"  - score={score:>3} reason={reason} url={link.get('url')} text={link.get('text')!r}")

    best = candidates[0][1]
    print(f"[find_target_link] selected for '{target_ui_name}': {best.get('url')}")
    return best


def iter_article_pages_from_rubric(rubric_url: str, *, session: requests.Session | None = None, limit: int = 20) -> list[str]:
    # собирает страницы новостей/статей внутри нужной рубрики, где может лежать целевой файл
    html = fetch_page(rubric_url, session=session)
    print(f"[iter_article_pages_from_rubric] opened rubric page: {rubric_url}")

    links = extract_links(html, rubric_url)

    # Heuristics: keep links that look like news/article pages inside nationalbank.kz
    rubric_path_prefix = urlparse(rubric_url).path.rsplit("/", 1)[0]

    # seen нужен, чтобы не обходить одну и ту же страницу несколько раз
    seen: set[str] = set()
    pages: list[str] = []
    for l in links:
        u = l["url"]
        pu = urlparse(u)
        if pu.scheme not in ("http", "https"):
            continue
        if not pu.netloc.endswith("nationalbank.kz"):
            continue

        path = pu.path.rstrip("/")

        # Skip direct file links
        if _looks_like_file_url(u):
            continue

        # Prefer news pages. Keep also pages under the same rubric branch.
        if ("/news/" in path) or (path.startswith(rubric_path_prefix) and path != urlparse(rubric_url).path.rstrip("/")):
            key = pu._replace(fragment="").geturl()
            if key not in seen:
                seen.add(key)
                pages.append(key)

        if len(pages) >= limit:
            break

    print("[iter_article_pages_from_rubric] candidate article pages:")
    for p in pages:
        print(f"  - {p}")

    return pages


def _extract_publication_date(html: str) -> date | None:
    # пытается вытащить дату публикации страницы из мета-тегов, time или текста
    soup = BeautifulSoup(html, "html.parser")

    # meta tags commonly used
    for meta_name in ("article:published_time", "pubdate", "publish-date"):
        tag = soup.find("meta", attrs={"property": meta_name}) or soup.find("meta", attrs={"name": meta_name})
        if tag and tag.get("content"):
            dt = _parse_date(tag["content"])
            if dt:
                return dt

    # <time datetime="...">
    t = soup.find("time")
    if t:
        dt_attr = t.get("datetime")
        if dt_attr:
            dt = _parse_date(dt_attr)
            if dt:
                return dt
        # Sometimes time text contains date
        dt = _parse_date(t.get_text(" ", strip=True))
        if dt:
            return dt

    # Fallback: first date-like string in page
    text = soup.get_text(" ", strip=True)
    m = re.search(r"\b(\d{2})\.(\d{2})\.(\d{4})\b", text)
    if m:
        try:
            return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            pass

    return None


def _parse_date(value: str) -> date | None:
    # поддерживает несколько популярных форматов даты и приводит их к date
    value = (value or "").strip()
    if not value:
        return None

    # ISO-ish
    for fmt in (
        "%Y-%m-%d",
        "%Y-%m-%dT%H:%M:%S%z",
        "%Y-%m-%dT%H:%M:%S.%f%z",
        "%Y-%m-%dT%H:%M:%S",
        "%Y-%m-%dT%H:%M:%S.%f",
    ):
        try:
            return datetime.strptime(value, fmt).date()
        except ValueError:
            continue

    # dd.mm.yyyy
    m = re.match(r"^(\d{2})\.(\d{2})\.(\d{4})$", value)
    if m:
        try:
            return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None

    return None


def _guess_extension_from_response(resp: requests.Response, fallback_url: str) -> str:
    # определяет расширение файла по заголовкам ответа, URL или content-type
    # Content-Disposition
    cd = resp.headers.get("content-disposition") or resp.headers.get("Content-Disposition")
    if cd:
        m = re.search(r"filename\*=UTF-8''([^;]+)", cd)
        if m:
            filename = requests.utils.unquote(m.group(1))
            ext = Path(filename).suffix
            if ext:
                return ext
        m = re.search(r"filename=\"?([^\";]+)\"?", cd)
        if m:
            ext = Path(m.group(1)).suffix
            if ext:
                return ext

    # URL suffix
    ext = Path(urlparse(fallback_url).path).suffix
    if ext:
        return ext

    # Content-Type mapping
    ctype = (resp.headers.get("content-type") or "").lower()
    if "pdf" in ctype:
        return ".pdf"
    if "spreadsheetml" in ctype:
        return ".xlsx"
    if "ms-excel" in ctype:
        return ".xls"
    if "csv" in ctype:
        return ".csv"

    return ".bin"


def download_file(url: str, dest_path: Path, *, session: requests.Session | None = None, timeout_s: float = 60.0) -> Path:
    # скачивает файл с повторами попыток и защитой от сохранения HTML вместо документа
    sess = session or _session()

    last_exc: Exception | None = None
    for attempt in range(1, 4):
        try:
            with sess.get(url, stream=True, timeout=timeout_s, allow_redirects=True) as resp:
                if 500 <= resp.status_code <= 599:
                    raise requests.HTTPError(f"Server error: {resp.status_code}")

                if resp.status_code != 200:
                    raise requests.HTTPError(f"Unexpected status code: {resp.status_code}")

                ctype = (resp.headers.get("content-type") or "").lower()
                if "text/html" in ctype:
                    raise RuntimeError(f"Refusing to save HTML (content-type={ctype})")

                dest_path.parent.mkdir(parents=True, exist_ok=True)

                # сначала пишем во временный файл, чтобы не оставить битый результат при обрыве
                tmp_path = dest_path.with_suffix(dest_path.suffix + ".part")
                written = 0
                with open(tmp_path, "wb") as f:
                    for chunk in resp.iter_content(chunk_size=1024 * 256):
                        if not chunk:
                            continue
                        f.write(chunk)
                        written += len(chunk)

                if written <= 1024:
                    try:
                        tmp_path.unlink(missing_ok=True)
                    except TypeError:
                        if tmp_path.exists():
                            tmp_path.unlink()
                    raise RuntimeError(f"Downloaded file too small: {written} bytes")

                os.replace(tmp_path, dest_path)
                return dest_path

        except (requests.RequestException, requests.HTTPError, RuntimeError) as exc:
            if isinstance(exc, requests.exceptions.SSLError) and _is_ssl_key_too_weak_error(exc):
                if not getattr(sess, "_nbrk_legacy_ssl", False):
                    print("[download_file] SSL key too weak: enabling legacy SSL (SECLEVEL=1) and retrying")
                    _enable_legacy_ssl_on_session(sess)
            last_exc = exc
            backoff = 2 ** (attempt - 1)
            print(f"[download_file] attempt={attempt}/3 failed for {url}: {exc}. backoff={backoff}s")
            time.sleep(backoff)

    raise RuntimeError(f"Failed to download {url} after 3 attempts") from last_exc


def _extract_links_via_playwright(url: str, *, timeout_ms: int = 45000) -> tuple[str, list[dict[str, str]]]:
    # запасной способ: открывает страницу через браузер и достает ссылки после рендеринга JS
    try:
        from playwright.sync_api import sync_playwright  # type: ignore
    except Exception as exc:  # pragma: no cover
        raise RuntimeError(
            "Playwright is not installed. Install it with: pip install playwright && playwright install"
        ) from exc

    with sync_playwright() as p:
        # Prefer system browsers to avoid `playwright install` in environments with SSL inspection/proxy.
        # If channel launch fails, fall back to the default bundled chromium (if installed).
        # сначала пробуем системные браузеры, чтобы не зависеть от playwright install
        browser = None
        last_exc: Exception | None = None
        for channel in ("msedge", "chrome"):
            try:
                browser = p.chromium.launch(channel=channel, headless=True)
                break
            except Exception as exc:
                last_exc = exc

        if browser is None:
            try:
                browser = p.chromium.launch(headless=True)
            except Exception as exc:
                raise RuntimeError(
                    "Playwright browser launch failed. If you cannot run `playwright install` due to SSL/proxy, "
                    "ensure Microsoft Edge or Google Chrome is installed, or configure proxy/certificates and rerun."
                ) from (last_exc or exc)
        page = browser.new_page(extra_http_headers={
            "Accept-Language": DEFAULT_HEADERS["Accept-Language"],
            "User-Agent": DEFAULT_HEADERS["User-Agent"],
        })
        try:
            page.goto(url, wait_until="networkidle", timeout=timeout_ms)
            html = page.content()
            links = extract_links(html, url)
            return html, links
        finally:
            browser.close()


def _build_output_filename(pub_date: date, ext: str, target_ui_name: str, year: int) -> str:
    # формирует понятное имя итогового файла на основе года, типа отчета и даты публикации
    d = pub_date.isoformat()

    if _normalize(target_ui_name) == _normalize(TARGET_UI_NAME):
        base = f"NBRK_{year}_Сведения_о_капитале_обязательствах_и_активах_{d}{ext}"
    elif _normalize(target_ui_name) == _normalize(SECOND_TARGET_UI_NAME):
        base = f"NBRK_{year}_Сведения_о_выполнении_пруденциальных_нормативов_{d}{ext}"
    else:
        base = f"NBRK_{year}_{sanitize_filename(target_ui_name)}_{d}{ext}"

    return sanitize_filename(base)


def _try_find_and_download_on_page(page_url: str, target_ui_name: str, year: int, *, session: requests.Session) -> Path | None:
    # открывает одну страницу, ищет на ней целевую ссылку и при успехе скачивает файл
    print(f"[main] opening page: {page_url}")
    html = fetch_page(page_url, session=session)
    links = extract_links(html, page_url)
    print(f"[main] extracted links: {len(links)}")

    best = find_target_link(links, target_ui_name)
    if best is None:
        return None

    # если дата публикации не нашлась, используем текущую дату
    pub_date = _extract_publication_date(html) or date.today()

    # Determine extension later if unknown
    file_url = best["url"]

    # Probe headers quickly to get extension (HEAD sometimes blocked, so use GET without stream?)
    ext = Path(urlparse(file_url).path).suffix
    if not ext:
        try:
            r = session.get(file_url, stream=True, timeout=30, allow_redirects=True)
            r.close()
            ext = _guess_extension_from_response(r, file_url)
        except requests.RequestException:
            ext = ".bin"

    out_name = _build_output_filename(pub_date, ext, target_ui_name, year)
    dest = TARGET_DIR / out_name

    print(f"[main] downloading: {file_url}")
    saved = download_file(file_url, dest, session=session)
    print(f"[main] saved: {saved.resolve()}")
    return saved

def download_target(target_ui_name: str, *, year: int, rubric_url: str, session: requests.Session) -> Path | None:
    # общий сценарий поиска: сначала рубрика, потом статьи, затем fallback через Playwright
    # 1) Try rubric page itself
    try:
        saved = _try_find_and_download_on_page(RUBRIC_URL, target_ui_name, year, rubric_url, session=session)
        if saved:
            print(str(saved.resolve()))
            return saved
    except Exception as exc:
        print(f"[main] rubric page attempt failed for '{target_ui_name}': {exc}")

    # 2) пробуем страницы статей, найденные внутри рубрики
    pages = []
    try:
        pages = iter_article_pages_from_rubric(rubric_url=rubric_url, session=session, limit=20)
    except Exception as exc:
        print(f"[main] failed to enumerate article pages for '{target_ui_name}': {exc}")

    for page_url in pages:
        try:
            saved = _try_find_and_download_on_page(page_url, target_ui_name, year, session=session)
            if saved:
                print(str(saved.resolve()))
                return saved
        except Exception as exc:
            print(f"[main] page failed for '{target_ui_name}': {page_url}: {exc}")

    # 3) если обычный requests/bs4 не помог, пробуем открыть страницы через Playwright
    print(f"[main] target link not found via requests/bs4 for '{target_ui_name}'. Trying Playwright fallback...")

    try:
        print(f"[playwright] opening page: {RUBRIC_URL}")
        html, links = _extract_links_via_playwright(rubric_url)
        print(f"[playwright] extracted links: {len(links)}")
        best = find_target_link(links, target_ui_name)
        if best:
            pub_date = _extract_publication_date(html) or date.today()
            file_url = best["url"]
            ext = Path(urlparse(file_url).path).suffix
            if not ext:
                try:
                    r = session.get(file_url, stream=True, timeout=30, allow_redirects=True)
                    r.close()
                    ext = _guess_extension_from_response(r, file_url)
                except requests.RequestException:
                    ext = ".bin"
            out_name = _build_output_filename(pub_date, ext, target_ui_name, year)
            dest = TARGET_DIR / out_name
            saved = download_file(file_url, dest, session=session)
            print(f"[main] saved: {saved.resolve()}")
            print(str(saved.resolve()))
            return saved
    except Exception as exc:
        print(f"[main] Playwright rubric attempt failed for '{target_ui_name}': {exc}")

    # If we have pages already, try playwright on them; otherwise re-enumerate with playwright
    if not pages:
        try:
            html, links = _extract_links_via_playwright(RUBRIC_URL)
            pages = iter_article_pages_from_rubric(rubric_url=rubric_url, session=session, limit=20)
        except Exception:
            pages = []

    for page_url in pages:
        try:
            print(f"[playwright] opening page: {page_url}")
            html, links = _extract_links_via_playwright(page_url)
            print(f"[playwright] extracted links: {len(links)}")
            best = find_target_link(links, target_ui_name)
            if not best:
                continue
            pub_date = _extract_publication_date(html) or date.today()
            file_url = best["url"]
            ext = Path(urlparse(file_url).path).suffix
            if not ext:
                try:
                    r = session.get(file_url, stream=True, timeout=30, allow_redirects=True)
                    r.close()
                    ext = _guess_extension_from_response(r, file_url)
                except requests.RequestException:
                    ext = ".bin"
            out_name = _build_output_filename(pub_date, ext, target_ui_name, year)
            dest = TARGET_DIR / out_name
            saved = download_file(file_url, dest, session=session)
            print(f"[main] saved: {saved.resolve()}")
            print(str(saved.resolve()))
            return saved
        except Exception as exc:
            print(f"[main] Playwright page failed for '{target_ui_name}': {page_url}: {exc}")

    print(f"[main] ERROR: target file '{target_ui_name}' not found in rubric or last articles.")
    return None


def main() -> int:
    # точка входа: спрашивает годы у пользователя и запускает скачивание двух нужных типов отчетов
    session = _session()

    count = int(input("Сколько годов скачать? (1 или 2): "))

    # список годов, которые нужно обработать за один запуск
    years = []
    for i in range(count):
        y = int(input(f"Введите год #{i+1}: "))
        years.append(y)

    for year in years:

        if year not in YEAR_RUBRICS:
            print(f"Год {year} не найден")
            continue

        # берем id рубрики для выбранного года и собираем URL страницы
        rubric_id = YEAR_RUBRICS[year]

        rubric_url = f"https://nationalbank.kz/ru/news/banks-performance/rubrics/{rubric_id}"

        print(f"\n====== Скачивание данных за {year} ======")

        first_saved = download_target(TARGET_UI_NAME, rubric_url=rubric_url, year = year, session=session)
        second_saved = download_target(SECOND_TARGET_UI_NAME, rubric_url=rubric_url, year = year, session=session)

    return 0

if __name__ == "__main__":
    raise SystemExit(main())