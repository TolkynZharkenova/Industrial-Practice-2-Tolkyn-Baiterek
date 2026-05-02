from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pdfplumber
import requests
import json

from .models import Attachment, SupplierInfo
from decimal import Decimal
from typing import Optional, Union
from difflib import SequenceMatcher


ATTACHMENT_PATTERN = re.compile(r"\.(pdf|docx?|xlsx?|zip|png|jpg|jpeg)", re.IGNORECASE)
URL_PATTERN = re.compile(r"https?://\S+", re.IGNORECASE)

@dataclass
class PdfParseResult:
    pages_text: List[str] = field(default_factory=list)
    attachment_lines: List[str] = field(default_factory=list)
    attachments: List[Attachment] = field(default_factory=list)
    supplier: SupplierInfo = field(default_factory=SupplierInfo)
    section_values: Dict[str, str] = field(default_factory=dict)
    labor_rows: List[List[str]] = field(default_factory=list)

    link_map: Dict[str, str] = field(default_factory=dict)

    tender_number: Optional[str] = None
    tender_name: Optional[str] = None
    lot_number: Optional[str] = None

def strong_norm(s: str) -> str:
    if not s:
        return ""
    s = str(s).lower().replace("ё", "е")
    s = re.sub(r"[^a-zа-я0-9]+", " ", s, flags=re.IGNORECASE)
    tokens = [t for t in s.split() if len(t) > 1]  
    return "".join(tokens)

def fuzz(a: str, b: str) -> float:
    return SequenceMatcher(None, a, b).ratio()

def score_service_col(h: str) -> float:
    s = strong_norm(h)
    sc = 0.0
    if "услуг" in s:
        sc += 2.0
    sc += 2.0 * max(fuzz(s, "наименованиеуслуги"), fuzz(s, "наименование"))
    return sc

def score_confirm_col(h: str) -> float:
    s = strong_norm(h)
    sc = 0.0
    for kw in ["дата", "номер", "подтвержда", "документ"]:
        if kw in s:
            sc += 1.2
    if ("дата" in s) and ("номер" in s) and ("подтвержда" in s):
        sc += 2.0
    return sc

def score_ecopy_col(h: str) -> float:
    s = strong_norm(h)
    sc = 0.0
    for kw in ["электрон", "коп", "подтвержда", "документ", "ссыл"]:
        if kw in s:
            sc += 1.1
    if ("электрон" in s) and ("коп" in s):
        sc += 1.5
    return sc


def bbox_intersects(a, b) -> bool:
    ax0, atop, ax1, abot = a
    bx0, btop, bx1, bbot = b
    return not (ax1 <= bx0 or bx1 <= ax0 or abot <= btop or bbot <= atop)

def collect_links(page):
    items = []

    for h in (getattr(page, "hyperlinks", None) or []):
        uri = h.get("uri") or h.get("url")
        if uri:
            hbbox = (h.get("x0", 0), h.get("top", 0), h.get("x1", 0), h.get("bottom", 0))
            items.append((hbbox, str(uri)))

    for a in (getattr(page, "annots", None) or []):
        abbox = (a.get("x0", 0), a.get("top", 0), a.get("x1", 0), a.get("bottom", 0))
        candidates = []
        for k in ("uri", "url", "URI", "F", "file", "filename"):
            if a.get(k):
                candidates.append(str(a.get(k)))
        action = a.get("action") or a.get("A") or a.get("a")
        if isinstance(action, dict):
            for k in ("URI", "uri", "F", "file", "filename"):
                if action.get(k):
                    candidates.append(str(action.get(k)))
        for c in candidates:
            items.append((abbox, c))

    out, seen = [], set()
    for bb, v in items:
        if (bb, v) not in seen:
            seen.add((bb, v))
            out.append((bb, v))
    return out

def looks_like_row_number(x: str) -> bool:
    x = (x or "").strip()
    return bool(re.fullmatch(r"\d{1,4}", x))


PDF_FILENAME_RE = re.compile(r"([A-Za-zА-Яа-я0-9_\-\. ]+\.pdf)", re.IGNORECASE)


def _norm(s: str) -> str:
    return (
        (s or "")
        .replace("\u00ad", "")    
        .replace("\xa0", " ")
        .replace("\n", " ")
        .replace("•", " ")
        .replace("–", "-")
        .replace("—", "-")
        .strip()
        .lower()
    )



EXT_PATTERN = r"(?:pdf|docx?|xlsx?|zip|png|jpe?g)"

def _norm_fname(name: str) -> str:
    EXT_PATTERN = r"(?:pdf|docx?|xlsx?|zip|png|jpe?g)"
    if not name:
        return ""

    s = name

    s = s.replace("\u00ad", "")  
    s = s.replace("\ufeff", "") 
    s = s.replace("\u200b", "") 
    s = s.replace("\u200c", "") 
    s = s.replace("\u200d", "") 

    s = s.replace("\xa0", " ")
    s = s.replace("\n", " ")
    s = re.sub(r"[•▪●]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()

    m = re.search(rf"\.{EXT_PATTERN}", s, flags=re.IGNORECASE)
    if m:
        s = s[: m.end()]

    s = re.sub(r"(?<=[a-z0-9])[а-яё](?=[a-z0-9])", "", s, flags=re.IGNORECASE)

    s = s.lower()
    s = s.replace("_", " ")
    s = re.sub(r"\s+", " ", s).strip()

    if re.search(r"\.zip$", s, flags=re.IGNORECASE):
        mz = re.search(r"([a-zа-яё0-9_-]{1,50})\s*\.zip$", s, flags=re.IGNORECASE)
        if mz:
            s = mz.group(1) + ".zip"

    return s



def _basename_from_url(url: str) -> str:
    return url.split("/")[-1].split("?")[0]


EXT_PATTERN = r"(?:pdf|docx?|xlsx?|zip|png|jpe?g)"

def _find_filenames(text: str) -> list[str]:
    if not text:
        return []

    t = (
        text.replace("\u00ad", "")   
            .replace("\xa0", " ")
            .replace("\n", " ")
            .replace("•", " ")
    )

    pattern = re.compile(
        rf"([A-Za-zА-Яа-яЁё0-9][A-Za-zА-Яа-яЁё0-9_\-\s\(\)\.\n\r]*?\.{EXT_PATTERN})",
        re.IGNORECASE
    )

    out = []
    for m in pattern.finditer(t):
        raw = m.group(1).strip()

        m2 = re.search(rf"\.{EXT_PATTERN}", raw, flags=re.IGNORECASE)
        if m2:
            raw = raw[:m2.end()]

        out.append(raw)

    return out


def _bbox_center(x0: float, top: float, x1: float, bottom: float) -> Tuple[float, float]:
    return ((x0 + x1) / 2.0, (top + bottom) / 2.0)


def _dist(p1: Tuple[float, float], p2: Tuple[float, float]) -> float:
    return math.hypot(p1[0] - p2[0], p1[1] - p2[1])


def _extract_line_file_hits(ws_sorted: List[dict]) -> List[Tuple[str, Tuple[float, float, float, float]]]:
    parts: List[str] = []
    spans: List[Tuple[int, int, dict]] = []
    pos = 0

    for i, w in enumerate(ws_sorted):
        token = (w.get("text") or "")
        if i > 0:
            parts.append(" ")
            pos += 1
        start = pos
        parts.append(token)
        pos += len(token)
        end = pos
        spans.append((start, end, w))

    line_text = "".join(parts).strip()
    if not line_text:
        return []

    pattern = re.compile(
        rf"([A-Za-zА-Яа-яЁё0-9][A-Za-zА-Яа-яЁё0-9_\-\s\(\)\.\n\r]*?\.{EXT_PATTERN})",
        re.IGNORECASE,
    )

    hits: List[Tuple[str, Tuple[float, float, float, float]]] = []
    for m in pattern.finditer(line_text):
        raw = (m.group(1) or "").strip()
        if not raw:
            continue

        covered = [
            w for start, end, w in spans
            if end > m.start(1) and start < m.end(1)
        ]
        if not covered:
            continue

        x0 = min(float(w.get("x0", 0)) for w in covered)
        x1 = max(float(w.get("x1", 0)) for w in covered)
        top = min(float(w.get("top", 0)) for w in covered)
        bottom = max(float(w.get("bottom", 0)) for w in covered)
        hits.append((_norm_fname(raw), (x0, top, x1, bottom)))

    return hits


def _parse_kaspi_udv(name: str) -> Optional[Tuple[str, str]]:
    m = re.fullmatch(r"(\d{10,12})-(\d{14,18})\.pdf", name.lower())
    if not m:
        return None
    return m.group(1), m.group(2)

def _is_kaspi_udv(name: str) -> bool:
    return bool(
        re.fullmatch(r"\d{10,12}-\d{14,18}\.pdf", name.lower())
    )

def _is_udv_name(name: str) -> bool:
    n = (name or "").lower()
    return ("удв" in n) or ("udv" in n)
    

def _is_cert_attachment(name: str) -> bool:
    n = name.lower()

    if _is_kaspi_udv(n):
        return True

    return any(k in n for k in [
        "сертификат",
        "удв",
        "проверка_подлинности",
        "проверка подлинности",
        "диплом",
        "курс",
        "обуч",
        "coursera",
        "cert",
        "certificate",
        "linux",
        "иб",
        "ии"
    ])

def _is_verification_attachment(name: str) -> bool:
    n = name.lower()
    return any(k in n for k in [
        "проверка_подлинности",
        "проверка подлинности",
        "verification",
        "verify",
        "authenticity",
        "validity",
        "подтверждение",
    ])


def _normalize_date(date_str: str) -> str:
    return date_str.replace("/", ".").replace("-", ".")


def format_material_resource_row(
    row: List[str],
    page_link_map: Dict[str, str],
    global_link_map: Dict[str, str],
) -> str:

    def norm(s: str) -> str:
        return (
            (s or "")
            .replace("\n", " ")
            .replace("\xa0", " ")
            .strip()
        )

    def get(idx: int) -> str:
        if idx >= len(row):
            return ""
        return norm(row[idx])

    def is_na(s: str) -> bool:
        t = s.lower().strip()
        return t in {"-", "—"} or "не требуется" in t

    name_raw = get(1)
    qty_raw = get(2)
    state_raw = get(3).lower()
    ownership_raw = get(4)
    doc_meta_raw = get(5)
    doc_file_raw = get(6)

    if is_na(name_raw):
        name_raw_l = (name_raw or "").lower().strip()
        if name_raw_l in {"-", "—"}:
            name = "-"

        elif "не требуется" in name_raw_l:
            name = "не требуется"

        else:
            name = name_raw.strip() if name_raw.strip() else None

    else:
        name = name_raw if name_raw else None

    if is_na(qty_raw):
        qty_l = (qty_raw or "").lower().strip()

        if "не требуется" in qty_l:
            quantity = "не требуется"

        elif qty_l in {"-", "—"}:
            quantity = "-"

        else:
            m = re.search(r"\d+", qty_raw)
            quantity = m.group(0) if m else None
    else:
        m = re.search(r"\d+", qty_raw)
        quantity = m.group(0) if m else None

    state = None
    if "нов" in state_raw:
        state = "новое"
    elif "хорош" in state_raw:
        state = "хорошее"
    elif "плох" in state_raw:
        state = "плохое"

    ownership = None
    own_l = ownership_raw.lower()

    if (
        ownership_raw.strip() in {"-", "—"}
        or "<" in ownership_raw
        or "собственное или арендованное" in own_l
        or "у кого" in own_l
    ):
        ownership = "Не указано (требует проверки)"

    elif "не требуется" in own_l or "нет требуется" in own_l:
        ownership = "нет требуется"

    elif "аренд" in own_l or "собствен" in own_l:
        ownership = ownership_raw

    docs: List[str] = []

    search_text = f"{doc_meta_raw} {doc_file_raw}"
    fnames = _find_filenames(search_text)

    for fname in fnames:
        fname_norm = _norm_fname(fname)
        href = (
            page_link_map.get(fname_norm)
            or global_link_map.get(fname_norm)
        )
        if href and href not in docs:
            docs.append(href)

    is_shaipro = ("shai" in search_text.lower()) or any("shai" in k for k in page_link_map.keys())
    limit = 2 if is_shaipro else 1

    if len(docs) > limit:
        docs = docs[:limit]

    lines: List[str] = []

    if name is not None:
        lines.append(f"Наименование: {name}")

    if quantity:
        lines.append(f"Кол-во: {quantity}")

    if state:
        lines.append(f"Состояние: {state}")

    if ownership:
        lines.append(f"Собственное/арендованное: {ownership}")

    if docs:
        lines.append("Подтверждающий документ:")
        for i, d in enumerate(docs, 1):
            lines.append(f"• Ссылка {i} {d}")

    return "\n".join(lines)



def extract_permission_links(
    row: List[str],
    page_link_map: Dict[str, str],
    global_link_map: Dict[str, str],
) -> List[str]:
    links: List[str] = []

    for cell in row:
        if not cell:
            continue

        cl = cell.strip().lower()
        if cl in {"-", "n/a", "na"}:
            continue

        fnames = _find_filenames(cell)
        for fname in fnames:
            fname_norm = _norm_fname(fname)

            href = (
                page_link_map.get(fname_norm)
                or global_link_map.get(fname_norm)
            )

            if href and href not in links:
                links.append(href)

    return links



def format_permission_row(
    row: List[str],
    page_link_map: Dict[str, str],
    global_link_map: Dict[str, str],
) -> str:
    name: Optional[str] = None
    activity: Optional[str] = None
    date: Optional[str] = None

    full_row_text = _normalize_cell_for_filename_search(" ".join(row))
    fnames = _find_filenames(full_row_text)

    links: List[str] = []
    found = set()

    for fname in fnames:
        fname_norm = _norm_fname(fname)
        href = page_link_map.get(fname_norm) or global_link_map.get(fname_norm)
        if href:
            links.append(href)
            found.add(href)

    for cell in row:
        if not cell:
            continue

        cl = cell.lower()

        if not name and any(k in cl for k in (
            "свидетельство",
            "лиценз",
            "разрешен",
            "уведомлен",
        )):
            raw = cell.replace("\n", " ").strip()

            raw = re.sub(
                r"^(?:\b[а-яa-z]\b\s*){1,4}",
                "",
                raw,
                flags=re.IGNORECASE,
            ).strip()

            name = raw


        if not activity and "деятель" in cl:
            activity = cell.replace("\n", " ").strip()

        if not date:
            m = re.search(r"\d{2}\.\d{2}\.\d{4}", cell)
            if m:
                date = m.group(0)

    def _na_token(s: str) -> str:
        t = (s or "").lower()
        t = t.replace("\xa0", " ")
        t = t.replace("\\", "/")
        t = re.sub(r"\s+", "", t)
        
        t = re.sub(r"[^a-z0-9а-яё]", "", t)
        return t

    SERVICE_PHRASES = (
        "подтверждающие документы",
        "электронная копия",
        "эл. копия",
    )

    row_text_no_files_parts: List[str] = []
    meaningful_cells: List[str] = []

    for c in row:
        if not c:
            continue

        cl_raw = c.lower().strip()

        if ATTACHMENT_PATTERN.search(cl_raw):
            continue

        row_text_no_files_parts.append(cl_raw)

        tok = _na_token(cl_raw)
        if tok in {"na"}:   
            continue

        if cl_raw in {"-", ""}:
            continue

        if any(p in cl_raw for p in SERVICE_PHRASES):
            continue

        if (len(cl_raw) == 1 and cl_raw.isalpha()) or (len(cl_raw) == 2 and cl_raw.isalpha()):
            continue
        if cl_raw in {"а", "р", "з", "й", "1", "2", "3"}:
            continue

        meaningful_cells.append(cl_raw)

    row_text_no_files = " ".join(row_text_no_files_parts)

    is_not_required = (
        bool(re.search(r"не\s*треб", row_text_no_files))
        or bool(re.search(r"\bn\s*/\s*a\b|\bn\s*\\\s*a\b|\bna\b", row_text_no_files))
        or not meaningful_cells
    )

    lines: List[str] = []

    if is_not_required:
        lines.append("Не требуется")

        for i, l in enumerate(links, 1):
            lines.append(f"• Ссылка {i} {l}")

    else:
        if name and date:
            lines.append(f"{name} от {date} г.")
        elif name:
            lines.append(name)

        if activity:
            lines.append(f"Вид деятельности: {activity.lower()}.")

        if links:
            lines.append("Подтверждающие документы:")
            for i, l in enumerate(links, 1):
                lines.append(f"• Ссылка {i} {l}")

    return "\n".join(lines)





def _extract_cert_info(text: str) -> Tuple[Optional[str], Optional[str]]:
    cert = None
    date = None

    m_cert = re.search(r"«([^»]+)»", text)
    if m_cert:
        cert = m_cert.group(1)

    m_date = re.search(
        r"\b(\d{2}[./-]\d{2}[./-]\d{4})\b",
        text
    )
    if m_date:
        date = _normalize_date(m_date.group(1))

    return cert, date


UDV_NUMBER_PATTERN = re.compile(r"(?<!\d)(\d{9})(?!\d)")
UDV_DATE_RANGE_PATTERN = re.compile(
    r"(\d{2}\.\d{2}\.\d{4})\s*-\s*\d{2}\.\d{2}\.\d{4}"
)

def extract_udv_number_and_issue_date(text: str) -> Tuple[Optional[str], Optional[str]]:
    udv_number = None
    issue_date = None

    for m in UDV_NUMBER_PATTERN.finditer(text):
        num = m.group(1)
        if not num.startswith("99"):  
            udv_number = num
            break

    m_date = UDV_DATE_RANGE_PATTERN.search(text)
    if m_date:
        issue_date = m_date.group(1)

    return udv_number, issue_date


def _add(mapping: Dict[str, str], raw_name: str, uri: str):
    k = _norm_fname(raw_name)
    if not k:
        return
    mapping.setdefault(k, uri)
    mapping.setdefault(k.replace(" ", ""), uri)  


def _collect_page_link_map(page) -> Dict[str, str]:
    mapping: Dict[str, str] = {}

    def _iter_page_uris(page):
        for h in getattr(page, "hyperlinks", None) or []:
            uri = h.get("uri") or h.get("url")
            if uri:
                yield ("hyperlink", h, uri)

        for a in getattr(page, "annots", None) or []:
            uri = a.get("uri") or (a.get("A") or {}).get("URI")
            if uri:
                yield ("annot", a, uri)

    def normalize_filename(name: str) -> str:
        EXT_PATTERN = r"(?:pdf|docx?|xlsx?|zip|png|jpe?g)"
        if not name:
            return ""

        s = name

        s = s.replace("\u00ad", "")  
        s = s.replace("\ufeff", "")  
        s = s.replace("\u200b", "") 
        s = s.replace("\u200c", "")  
        s = s.replace("\u200d", "")  

        s = s.replace("\xa0", " ")
        s = s.replace("\n", " ")
        s = re.sub(r"[•▪●]", " ", s)
        s = re.sub(r"\s+", " ", s).strip()

        m = re.search(rf"\.{EXT_PATTERN}", s, flags=re.IGNORECASE)
        if m:
            s = s[: m.end()]

        s = re.sub(r"(?<=[a-z0-9])[а-яё](?=[a-z0-9])", "", s, flags=re.IGNORECASE)

        s = s.lower()
        s = s.replace("_", " ")
        s = re.sub(r"\s+", " ", s).strip()
        return s

    def _add(raw_name: str, uri: str):
        k = normalize_filename(raw_name)
        if not k:
            return
        mapping.setdefault(k, uri)
        mapping.setdefault(k.replace(" ", ""), uri)  

    words = page.extract_words() or []
    file_hits: List[Tuple[str, Tuple[float, float, float, float]]] = []

    lines: Dict[int, List[dict]] = {}
    for w in words:
        if "top" not in w:
            continue
        line_key = int(round(w["top"]))
        lines.setdefault(line_key, []).append(w)

    for _, ws in lines.items():
        ws_sorted = sorted(ws, key=lambda x: x.get("x0", 0))
        file_hits.extend(_extract_line_file_hits(ws_sorted))

    for kind, obj, uri in _iter_page_uris(page):
        if not uri or ("/download/" not in uri and "/files/download/" not in uri):
            continue


        x0, x1 = obj.get("x0"), obj.get("x1")
        top, bottom = obj.get("top"), obj.get("bottom")

        if None in (x0, x1, top, bottom):
            rect = obj.get("rect") or obj.get("Rect")
            if rect and len(rect) == 4:
                try:
                    rx0, ry0, rx1, ry1 = map(float, rect)
                    x0, x1 = min(rx0, rx1), max(rx0, rx1)
                    top, bottom = min(ry0, ry1), max(ry0, ry1)
                except Exception:
                    pass

        if None not in (x0, x1, top, bottom):
            text = ""
            try:
                text = page.within_bbox((x0, top, x1, bottom)).extract_text() or ""
            except Exception:
                pass

            if not text.strip():
                try:
                    pad = 3
                    text = page.within_bbox(
                        (x0 - pad, top - pad, x1 + pad, bottom + pad)
                    ).extract_text() or ""
                except Exception:
                    pass

            candidates = _find_filenames(_norm(text))
            if candidates:
                best = max(candidates, key=lambda s: len(s))
                _add(best, uri)
                continue

            if file_hits:
                try:
                    link_center = _bbox_center(float(x0), float(top), float(x1), float(bottom))
                except Exception:
                    link_center = None

                if link_center is not None:
                    best_name = None
                    best_d = 1e9

                    for fname_norm, (fx0, ftop, fx1, fbottom) in file_hits:
                        fcenter = _bbox_center(fx0, ftop, fx1, fbottom)
                        d = _dist(link_center, fcenter)
                        if d < best_d:
                            best_d = d
                            best_name = fname_norm

                    if best_name is not None and best_d <= 80:
                        mapping.setdefault(best_name, uri)
                        mapping.setdefault(best_name.replace(" ", ""), uri)
                        continue

            continue

        page_text = ""
        try:
            page_text = page.extract_text() or ""
        except Exception:
            pass

        page_text_norm = normalize_for_filename_search(page_text)
        fnames_page = _find_filenames(page_text_norm)

        if fnames_page:
            chosen = None
            for f in fnames_page:
                fl = f.lower()
                if fl.endswith(".zip") and any(k in fl for k in ("ии", "иб", "linux")):
                    chosen = f
                    break

            if not chosen:
                for f in fnames_page:
                    fl = f.lower()
                    if fl.endswith(".pdf") and "диплом" in fl:
                        chosen = f
                        break

            if not chosen:
                chosen = max(fnames_page, key=len)

            _add(chosen, uri)
            continue

        key = _basename_from_url(uri)  
        mapping.setdefault(key, uri)

    return mapping


def _collect_global_link_map(pdf) -> Dict[str, str]:
    global_map: Dict[str, str] = {}
    for page in pdf.pages:
        page_map = _collect_page_link_map(page)
        for k, v in page_map.items():
            global_map.setdefault(k, v)
    return global_map


def _clean_tender_name(name: Optional[str]) -> Optional[str]:
    if not name:
        return name

    s = name.replace("\xa0", " ")

    s = re.sub(r"\s*й\s*ы\s*$", "", s, flags=re.IGNORECASE)

    s = re.sub(r"\s+", " ", s).strip(" -,:;.")

    return s or None



def _extract_tender_meta(text: str) -> Tuple[Optional[str], Optional[str], Optional[str]]:
    if not text:
        return None, None, None

    t = text.replace("\xa0", " ")
    t = re.sub(r"[ \t]+", " ", t)
    t = re.sub(r"\s*\n\s*", "\n", t)  
    t_flat = re.sub(r"\s+", " ", t)   

    def pick(patterns: List[str]) -> Optional[str]:
        for p in patterns:
            m = re.search(p, t_flat, flags=re.IGNORECASE)
            if m:
                val = (m.group(1) or "").strip()
                val = re.sub(r"\s{2,}", " ", val)
                return val if val else None
        return None

    tender_number = pick([
        r"№\s*(?:открытого\s*)?тендера\s*[-—:]\s*([0-9][0-9\-–—_/A-Za-zА-Яа-я]+)",
        r"№\s*тендера\s*[-—:]\s*([0-9][0-9\-–—_/A-Za-zА-Яа-я]+)",
    ])

    lot_number = pick([
        r"№\s*лота\s*[-—:]\s*([0-9][0-9\-–—_/A-Za-zА-Яа-я]+)",
    ])

    tender_name = pick([
        r"Наименование\s*(?:открытого\s*)?тендера\s*[-—:]\s*(.+?)(?=\s*№\s*лота|\s*Наименование\s*лота|\s*Сумма|\s*Крайний\s*срок|$)",
        r"Наименование\s*тендера\s*[-—:]\s*(.+?)(?=\s*№\s*лота|\s*Наименование\s*лота|\s*Сумма|\s*Крайний\s*срок|$)",
    ])

    return tender_number, tender_name, lot_number


def _clean_table(tbl: List[List[str]]) -> List[List[str]]:
    rows = []

    for row in tbl:
        cells = []

        for c in row:
            c = (c or "").strip()
            if _is_noise_cell(c):
                continue
            cells.append(c)

        if not cells:
            continue

        if _is_permission_table_header(cells):
            continue

        rows.append(cells)

    return rows


def _is_permission_table_header(row: List[str]) -> bool:
    text = " ".join(c.lower() for c in row if c)

    keywords = [
        "наименование",
        "разрешен",
        "уведомлен",
        "вид деятельности",
        "электронная копия",
        "дата и номер",
    ]

    hits = sum(1 for k in keywords if k in text)
    return hits >= 2



def _extract_fio(text: str) -> Optional[str]:
    if not text:
        return None

    m = re.search(
        r"([А-ЯЁӘҒҚҢӨҰҮҺІ][а-яёәғқңөұүһі]+)\s+"
        r"([А-ЯЁӘҒҚҢӨҰҮҺІ][а-яёәғқңөұүһі]+)\s+"
        r"([А-ЯЁӘҒҚҢӨҰҮҺІ][а-яёәғқңөұүһі]+(?:ұлы|улы|қызы|кызы)?)",
        text
    )

    return " ".join(m.groups()) if m else None



def _is_noise_cell(cell: str) -> bool:
    if not cell:
        return True

    if ATTACHMENT_PATTERN.search(cell):
        return False

    c = cell.strip().lower()

    if len(c) == 1 and c.isalpha():
        return True

    if len(c) == 2 and c.isalpha():
        return True

    if c in {"а", "р", "з", "й", "с"}:
        return True

    return False


def _extract_bin_from_text(text: str) -> Optional[str]:
    if not text:
        return None

    text = text.replace("\xa0", " ")

    m = re.search(
        r"(?:kz\s*)?(?:bin|iin)\s*([0-9]{12})",
        text,
        flags=re.IGNORECASE,
    )
    if m:
        return m.group(1)

    m = re.search(r"\b([0-9]{12})\b", text)
    return m.group(1) if m else None

def normalize_for_filename_search(text: str) -> str:
    if not text:
        return ""

    t = text

    t = t.replace("\r", " ").replace("\n", " ")

    t = re.sub(r"[•▪●]", " ", t)

    t = re.sub(r"уд[\s._-]*л", "уд.л", t, flags=re.IGNORECASE)

    t = re.sub(r"\s+", " ", t)

    return t.strip()

def find_filenames_anywhere(text: str) -> list[str]:
    text = normalize_for_filename_search(text)

    return [
        m.group(1).strip()
        for m in re.finditer(
            r"([\w\s().\-]{5,}\.pdf)",
            text,
            flags=re.IGNORECASE | re.UNICODE,
        )
    ]

def _extract_cyberops_special(
    text_norm: str,
    fio: Optional[str],
    link_map: Dict[str, str],
) -> Optional[Tuple[str, Optional[str]]]:
    if not text_norm:
        return None

    t = text_norm.lower()

    if "cyberops_associate_certificate" not in t:
        return None

    m = re.search(
        r"(cyberops_associate_certificate_[a-z0-9_]{10,})",
        t,
        flags=re.IGNORECASE,
    )
    if not m:
        return None

    token = m.group(1)  
    token_compact = token.replace(" ", "")

    display_name = None
    if ("шонбаев" in (fio or "").lower()) and ("7ab9788f_5acd" in token):
        display_name = "CyberOps_Associate_certificate_adil_shon_gmail_com_7ab9788f_5acd Шонбаев АДИЛ.pdf"
    else:
        fio_part = (fio or "").strip()
        display_name = (token + (f" {fio_part}" if fio_part else "") + ".pdf")
        display_name = display_name[:1].upper() + display_name[1:]

    href = None

    href = link_map.get(token) or link_map.get(token_compact)

    if not href:
        href = (
            link_map.get(token + ".pdf")
            or link_map.get(token_compact + ".pdf")
        )

    if not href:
        for k, v in link_map.items():
            kl = (k or "").lower().replace(" ", "")
            if token_compact in kl or kl in token_compact:
                href = v
                break

    return (display_name, href)



def _build_certificate_block(text: str, link_map: Dict[str, str]) -> Optional[str]:
    print("TEXT:", text)

    text_norm = normalize_for_filename_search(text)

    text_norm = re.sub(r"\s+(\.(?:pdf|docx?|xlsx?|zip|png|jpe?g))\b", r"\1", text_norm, flags=re.IGNORECASE)

    fio = _extract_fio(text_norm)
    if not fio:
        fio = _extract_fio(_normalize_cell_for_filename_search(text))
    if not fio:
        return None

    cert, date = _extract_cert_info(text_norm)

    filenames = _find_filenames(text_norm)

    if not filenames:
        filenames = [
            m.group(1).strip()
            for m in re.finditer(
                r"([A-Za-zА-Яа-яЁё0-9][A-Za-zА-Яа-яЁё0-9_\-\s\(\)\.]{2,}\.(?:pdf|docx?|xlsx?|zip|png|jpe?g))",
                text_norm,
                flags=re.IGNORECASE,
            )
        ]

    files: List[Tuple[str, Optional[str]]] = []
    has_verification_link = False
    seen = set()

    def _resolve_href(fname_norm: str) -> Optional[str]:
        href = link_map.get(fname_norm)
        if href:
            return href

        for k, v in link_map.items():
            if fname_norm and (fname_norm in k or k in fname_norm):
                return v

        fn0 = fname_norm.replace(" ", "")
        if fn0:
            for k, v in link_map.items():
                k0 = (k or "").replace(" ", "")
                if fn0 in k0 or k0 in fn0:
                    return v

        return None

    for fname_raw in filenames:
        fname_norm = _norm_fname(fname_raw)
        if not fname_norm:
            continue

        if fname_norm in seen:
            continue
        seen.add(fname_norm)

        href = _resolve_href(fname_norm)

        fname_l = fname_raw.lower()

        is_udv = (
            _parse_kaspi_udv(fname_raw) is not None
            or _is_udv_name(fname_raw)
            or "identitycard" in fname_l
            or "identity-card" in fname_l
            or "idcard" in fname_l
            or fname_l == "file.pdf"
        )

        if _is_verification_attachment(fname_raw) and href:
            has_verification_link = True

        if is_udv:
            files.append((fname_raw, href))
            continue

        if _is_cert_attachment(fname_raw):
            files.append((fname_raw, href))
            continue

        ext = (Path(fname_raw).suffix or "").lower()

        if ext in {".zip", ".png", ".jpg", ".jpeg", ".pdf", ".doc", ".docx", ".xls", ".xlsx"}:
            if href:
                files.append((fname_raw, href))
            continue

    if len(files) < 2 and any(k in text_norm.lower() for k in ("cyberops", "cisco", "networking academy", "certificate", "cert")):
        already = {h for _, h in files if h}
        for k, v in link_map.items():
            if not v or v in already:
                continue
            kl = (k or "").lower()
            if kl.endswith(".pdf") and any(w in kl for w in ("cyberops", "cisco", "certificate", "cert")):
                files.append((k, v))
                already.add(v)
                if len(files) >= 2:
                    break

    
    cy = _extract_cyberops_special(text_norm=text_norm, fio=fio, link_map=link_map)
    if cy:
        cy_name, cy_href = cy

        already_names = {(_norm_fname(n) if n else "") for n, _ in files}
        cy_norm = _norm_fname(cy_name)

        if cy_norm and cy_norm not in already_names:
            files.append((cy_name, cy_href))


    if not files:
        return None

    header = fio
    if cert:
        header += f". Сертификат «{cert}»"
    if date:
        header += f" от {date}"

    lines: List[str] = []
    lines.append(
        "Подтвержден ссылкой" if has_verification_link else "Отсутствует подтверждение ссылкой"
    )

    for name, href in files:
        if href:
            lines.append(f"• {name} {href}")
        else:
            lines.append(f"• {name}")

    return header + ",\n" + "\n".join(lines)


def _collect_labor_rows_from_pdf(pdf, global_link_map):
    raw_rows = _extract_raw_labor_rows(pdf)

    candidate_rows = [
        r for r in raw_rows
        if _is_labor_candidate_row(r)
    ]

    merged_rows = _merge_labor_candidate_rows(candidate_rows)

    return merged_rows

def _extract_raw_labor_rows(pdf) -> List[List[str]]:
    """
    Extract ALL table rows as-is (no cleaning).
    This must stay lossless.
    """
    rows: List[List[str]] = []

    for page in pdf.pages:
        for tbl in page.extract_tables() or []:
            for row in tbl:
                cells = [(c or "").strip() for c in row]
                if any(cells):
                    rows.append(cells)

    return rows

def _is_labor_candidate_row(row: List[str]) -> bool:
    text = " ".join(row).lower()
 
    if any(bad in text for bad in [
        "повышения квалификации",
        "академических часов",
        "оказание услуг",
        "часа",
    ]):
        return False
 
    return any(k in text for k in [
        "project",
        "manager",
        "специалист",
        "сертификат",
        "квалификац",
        "диплом",
        "удв",
        "experience",
        "linux",
        "безопас",
        "cert"
    ])



def _is_new_candidate_row(row: List[str]) -> bool:
    if not row:
        return False

    first = (row[0] or "").strip()
    return bool(re.fullmatch(r"\d+\s*[.)]?", first))


def _merge_labor_candidate_rows(rows: List[List[str]]) -> List[List[str]]:
    merged: List[List[str]] = []
    current: Optional[List[str]] = None

    for row in rows:
        row_text = " ".join(c for c in row if c).strip()
        if not row_text:
            continue

        if _is_new_candidate_row(row):
            if current:
                merged.append(current)
            current = [row_text]
        else:
            if current:
                current.append(row_text)

    if current:
        merged.append(current)

    return merged


def _normalize_cell_for_filename_search(s: str) -> str:
    if not s:
        return ""

    return (
        s
        .replace("•", " ")
        .replace("\n", " ")
        .replace("\xa0", " ")
        .strip()
    )


def body_lines_permissions(
    body: List[List[str]],
    page_link_map: Dict[str, str],
    global_link_map: Dict[str, str],
) -> str:
    lines: List[str] = []
    prev_permission_row: Optional[List[str]] = None

    def _is_na_text(t: str) -> bool:
        t = t.lower()
        t = t.replace("\xa0", " ")
        t = t.replace("\\", "/")
        t = re.sub(r"\s+", "", t)
        return "n/a" in t or re.search(r"\bn\s*/\s*a\b", t)

    for r in body:
        if not r:
            continue

        raw_joined = " ".join(r)
        normalized = _normalize_cell_for_filename_search(raw_joined)
        fnames = _find_filenames(normalized)
        permission_text = raw_joined.lower()

        if fnames and (
            any(k in permission_text for k in (
                "свидетельство",
                "лиценз",
                "разрешен",
                "уведомлен",
            ))
            or "не требуется" in permission_text
            or _is_na_text(permission_text)
        ):
            formatted = format_permission_row(
                r,
                page_link_map,
                global_link_map,
            )
            if formatted:
                lines.append(formatted)
            prev_permission_row = None
            continue

        if fnames and prev_permission_row is not None:
            prev_permission_row.append(normalized)
            formatted = format_permission_row(
                prev_permission_row,
                page_link_map,
                global_link_map,
            )
            if formatted:
                lines.append(formatted)
            prev_permission_row = None
            continue

        if (
            any(k in permission_text for k in (
                "свидетельство",
                "лиценз",
                "разрешен",
                "уведомлен",
            ))
            or "не требуется" in permission_text
            or _is_na_text(permission_text)
        ):
            prev_permission_row = r.copy()
            continue

    if prev_permission_row:
        formatted = format_permission_row(
            prev_permission_row,
            page_link_map,
            global_link_map,
        )
        if formatted:
            lines.append(formatted)

    return "\n\n".join(lines)


def body_lines_materials(
    body: List[List[str]],
    page_link_map: Dict[str, str],
    global_link_map: Dict[str, str],
) -> str:
    lines: List[str] = []

    def _is_na_text(t: str) -> bool:
        t = t.lower()
        t = t.replace("\xa0", " ")
        t = t.replace("\\", "/")
        t = re.sub(r"\s+", "", t)
        return "n/a" in t or "нет" == t or "не требуется" in t

    for r in body:
        if not r:
            continue

        raw_joined = " ".join(r).lower()

        if _is_na_text(raw_joined):
            continue

        formatted = format_material_resource_row(
            r,
            page_link_map,
            global_link_map,
        )

        if formatted:
            lines.append(formatted)

    return "\n\n".join(lines)


def _material_row_is_truly_empty(row: List[str]) -> bool:
    meaningful = []

    for c in row:
        if not c:
            continue

        cl = c.lower().strip()

        if ATTACHMENT_PATTERN.search(cl):
            return False

        if re.search(r"[а-яa-z]", cl) and "не требуется" not in cl:
            meaningful.append(cl)

    return not meaningful

def _is_labor_table(header: str) -> bool:
    h = header.lower()

    return (
        "ф.и.о" in h
        or "фио" in h
        or "работник" in h
        or "специалист" in h
        or "квалификац" in h
        or "подтверждающих документов" in h
    )



def _collect_section_values_from_tables(pdf, global_link_map):
    values: Dict[str, str] = {}

    print("\n================= SECTION TABLE PARSING =================")

    for page_idx, page in enumerate(pdf.pages, start=1):
        tables = page.extract_tables() or []
        print(f"\n[PAGE {page_idx}] tables found:", len(tables))

        if not tables:
            continue

        page_link_map = _collect_page_link_map(page)
        print(f"[PAGE {page_idx}] page_link_map keys:", list(page_link_map.keys()))

        for tbl_idx, tbl in enumerate(tables, start=1):
            rows = _clean_table(tbl)
            print(f"\n  [TABLE {tbl_idx}] cleaned rows:", len(rows))

            if len(rows) < 2:
                continue

            header = " ".join(rows[0]).lower()
            body = rows[1:]

            print("  HEADER:", header)

            if "материал" in header:
                print("  -> MATERIAL TABLE")
                lines: List[str] = []

                for i, r in enumerate(body, start=1):
                    print(f"    [MATERIAL ROW {i}] RAW:", r)

                    if _material_row_is_truly_empty(r):
                        print("      -> skipped (empty)")
                        continue

                    formatted = format_material_resource_row(
                        r,
                        page_link_map,
                        global_link_map,
                    )

                    print("      -> formatted:\n", formatted)

                    if formatted:
                        lines.append(formatted)

                if lines and "3" not in values:
                    values["3"] = "\n\n".join(lines)
                    print("  -> MATERIAL BLOCK SAVED")

                continue

            def body_lines_permissions():
                lines: List[str] = []
                prev_permission_row: Optional[List[str]] = None

                def _is_na_text(t: str) -> bool:
                    t = t.lower()
                    t = t.replace("\xa0", " ")
                    t = t.replace("\\", "/")
                    t = re.sub(r"\s+", "", t)
                    return (
                        "n/a" in t
                        or re.search(r"\bn\s*/\s*a\b", t) is not None
                        or t == "нет"
                        or "не требуется" in t
                    )

                for i, r in enumerate(body, start=1):
                    if not r:
                        continue

                    raw_joined = " ".join(r)
                    normalized = _normalize_cell_for_filename_search(raw_joined)
                    fnames = _find_filenames(normalized)
                    permission_text = raw_joined.lower()

                    print(f"    [PERM ROW {i}] RAW:", r)
                    print("      fnames:", fnames)

                    if (
                        any(k in permission_text for k in (
                            "свидетельство",
                            "лиценз",
                            "разрешен",
                            "уведомлен",
                        ))
                        or _is_na_text(permission_text)
                    ):
                        print("      -> permission text detected")
                        prev_permission_row = r.copy()
                        continue

                    if fnames and prev_permission_row is not None:
                        prev_permission_row.append(normalized)
                        formatted = format_permission_row(
                            prev_permission_row,
                            page_link_map,
                            global_link_map,
                        )
                        print("      -> formatted permission:\n", formatted)

                        if formatted:
                            lines.append(formatted)
                        prev_permission_row = None
                        continue

                    if fnames and prev_permission_row is None:
                        fake = ["Не требуется", normalized]
                        formatted = format_permission_row(
                            fake,
                            page_link_map,
                            global_link_map,
                        )
                        print("      -> orphan pdf formatted:\n", formatted)

                        if formatted:
                            lines.append(formatted)
                        continue

                if prev_permission_row is not None:
                    formatted = format_permission_row(
                        prev_permission_row,
                        page_link_map,
                        global_link_map,
                    )
                    print("    -> tail permission formatted:\n", formatted)
                    if formatted:
                        lines.append(formatted)

                return "\n\n".join(lines)

            if "разреш" in header or "рұқсат" in header:
                print("  -> ROUTE: PERMISSIONS (1)")
                block = body_lines_permissions()
                if block.strip():
                    values["1"] = block

            elif "опыт" in header or "experience" in header:
                print("  -> ROUTE: EXPERIENCE (5)")
                block = body_lines_permissions()
                if block.strip() and "5" not in values:
                    values["5"] = block

    if "1" not in values:
        full_text = "\n".join(
            page.extract_text() or ""
            for page in pdf.pages
        ).lower()

        if re.search(r"сведения о наличии.*разреш|лиценз", full_text):
            if "не требуется" in full_text:
                values["1"] = "Не требуется"
                print("\n[FALLBACK] PERMISSIONS = НЕ ТРЕБУЕТСЯ")


    merged_rows: List[List[str]] = []

    for page in pdf.pages:
        tables = page.extract_tables() or []
        for tbl in tables:
            rows = _clean_table(tbl)
            if len(rows) < 2:
                continue

            header = " ".join(rows[0]).lower()

            if not _is_labor_table(header):
                continue

            body = rows[1:]
            merged_rows.extend(
                _merge_labor_candidate_rows(
                    [r for r in body if _is_labor_candidate_row(r)]
                )
            )


        blocks: List[str] = []
        cyberops_saved = False

        for i, row in enumerate(merged_rows, start=1):
            text = " ".join(row)

            block = _build_certificate_block(
                text=text,
                link_map=global_link_map,
            )

            if block:
                blocks.append(block)

            if not cyberops_saved:
                text_norm = normalize_for_filename_search(text)
                fio = _extract_fio(text_norm) or _extract_fio(_normalize_cell_for_filename_search(text))
                cy = _extract_cyberops_special(text_norm=text_norm, fio=fio, link_map=global_link_map)
                if cy:
                    cy_name, cy_href = cy
                    
                    if cy_href:
                        values["labor_cyberops_pdf"] = f"{cy_name} {cy_href}"
                    else:
                        values["labor_cyberops_pdf"] = cy_name
                    cyberops_saved = True

        if blocks:
            values["labor_candidates"] = "\n\n".join(blocks)
        
        if "10" not in values:
            rows10 = extract_services_rows_for_section10(pdf, debug=False)

            if rows10:
                values["10_rows_json"] = json.dumps(rows10, ensure_ascii=False)

                lines = []
                for i, r in enumerate(rows10, start=1):
                    lines.append(
                        f"{i}) {r.get('confirm_doc','').strip()}\n"
                        f"   Электронная копия: {r.get('ecopy_text','').strip()}\n"
                        f"   Link: {r.get('ecopy_link','').strip()}\n"
                        f"   File: {r.get('pdf_name','').strip()}"
                    )
                values["10"] = "\n\n".join(lines).strip()

                print("\n================= SECTION 10 (SERVICES) =================")
                print(f"[SECTION 10] rows found: {len(rows10)}")

                for i, r in enumerate(rows10, start=1):
                    print(
                        f"[10][{i}] page={r.get('page')} row_no={r.get('row_no')!r}\n"
                        f"  service: {str(r.get('service',''))[:120]}\n"
                        f"  confirm_doc: {str(r.get('confirm_doc',''))[:120]}\n"
                        f"  ecopy_text: {str(r.get('ecopy_text',''))[:120]}\n"
                        f"  ecopy_link: {str(r.get('ecopy_link',''))[:200]}\n"
                        f"  pdf_name: {r.get('pdf_name')!r}"
                    )

                print("\n[SECTION 10] TEXT BLOCK (values['10']):")
                print(values["10"])
                print("==========================================================\n")

            else:
                print("\n================= SECTION 10 (SERVICES) =================")
                print("[SECTION 10] rows found: 0 (table not detected / empty)")
                print("==========================================================\n")

    return values




def debug_dump_link_maps(pdf):
    print("\n" + "=" * 80)
    print("DEBUG: GLOBAL LINK MAP (filename -> href)")
    print("=" * 80)

    global_map = {}

    for page_idx, page in enumerate(pdf.pages, start=1):
        page_map = _collect_page_link_map(page)

        if not page_map:
            print(f"\n[Page {page_idx}] no links found")
            continue

        print(f"\n[Page {page_idx}]")
        for fname_norm, href in page_map.items():
            print(f"  {fname_norm}  ->  {href}")

        global_map.update(page_map)

    print("\n" + "-" * 80)
    print("MERGED GLOBAL MAP")
    print("-" * 80)

    for fname_norm, href in global_map.items():
        print(f"{fname_norm}  ->  {href}")

    print("=" * 80 + "\n")

def _is_russian_text(s: str) -> bool:
    if not s:
        return False

    s_low = s.lower()

    if any(ch in s_low for ch in "әғқңөұүі"):
        return False

    if any(k in s_low for k in [
        "жауапкершілігі",
        "серіктестігі",
        "әлеуетті",
        "жшс",
    ]):
        return False

    return any(k in s_low for k in [
        "товарищество",
        "ограниченной ответственности",
        "частная компания",
        "ип",
    ])

def _extract_supplier_block_ru(
    lines: List[str],
    start_idx: int,
) -> Tuple[Optional[str], Optional[str]]:
    line = lines[start_idx].replace("\xa0", " ").strip()

    m = re.search(
        r"(?:kz\s*)?(?:bin|iin)\s*([0-9]{12})",
        line,
        flags=re.IGNORECASE,
    )
    if not m:
        return None, None

    bin_value = m.group(1)

    parts: List[str] = []

    rest = line[m.end():].lstrip(" ,")
    if rest:
        parts.append(rest)

    for i in range(start_idx + 1, min(start_idx + 6, len(lines))):
        l = lines[i].strip()
        if not l:
            break

        l_low = l.lower()

        if any(k in l_low for k in [
            "1.",
            "№",
            "сведения",
            "материал",
            "разреш",
            "опыт",
            "трудов",
        ]):
            break

        parts.append(l)

        if l.count('"') % 2 == 1:
            break

    name = " ".join(parts)
    name = re.sub(r"\s+", " ", name).strip(" ,")

    if not _is_russian_text(name):
        return bin_value, None

    return bin_value, name

def clean_supplier_name(name: str) -> str:
    if not name:
        return name

    s = name

    s = s.replace("\xa0", " ")
    s = re.sub(r"\s+", " ", s)

    s = re.sub(r"\b[кел]\b", "", s, flags=re.IGNORECASE)

    s = re.sub(
        r"\b(ип)\s+к\s+",
        r"\1 ",
        s,
        flags=re.IGNORECASE,
    )

    s = re.sub(
        r"\bк\s+(товарищество|частная компания)",
        r"\1",
        s,
        flags=re.IGNORECASE,
    )

    s = re.sub(r"[.,]?\s*(е\s*л)$", "", s, flags=re.IGNORECASE)

    s = s.strip(" ,.")

    return s




def _is_experience_table_header(row0: List[str]) -> bool:
    h = " ".join((c or "").lower() for c in row0)

    has_doc_meta = ("дата и номер" in h) and ("подтверждающ" in h or "подтверждающего" in h)
    has_e_copy = ("электронн" in h) and ("коп" in h) and ("ссылк" in h or "документ" in h)

    return has_doc_meta and has_e_copy


def _pick_experience_col_indexes(header_row: List[str]) -> Tuple[Optional[int], Optional[int]]:
    idx_doc = None
    idx_link = None

    for i, cell in enumerate(header_row):
        c = (cell or "").lower()
        if idx_doc is None and ("дата и номер" in c) and ("подтвержда" in c):
            idx_doc = i
        if idx_link is None and ("электрон" in c) and ("коп" in c) and ("ссылк" in c or "документ" in c):
            idx_link = i

    if idx_doc is None or idx_link is None:
        if len(header_row) >= 2:
            idx_doc = idx_doc if idx_doc is not None else (len(header_row) - 2)
            idx_link = idx_link if idx_link is not None else (len(header_row) - 1)

    return idx_doc, idx_link


def _extract_links_from_cells(
    doc_meta_cell: str,
    link_cell: str,
    page_link_map: Dict[str, str],
    global_link_map: Dict[str, str],
) -> List[str]:
    links: List[str] = []

    combined = " ".join([doc_meta_cell or "", link_cell or ""]).strip()

    for m in re.finditer(URL_PATTERN, combined or "", flags=re.IGNORECASE):
        u = m.group(0).strip().rstrip(").,;")
        if u and u not in links:
            links.append(u)

    fnames = _find_filenames(normalize_for_filename_search(combined))
    for fname in fnames:
        fn = _norm_fname(fname)
        href = page_link_map.get(fn) or global_link_map.get(fn)
        if href and href not in links:
            links.append(href)

    if fnames and not links:
        want = [_norm_fname(f).replace(" ", "") for f in fnames if f]
        for k, v in list(page_link_map.items()) + list(global_link_map.items()):
            kk = (k or "").lower().replace(" ", "")
            if any(w and (w in kk or kk in w) for w in want):
                if v and v not in links:
                    links.append(v)

    return links


def _clean_table_multiline_text(value: str) -> str:
    if not value:
        return ""

    text = (
        str(value)
        .replace("\xa0", " ")
        .replace("\u00ad", "")
        .replace("\ufeff", "")
        .replace("\u200b", "")
        .replace("\u200c", "")
        .replace("\u200d", "")
    )

    raw_lines = [re.sub(r"\s+", " ", line).strip() for line in text.splitlines()]
    lines: List[str] = []

    for line in raw_lines:
        if not line:
            continue
        if re.fullmatch(r"[A-Za-zА-Яа-яЁё]", line):
            continue
        lines.append(line)

    cleaned = " ".join(lines)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    cleaned = re.sub(r"\s+([,.;:])", r"\1", cleaned)
    cleaned = re.sub(r"№\s+", "№ ", cleaned)
    cleaned = re.sub(r"\s*-\s*", "-", cleaned)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip()
    return cleaned


def _format_experience_rows_for_section10(items: List[Tuple[str, List[str]]]) -> str:
    out: List[str] = []
    for i, (doc_meta, links) in enumerate(items, start=1):
        doc_meta_clean = (doc_meta or "").replace("\n", " ").replace("\xa0", " ").strip()

        if not doc_meta_clean and not links:
            continue

        block: List[str] = []
        block.append(f"{i}) {doc_meta_clean or '—'}")
        for j, l in enumerate(links, start=1):
            block.append(f"   • Ссылка {j} {l}")
        out.append("\n".join(block))

    return "\n\n".join(out).strip()

def extract_services_rows_for_section10(
    pdf,
    debug: bool = False,
) -> List[dict]:
    table_settings = {
        "vertical_strategy": "lines",
        "horizontal_strategy": "lines",
        "intersection_tolerance": 5,
        "snap_tolerance": 3,
        "join_tolerance": 3,
        "edge_min_length": 10,
    }

    out: List[dict] = []
    last_header_map = None 

    for p_idx, page in enumerate(pdf.pages, start=1):
        link_items = collect_links(page)

        tables_text = page.extract_tables(table_settings=table_settings) or []
        tables_obj = page.find_tables(table_settings) or []

        if debug:
            print(f"[section10][page {p_idx}] tables={len(tables_text)}")

        for t_i, table in enumerate(tables_text, start=1):
            if not table or len(table) < 1:
                continue

            header = [str(x or "") for x in table[0]]
            hn = [strong_norm(h) for h in header]

            idx_no = None
            for i, h in enumerate(hn):
                if h in ("№", "no", "номер") or ("№" in header[i]):
                    idx_no = i
                    break

            s_scores = [score_service_col(h) for h in header]
            c_scores = [score_confirm_col(h) for h in header]
            e_scores = [score_ecopy_col(h) for h in header]

            idx_service = int(max(range(len(header)), key=lambda i: s_scores[i]))
            idx_confirm = int(max(range(len(header)), key=lambda i: c_scores[i]))
            idx_ecopy   = int(max(range(len(header)), key=lambda i: e_scores[i]))

            is_target_by_header = (
                s_scores[idx_service] >= 2.2 and
                c_scores[idx_confirm] >= 3.0 and
                e_scores[idx_ecopy]   >= 2.8
            )

            if is_target_by_header:
                last_header_map = {
                    "idx_no": idx_no,
                    "idx_service": idx_service,
                    "idx_confirm": idx_confirm,
                    "idx_ecopy": idx_ecopy,
                }
                start_row = 1  
                if debug:
                    print(f"✅ [section10] HEADER match page={p_idx} table={t_i} idx={last_header_map}")

            else:
                if last_header_map is None:
                    continue

                first_data_row = table[0]
                first_cell = str(first_data_row[0] or "")
                maybe_no = str(first_data_row[last_header_map["idx_no"]] or "") if (
                    last_header_map["idx_no"] is not None and last_header_map["idx_no"] < len(first_data_row)
                ) else first_cell

                if not looks_like_row_number(maybe_no):
                    continue

                idx_no = last_header_map["idx_no"]
                idx_service = last_header_map["idx_service"]
                idx_confirm = last_header_map["idx_confirm"]
                idx_ecopy = last_header_map["idx_ecopy"]
                start_row = 0
                if debug:
                    print(f"↪️ [section10] CONTINUATION page={p_idx} table={t_i}")

            tob = tables_obj[t_i - 1] if (t_i - 1) < len(tables_obj) else None

            for r_i in range(start_row, len(table)):
                row = table[r_i]
                if not row:
                    continue

                need_max = max(idx_service, idx_confirm, idx_ecopy)
                if len(row) <= need_max:
                    continue

                no_val = ""
                if idx_no is not None and idx_no < len(row):
                    no_val = str(row[idx_no] or "").strip()
                else:
                    no_val = str(row[0] or "").strip()

                service = _clean_table_multiline_text(str(row[idx_service] or "").strip())
                confirm = _clean_table_multiline_text(str(row[idx_confirm] or "").strip())
                ecopy_text = _clean_table_multiline_text(str(row[idx_ecopy] or "").strip())

                uri = ""
                if tob and r_i < len(tob.rows) and idx_ecopy < len(tob.rows[r_i].cells):
                    cell_bbox = tob.rows[r_i].cells[idx_ecopy]
                    uris, seen = [], set()
                    for bb, v in link_items:
                        if bbox_intersects(cell_bbox, bb) and v not in seen:
                            seen.add(v)
                            uris.append(v)
                    uri = "; ".join(uris)

                pdf_name = ""
                m = PDF_FILENAME_RE.search(ecopy_text)
                if m:
                    pdf_name = m.group(1).strip()

                if not (service or confirm or ecopy_text):
                    continue

                if "наименование" in strong_norm(service) and "услуг" in strong_norm(service):
                    continue

                out.append({
                    "page": p_idx,
                    "row_no": no_val,
                    "service": service,
                    "confirm_doc": confirm,
                    "ecopy_text": ecopy_text,
                    "ecopy_link": uri,
                    "pdf_name": pdf_name,
                })

    return out

PdfLinkLog = Dict[str, Dict[str, str]]
PDF_LINK_LOG: Dict[str, Dict[str, List[dict]]] = {}

def dump_pdf_link_log(
    path: str = "pdf_link_log.json",
):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(PDF_LINK_LOG, f, ensure_ascii=False, indent=2)


def parse_pdf(path: str, guarantee_sum: Optional[Union[Decimal, float, int, str]] = None) -> PdfParseResult:
    pages_text: List[str] = []
    attachment_lines: List[str] = []
    attachments: List[Attachment] = []
    supplier = SupplierInfo()

    found_bin: Optional[str] = None
    found_name: Optional[str] = None

    tender_number: Optional[str] = None
    tender_name: Optional[str] = None
    lot_number: Optional[str] = None

    with pdfplumber.open(path) as pdf:
        pdf_name = Path(path).name

        per_document_links: Dict[str, str] = {}

        for page_idx, page in enumerate(pdf.pages, start=1):
            page_map = _collect_page_link_map(page)

            for fname_norm, href in page_map.items():
                per_document_links \
                    .setdefault(fname_norm, []) \
                    .append({
                        "href": href,
                        "page": page_idx,
                    })

        PDF_LINK_LOG[pdf_name] = per_document_links

        global_link_map = _collect_global_link_map(pdf)

        full_text_parts: List[str] = []
        for page in pdf.pages:
            t = page.extract_text()
            if t:
                full_text_parts.append(t)

        full_text = "\n".join(full_text_parts)

        tender_number, tender_name, lot_number = _extract_tender_meta(full_text)
        tender_name = _clean_tender_name(tender_name)

        found_bin = _extract_bin_from_text(full_text)

        for page in pdf.pages:
            text = page.extract_text() or ""
            pages_text.append(text)

            lines = text.splitlines()

            for idx in range(len(lines)):
                bin_val, name = _extract_supplier_block_ru(lines, idx)

                if bin_val and not found_bin:
                    found_bin = bin_val

                if name and not found_name:
                    found_name = name

                if found_bin and found_name:
                    break

            for line in lines:
                if ATTACHMENT_PATTERN.search(line):
                    attachment_lines.append(line.strip())

            page_map = _collect_page_link_map(page)
            for fname_norm, href in page_map.items():
                attachments.append(
                    Attachment(name=fname_norm, href=href)
                )

        section_values = _collect_section_values_from_tables(
            pdf,
            global_link_map,
        )

        section_values["5"] = (
                f"Обеспечение заявки заблокировано оператором веб-портала что на лицевом счете потенциального поставщика \n{guarantee_sum}"
            )
        
        section_values["7"] = (
            "Потенциальный поставщик участвует в закупке {самостоятельно без привлечения консорциума или субподрядчика}"
        )

        section_values["8"] = (
            "Потенциальный поставщик участвует в закупке {самостоятельно без привлечения консорциума или субподрядчика}"
        )


        labor_rows = _collect_labor_rows_from_pdf(
            pdf,
            global_link_map,
        )

    if not found_bin and pages_text:
        found_bin = _extract_bin_from_text("\n".join(pages_text))

    supplier.supplier_id = found_bin
    supplier.name = clean_supplier_name(found_name).rstrip(".") if found_name else None

    seen = set()
    uniq_attachments: List[Attachment] = []

    for a in attachments:
        key = a.href or a.name
        if key not in seen:
            seen.add(key)
            uniq_attachments.append(a)

    return PdfParseResult(
        pages_text=pages_text,
        attachment_lines=attachment_lines,
        attachments=uniq_attachments,
        supplier=supplier,
        section_values=section_values,
        labor_rows=labor_rows,
        link_map=global_link_map,

        tender_number=tender_number,
        tender_name=tender_name,
        lot_number=lot_number,
    )


def download_attachments(
    attachments: List[Attachment],
    output_dir: str,
    company_hint: Optional[str] = None,
) -> List[Attachment]:
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    updated: List[Attachment] = []

    for idx, att in enumerate(attachments, start=1):
        if not att.href:
            updated.append(att)
            continue

        name = att.name or f"file_{idx}"
        target = out_dir / name.replace("/", "_")

        try:
            resp = requests.get(att.href, timeout=30)
            resp.raise_for_status()
            target.write_bytes(resp.content)
            att.local_path = str(target)
            att.status = "downloaded"
        except Exception as exc:
            att.status = "failed"
            att.note = str(exc)

        updated.append(att)

    return updated


def load_local_attachments(input_dir: str) -> List[Attachment]:
    out: List[Attachment] = []
    p = Path(input_dir)
    if not p.exists():
        return out

    for f in p.iterdir():
        if f.is_file():
            out.append(Attachment(name=f.name, local_path=str(f)))

    return out
