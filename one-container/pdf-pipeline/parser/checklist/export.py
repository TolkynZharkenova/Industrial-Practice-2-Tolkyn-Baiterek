from __future__ import annotations
import re

from pathlib import Path
from typing import Dict, List, Optional, Tuple, Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .models import Attachment, Checklist, Section, SupplierValue
import unicodedata

from datetime import datetime
import pdfplumber
import json


def normalize_filename(name: str) -> str:
    if not name:
        return ""
    
    name = unicodedata.normalize("NFC", name)

    name = (
        name.replace("\u00ad", "") 
            .replace("\ufeff", "")  
            .replace("\u200b", "")  
            .replace("\u200c", "")  
            .replace("\u200d", "")  
            .replace("\xa0", " ")
    )

    name = name.replace("\n", " ")
    name = name.replace("_", " ")
    name = re.sub(r"[•▪●|]", " ", name)
    name = re.sub(r"\s+", " ", name).strip().lower()

    name = _cut_to_ext(name)

    name = re.sub(r"уд[\s._-]*л", "уд.л", name, flags=re.IGNORECASE)

    name = re.sub(r"(?<=[a-z0-9])[а-яё](?=[a-z0-9])", "", name, flags=re.IGNORECASE)

    name = re.sub(r"\s+", " ", name).strip()
    return name



EXT_PATTERN = r"(?:pdf|docx?|xlsx?|zip|png|jpe?g)"


def _cut_to_ext(s: str) -> str:
    if not s:
        return ""
    m = re.search(rf"\.{EXT_PATTERN}", s, flags=re.IGNORECASE)
    return s[: m.end()] if m else s


DATE_PATTERNS = [
    re.compile(r"\b\d{1,2}[./-]\d{1,2}[./-]\d{4}\b"),  
    re.compile(
        r"\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec"
        r"|January|February|March|April|June|July|August|September|October|November|December)"
        r"\s+\d{1,2},\s+\d{4}\b",
        re.IGNORECASE
    ),  
    re.compile(
        r"\b\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec"
        r"|January|February|March|April|June|July|August|September|October|November|December)"
        r"\s+\d{4}\b",
        re.IGNORECASE
    ),  
]

MONTH_FIX = {"sept": "sep"}

DATE_FORMATS = [
    "%b %d, %Y",  
    "%B %d, %Y", 
    "%d %b %Y",   
    "%d %B %Y",  
    "%d.%m.%Y",   
    "%d/%m/%Y",
    "%d-%m-%Y",
]


def _normalize_date(date_str: str) -> Optional[str]:
    if not date_str:
        return None
    s = date_str.strip()
    for bad, good in MONTH_FIX.items():
        s = re.sub(bad, good, s, flags=re.IGNORECASE)
    for fmt in DATE_FORMATS:
        try:
            dt = datetime.strptime(s, fmt)
            return dt.strftime("%d.%m.%Y")
        except ValueError:
            continue
    return None


def _extract_date_from_pdf(pdf_path: Path) -> Optional[str]:
    try:
        with pdfplumber.open(pdf_path) as pdf:
            full_text = []
            for page in pdf.pages:
                full_text.append(page.extract_text() or "")
        text = "\n".join(full_text)

        for pat in DATE_PATTERNS:
            m = pat.search(text)
            if m:
                return _normalize_date(m.group(0))
    except Exception:
        return None
    return None


def _build_certificate_date_map(cert_dir: Path) -> Dict[str, str]:
    out: Dict[str, str] = {}
    print("\n=== CERT DEBUG: scanning cert_dir ===")
    print("cert_dir:", cert_dir, "exists:", cert_dir.exists(), "is_dir:", cert_dir.is_dir())

    if not cert_dir or not cert_dir.exists() or not cert_dir.is_dir():
        print("CERT DEBUG: cert_dir not available")
        return out

    pdfs = list(cert_dir.glob("*.pdf"))
    print("CERT DEBUG: pdf count:", len(pdfs))

    for p in pdfs:
        d = _extract_date_from_pdf(p)
        nk = normalize_filename(p.name)
        print("CERT DEBUG: file:", p.name, "norm:", repr(nk), "date_extracted:", d)
        if d:
            out[nk] = d

    print("CERT DEBUG: final map size:", len(out))
    print("=== /CERT DEBUG ===\n")
    return out



def _zip_tail_key(s: str) -> str:
    if not s:
        return ""

    t = _cut_to_ext(s)
 
    t = (
        t.replace("\u00ad", "")
         .replace("\ufeff", "")
         .replace("\u200b", "")
         .replace("\u200c", "")
         .replace("\u200d", "")
    )

    t = t.lower()
    t = t.replace("\xa0", " ")
    t = re.sub(r"\s+", " ", t).strip()
 
    t = re.sub(r"\s*\.\s*zip$", ".zip", t, flags=re.IGNORECASE)

    if not t.endswith(".zip"):
        return ""
 
    t = re.sub(r"(?<=[a-z0-9])[а-яё](?=[a-z0-9])", "", t, flags=re.IGNORECASE)
    t = re.sub(r"(?<=[a-z0-9])[а-яё](?=\.zip$)", "", t, flags=re.IGNORECASE)
 
    m = re.search(r"([a-zа-яё0-9_-]{1,50})\.zip$", t, flags=re.IGNORECASE)
    if not m:
        return ""

    return m.group(1) + ".zip"


def _norm_fname_like_ingest(s: str) -> str:
    t = (s or "").strip().lower()

    m = re.search(rf"\.{EXT_PATTERN}", t, flags=re.IGNORECASE)
    if m:
        t = t[: m.end()]

    t = re.sub(r"\s+", "_", t)
    t = re.sub(r"_+", "_", t)
    t = t.strip(" .,:;\"'()[]{}")
    return t


def _pick_href(v: Any) -> Optional[str]:
    if not v:
        return None
    if isinstance(v, str):
        return v
    if isinstance(v, list):
        for item in v:
            if isinstance(item, dict):
                href = item.get("href") or item.get("url")
                if href:
                    return href
        return None
    if isinstance(v, dict):
        return v.get("href") or v.get("url")
    return None

def flatten_attachment_url_map(m: dict) -> dict:
    if not m:
        return {}

    for k in m.keys():
        if isinstance(k, str) and re.search(rf"\.{EXT_PATTERN}$", k, flags=re.IGNORECASE):
            return m

    flat = {}
    for _, inner in m.items():
        if not isinstance(inner, dict):
            continue
        for fk, fv in inner.items():
            if not isinstance(fk, str):
                continue
            flat.setdefault(fk, fv)
    return flat


def build_attachment_url_map(attachments: Optional[List[Attachment]]) -> Dict[str, str]:
    out: Dict[str, str] = {}
    if not attachments:
        return out
    
    zip_votes: Dict[str, Dict[str, int]] = {}
    zip_exact: Dict[str, str] = {}

    def _vote(zip_key: str, href: str) -> None:
        if not zip_key or not href:
            return
        d = zip_votes.setdefault(zip_key, {})
        d[href] = d.get(href, 0) + 1

    for a in attachments:
        if not a:
            continue
        href = getattr(a, "href", None)
        if not href:
            continue

        raw_name = getattr(a, "name", "") or ""
        raw_name = _cut_to_ext(raw_name).strip()
        if not raw_name:
            continue

        k_ingest = _norm_fname_like_ingest(raw_name)
        if k_ingest:
            out.setdefault(k_ingest, href)

        k_space = normalize_filename(raw_name)
        if k_space:
            out.setdefault(k_space, href)

        raw_cut = _cut_to_ext(raw_name).strip()
        if raw_cut.lower().endswith(".zip"):
            k_zip = _zip_tail_key(raw_cut) 
            if not k_zip:
                continue

            k_zip_lc = k_zip.lower()
            raw_cut_lc = raw_cut.lower()

            is_exact = (raw_cut_lc == k_zip_lc)

            if is_exact:
                zip_exact[k_zip_lc] = href
            else:
                _vote(k_zip_lc, href)

            for kk in (k_zip_lc, normalize_filename(k_zip_lc), _norm_fname_like_ingest(k_zip_lc)):
                if kk:
                    out.setdefault(kk, href)

    all_zip_keys = set(list(zip_votes.keys()) + list(zip_exact.keys()))
    for z in all_zip_keys:
        z_lc = z.lower()

        final_href = None
        if z_lc in zip_exact:
            final_href = zip_exact[z_lc]
        else:
            d = zip_votes.get(z_lc, {})
            if d:
                final_href = max(d.items(), key=lambda kv: kv[1])[0]

        if not final_href:
            continue

        for kk in (z_lc, normalize_filename(z_lc), _norm_fname_like_ingest(z_lc)):
            if kk:
                out[kk] = final_href

    return out


URL_PATTERN = re.compile(r"(https?://\S+)", re.IGNORECASE)


def _set_column_widths(ws, widths):
    for idx, width in widths.items():
        ws.column_dimensions[get_column_letter(idx)].width = width


def _flatten_sections(sections: List[Section]) -> List[Section]:
    flat: List[Section] = []
    for section in sections:
        flat.append(section)
        flat.extend(section.children)
    return flat


def _apply_styles(ws, total_cols: int, supplier_count: int, has_suppliers: bool, header_start_row: int, start_col: int = 1) -> None:
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="D9D9D9")
    header_font = Font(bold=True, size=11)
    body_font = Font(size=11)

    wrap_center = Alignment(wrap_text=True, vertical="center", horizontal="center")
    wrap_left = Alignment(wrap_text=True, vertical="center")


    if has_suppliers and supplier_count > 1:
        ws.merge_cells(
            start_row=header_start_row,
            start_column=start_col + 2,                
            end_row=header_start_row,
            end_column=start_col + 1 + supplier_count   
        )

    if has_suppliers:
        ws.merge_cells(start_row=header_start_row, start_column=start_col,     end_row=header_start_row + 1, end_column=start_col)
        ws.merge_cells(start_row=header_start_row, start_column=start_col + 1, end_row=header_start_row + 1, end_column=start_col + 1)

    ws.freeze_panes = None


    ws.row_dimensions[header_start_row].height = 28
    if has_suppliers:
        ws.row_dimensions[header_start_row + 1].height = 36

    header_rows = {header_start_row}
    if has_suppliers:
        header_rows.add(header_start_row + 1)

    last_col = start_col + total_cols - 1

    for row in ws.iter_rows(
        min_row=header_start_row,
        max_row=ws.max_row,
        min_col=start_col,
        max_col=last_col
    ):
        for cell in row:
            cell.border = border

            if cell.row in header_rows:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = wrap_center
            else:
                if not cell.hyperlink:
                    cell.font = body_font

                if cell.column == start_col + 1:
                    code = ws.cell(row=cell.row, column=start_col).value or ""
                    indent = 1 if isinstance(code, str) and "." in code else 0
                    cell.alignment = Alignment(wrap_text=True, vertical="center", indent=indent)
                else:
                    cell.alignment = wrap_left


LINK_WITH_FILENAME_PATTERN = re.compile(
    r"[•\-]?\s*([A-Za-zА-Яа-яЁё0-9_().\- ]+\.(?:pdf|docx?|xlsx?|png|jpg|jpeg))\s+(https?://\S+)",
    re.IGNORECASE,
)

BARE_URL_PATTERN = re.compile(r"https?://\S+", re.IGNORECASE)

LINK_WITH_LABEL_PATTERN = re.compile(
    r"[•\-]?\s*(Ссылка\s*\d+)\s+(https?://\S+)",
    re.IGNORECASE,
)

LINK_WITH_LABEL_PATTERN_2 = re.compile(
    r"[•\-]?\s*(Ссылка\s*)\s+(https?://\S+)",
    re.IGNORECASE,
)

VERIFICATION_URL_PATTERN = re.compile(
    r"https?://(?:www\.)?(?:"
    r"coursera\.org/(?:verify|verify/specialization|share)"
    r"|richskills\.pro/checkCert"
    r")\S*",
    re.IGNORECASE,
)

LINK_URL_THEN_FILENAME = re.compile(
    r"(https?://\S+).{0,50}?([A-Za-zА-Яа-яЁё0-9_().\- ]+\.(?:pdf|docx?|xlsx?|zip|png|jpg|jpeg))",
    re.IGNORECASE,
)

BARE_FILENAME_PATTERN = re.compile(
    r"^[•\-]?\s*([A-Za-zА-Яа-яЁё0-9_().\- ]+\.(?:pdf|docx?|xlsx?|zip|png|jpg|jpeg))$",
    re.IGNORECASE,
)


def _find_filenames_in_text(text: str) -> list[str]:

    if not text:
        return []

    t = (
        text.replace("\u00ad", "")  
            .replace("\xa0", " ")
            .replace("\n", " ")
            .replace("•", " ")
    )

    pattern = re.compile(
        rf"(?<!\w)([A-Za-zА-Яа-яЁё0-9][A-Za-zА-Яа-яЁё0-9_\-\s\(\)\.]*?\.{EXT_PATTERN})",
        re.IGNORECASE,
    )

    out: list[str] = []
    for m in pattern.finditer(t):
        raw = m.group(1).strip()
        raw = _cut_to_ext(raw).strip(" ,.;:|")
        if raw:
            out.append(raw)

    seen = set()
    uniq: list[str] = []
    for f in out:
        k = normalize_filename(f)
        if k in seen:
            continue
        seen.add(k)
        uniq.append(f)

    return uniq

def _fix_broken_urls(value: str) -> str:

    if not value:
        return value

    s = value.replace("\r\n", "\n").replace("\r", "\n")

    for _ in range(5):
        new_s = re.sub(
            r"(?im)"  
            r"(" 
            r"https?://(?:www\.)?(?:coursera\.org|richskills\.pro)/[^\s\n]+"
            r")"
            r"\n+"
            r"("  
            r"(?!https?://)"       
            r"(?![•\-\–\—]\s*)"
            r"[^\s\n]+"
            r")",
            r"\1\2",
            s,
        )

        if new_s == s:
            break
        s = new_s

    return s

def _strip_invis(s: str) -> str:
    return (
        (s or "")
        .replace("\u00ad", "")  
        .replace("\ufeff", "")  
        .replace("\u200b", "")  
        .replace("\u200c", "") 
        .replace("\u200d", "")  
        .replace("\xa0", " ")  
    )

def _cleanup_pdf_text_strong(text: str) -> str:
    if not text:
        return text

    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")

    def is_service(line: str) -> bool:
        s = line.strip()
        return bool(re.match(r"(?i)^(электронная копия|link|ссылка|file)\s*:", s))

    def is_strong_context(line: str) -> bool:
        s = _strip_invis(line).strip()
        if not s:
            return False
        if is_service(s):
            return True
        if " " in s:
            return True
        if re.search(r"[0-9№]", s):
            return True
        if len(s) >= 4:
            return True
        return False

    def is_noise(line: str) -> bool:
        s = _strip_invis(line).strip()
        if not s:
            return False
 
        if s in {"-", "–", "—"}:
            return False
 
        if re.fullmatch(r"\d+\)", s):
            return False
 
        only_letters = re.sub(r"[^A-Za-zА-Яа-яЁё]", "", s)

        if re.fullmatch(r"[A-Za-zА-Яа-яЁё]{1,2}", only_letters):
            return True

        return False

    out: list[str] = []
    n = len(lines)

    for i, line in enumerate(lines):
        s = _strip_invis(line).strip()

        if not s:
            out.append("")
            continue

        if is_noise(s):
            prev_ok  = is_strong_context(lines[i - 1]) if i - 1 >= 0 else False
            next_ok  = is_strong_context(lines[i + 1]) if i + 1 < n else False
            prev2_ok = is_strong_context(lines[i - 2]) if i - 2 >= 0 else False
            next2_ok = is_strong_context(lines[i + 2]) if i + 2 < n else False
 
            if prev_ok or next_ok or prev2_ok or next2_ok:
                continue

        out.append(s)
 
    cleaned: list[str] = []
    prev_empty = False
    for l in out:
        if l.strip() == "":
            if prev_empty:
                continue
            prev_empty = True
            cleaned.append("")
        else:
            prev_empty = False
            cleaned.append(l)

    return "\n".join(cleaned)



def split_text_and_links(value: str) -> tuple[str, list[tuple[str, Optional[str]]]]:
    if not value:
        return "", []

    value = unicodedata.normalize("NFC", value)
    value = _fix_broken_urls(value)
    value = _cleanup_pdf_text_strong(value)

    raw_lines = value.replace("\r\n", "\n").replace("\r", "\n").split("\n")

    text_lines: list[str] = []
    links: list[tuple[str, Optional[str]]] = []
    index: dict[str, int] = {}

    def _add_link(label: str, url: Optional[str]) -> None:
        norm = normalize_filename(label)
        if not norm:
            return

        label = label.strip()
        url = url.strip() if url else None

        if norm in index:
            i = index[norm]
            old_label, old_url = links[i]
            if (not old_url) and url:
                links[i] = (old_label, url)
            return

        index[norm] = len(links)
        links.append((label, url))

    def _is_bullet_only(line: str) -> bool:
        t = (line or "").strip()
        if not t:
            return True
        t = re.sub(r"[•▪●|\-–—]\s*", "", t).strip()
        return t == ""

    def _is_effectively_only_filenames(line: str, fnames: list[str]) -> bool:
        if not fnames:
            return False

        t = re.sub(r"^\s*[•\-\–\—▪●|]\s*", "", line or "")
        t_low = t.lower()

        for f in fnames:
            f_low = (f or "").lower()
            if f_low:
                t_low = t_low.replace(f_low, " ")

        t_low = re.sub(r"[\s,.;:|()\[\]{}]+", " ", t_low).strip()
        return t_low == ""

    pending_urls: list[str] = []

    pending_ecopy_label: Optional[str] = None

    collecting_ecopy_pdf: bool = False
    ecopy_buf: list[str] = []

    def _extract_pdf_from_buf(buf: list[str]) -> Optional[str]:
        if not buf:
            return None
        joined = " ".join(x.strip() for x in buf if x and x.strip())
        joined = re.sub(r"\s+", " ", joined).strip()
        m = re.search(r"(?i)\.pdf", joined)
        if not m:
            return None
        return joined[: m.end()].strip()

    for raw in raw_lines:
        line = (raw or "").strip()
        if not line:
            continue

        line = re.sub(r"^\s*\d{1,3}\)\s*", "", line, count=1)
        if not line:
            continue

        if _is_bullet_only(line):
            continue

        original_line = line

        if collecting_ecopy_pdf:
            ecopy_buf.append(line)

            pdf_name = _extract_pdf_from_buf(ecopy_buf)
            if pdf_name:
                pending_ecopy_label = pdf_name
                collecting_ecopy_pdf = False
                ecopy_buf.clear()
                continue

            continue

        m_ecopy = re.search(r"(?i)электронная копия:\s*(.*)$", line)
        if m_ecopy:
            tail = (m_ecopy.group(1) or "").strip()

            urls = re.findall(r"https?://[^\s;]+", tail)
            if urls:
                pending_urls.extend(urls)

            tail_clean = re.sub(r"[•▪●|]", " ", tail).strip()

            m_pdf = re.search(r"(?i)\.pdf", tail_clean)
            if m_pdf:
                pending_ecopy_label = tail_clean[: m_pdf.end()].strip()
            else:
                collecting_ecopy_pdf = True
                ecopy_buf = []
           
            continue

        m_file_line = re.match(r"(?i)file\s*:\s*(.*)$", line)
        if m_file_line:
            tail = (m_file_line.group(1) or "").strip()

            file_name = ""
            tail_clean = re.sub(r"[•▪●|]", " ", tail).strip()
            fnames_from_file = _find_filenames_in_text(tail_clean)
            if fnames_from_file:
                file_name = fnames_from_file[0].strip()
            else:
                file_name = tail_clean

            if not file_name:
                file_name = (pending_ecopy_label or "").strip()

            if not file_name:
                file_name = "Файл"

            if pending_urls:
                for u in pending_urls:
                    _add_link(file_name, u)
                pending_urls.clear()
            else:
                _add_link(file_name, None)

            pending_ecopy_label = None
            collecting_ecopy_pdf = False
            ecopy_buf.clear()
            continue

        if re.fullmatch(r"(?i)link\s*:\s*", line) or re.fullmatch(r"(?i)ссылка\s*:\s*", line):
            continue

        m_inline = re.match(r"(?i)(?:link|ссылка)\s*:\s*(.+)", line)
        if m_inline:
            raw_urls = m_inline.group(1)
            urls = re.findall(r"https?://[^\s;]+", raw_urls)
            if urls:
                pending_urls.extend(urls)
            continue

        if BARE_URL_PATTERN.fullmatch(line) and not _find_filenames_in_text(line):
            pending_urls.clear()
            pending_urls.append(line)
            continue

        m_verify = VERIFICATION_URL_PATTERN.search(line)
        if m_verify:
            _add_link("Certificate Verification", m_verify.group(0))
            line = line.replace(m_verify.group(0), "").strip()

        m_file = LINK_WITH_FILENAME_PATTERN.search(line)
        if m_file:
            _add_link(m_file.group(1).strip(), m_file.group(2))
            pending_urls.clear()
            pending_ecopy_label = None
            continue

        m_label = LINK_WITH_LABEL_PATTERN.search(line)
        if m_label:
            _add_link(m_label.group(1).strip(), m_label.group(2))
            pending_urls.clear()
            pending_ecopy_label = None
            continue

        m_label_2 = LINK_WITH_LABEL_PATTERN_2.search(line)
        if m_label_2:
            _add_link(m_label_2.group(1).strip(), m_label_2.group(2))
            pending_urls.clear()
            pending_ecopy_label = None
            continue

        m_rev = LINK_URL_THEN_FILENAME.search(line)
        if m_rev:
            _add_link(m_rev.group(2).strip(), m_rev.group(1))
            pending_urls.clear()
            pending_ecopy_label = None
            continue

        if ".pdf" in line and "http" not in line:
            line = re.sub(r"^.*?[•\-]\s*", "", line).strip()

        m_bare = BARE_FILENAME_PATTERN.match(line)
        if m_bare:
            fname = m_bare.group(1).strip()
            if pending_urls:
                for u in pending_urls:
                    _add_link(fname, u)
                pending_urls.clear()
            else:
                _add_link(fname, None)
            pending_ecopy_label = None
            continue

        only_files = _find_filenames_in_text(line)
        if only_files and _is_effectively_only_filenames(original_line, only_files):
            if pending_urls:
                for u in pending_urls:
                    _add_link(only_files[0], u)
                pending_urls.clear()
                for f in only_files[1:]:
                    _add_link(f, None)
            else:
                for f in only_files:
                    _add_link(f, None)
            pending_ecopy_label = None
            continue

        fnames = _find_filenames_in_text(line)
        if fnames:
            if pending_urls:
                for u in pending_urls:
                    _add_link(fnames[0], u)
                pending_urls.clear()
                for f in fnames[1:]:
                    _add_link(f, None)
            else:
                for f in fnames:
                    _add_link(f, None)

            if _is_effectively_only_filenames(original_line, fnames):
                pending_ecopy_label = None
                continue

            compact = re.sub(r"\s+", " ", line.replace("•", " ")).strip().lower()
            if len(fnames) == 1:
                f0 = fnames[0].lower()
                if compact == f0 or compact.endswith(f0) or len(compact) <= len(f0) + 5:
                    pending_ecopy_label = None
                    continue

            text_lines.append(original_line)
            continue

        text_lines.append(original_line)

    if pending_urls:
        for u in pending_urls:
            _add_link(u, u)  
        pending_urls.clear()

    return "\n".join(text_lines), links


def _display_name_for_link(name: str) -> str:

    if not name:
        return name
    t = _cut_to_ext(name).strip()
    if t.lower().endswith(".zip"):
        z = _zip_tail_key(t)
        if z:
            return z
    return t


def _lookup_attachment_url(
    attachment_urls: Dict[str, Any],
    filename: str,
) -> Optional[str]:

    if not attachment_urls or not filename:
        return None

    def _strip_invis(s: str) -> str:
        return (
            (s or "")
            .replace("\u00ad", "")  
            .replace("\ufeff", "")  
            .replace("\u200b", "")  
            .replace("\u200c", "")  
            .replace("\u200d", "")  
        )

    def _canon_zip(s: str) -> str:

        t = _strip_invis(s)
        t = _cut_to_ext(t)
        t = t.replace("\xa0", " ")
        t = re.sub(r"\s+", " ", t).strip().lower()

        t = re.sub(r"\s*\.\s*zip$", ".zip", t, flags=re.IGNORECASE)

        if not t.endswith(".zip"):
            return ""

        t = re.sub(r"(?<=[a-z0-9])[а-яё](?=[a-z0-9])", "", t, flags=re.IGNORECASE)
        t = re.sub(r"(?<=[a-z0-9])[а-яё](?=\.zip$)", "", t, flags=re.IGNORECASE)

        m = re.search(r"([a-zа-яё0-9_-]{1,80})\.zip$", t, flags=re.IGNORECASE)
        if not m:
            return ""

        return m.group(1) + ".zip"

    raw = _strip_invis(_cut_to_ext(filename)).strip()

    k_space = normalize_filename(raw)                
    k_ingest = _norm_fname_like_ingest(raw)           
    k_space_to_ingest = _norm_fname_like_ingest(k_space)
    k_simple = k_space.replace(" ", "_")

    for k in (k_space, k_ingest, k_space_to_ingest, k_simple):
        href = _pick_href(attachment_urls.get(k))
        if href:
            return href

    zip_key = _canon_zip(raw)
    if zip_key:
        for k in (
            zip_key,
            normalize_filename(zip_key),
            _norm_fname_like_ingest(zip_key),
            zip_key.replace(" ", ""),
        ):
            href = _pick_href(attachment_urls.get(k))
            if href:
                return href

        for k, v in attachment_urls.items():
            if not isinstance(k, str) or not k:
                continue
            if _canon_zip(k) == zip_key:
                href = _pick_href(v)
                if href:
                    return href

    for key in (k_space, k_ingest):
        if not key:
            continue
        for k, v in attachment_urls.items():
            if not isinstance(k, str) or not k:
                continue
            if k == key:
                continue
            if (k in key) or (key in k):
                href = _pick_href(v)
                if href:
                    return href

    return None

def _try_parse_section10_json(value: str) -> Optional[List[dict]]:
    if not value:
        return None

    s = value.strip()
    if not (s.startswith("[") or s.startswith("{")):
        return None

    try:
        obj = json.loads(s)
    except Exception:
        return None

    if isinstance(obj, dict):
        for key in ("rows", "items", "data"):
            if isinstance(obj.get(key), list):
                obj = obj[key]
                break

    if not isinstance(obj, list) or not obj:
        return None

    first = obj[0]
    if not isinstance(first, dict):
        return None

    needed = {"confirm_doc", "ecopy_text", "ecopy_link", "pdf_name"}
    if not (needed & set(first.keys())):
        return None

    return obj


def _write_section10_block(
    ws,
    start_row: int,
    col_idx: int,
    rows: List[dict],
) -> int:
    used = 0

    for item in rows:
        confirm = (item.get("confirm_doc") or "").strip()
        ecopy_text = (item.get("ecopy_text") or "").strip()
        link = (item.get("ecopy_link") or "").strip()
        pdf_name = (item.get("pdf_name") or "").strip()

        if not pdf_name and ecopy_text:
            fnames = _find_filenames_in_text(ecopy_text)
            if fnames:
                pdf_name = fnames[0].strip()

        if ecopy_text:
            _, parsed_links = split_text_and_links(ecopy_text)
            if parsed_links:
                if not pdf_name:
                    pdf_name = (parsed_links[0][0] or "").strip()
                if not link and parsed_links[0][1]:
                    link = parsed_links[0][1].strip()

        if not pdf_name:
            pdf_name = "Файл"

        c1 = ws.cell(row=start_row + used, column=col_idx, value=confirm)
        c1.alignment = Alignment(wrap_text=True, vertical="top")

        c2 = ws.cell(row=start_row + used + 1, column=col_idx, value=pdf_name)
        c2.alignment = Alignment(wrap_text=True, vertical="top")

        if link:
            c2.hyperlink = link
            c2.font = Font(color="0000FF", underline="single")

        used += 2

    return max(used, 1)

NUM_ITEM_RE = re.compile(r"(?m)^\s*(\d{1,3})\)\s*")

def split_numbered_items(value: str) -> list[str]:
    if not value:
        return []

    s = value.replace("\r\n", "\n").replace("\r", "\n").strip()

    if not NUM_ITEM_RE.search(s):
        return []

    parts = NUM_ITEM_RE.split(s)
    if len(parts) < 3:
        return []

    items: list[str] = []
    for i in range(1, len(parts), 2):
        body = parts[i + 1] if i + 1 < len(parts) else ""
        body = (body or "").strip()

        if not body:
            continue

        items.append(body)

    return items


def write_value_with_dynamic_links(
    ws,
    start_row: int,
    col_idx: int,
    value: str,
    attachment_urls: dict[str, Any] | None = None,
    certificate_dates: Dict[str, str] | None = None,
    enable_cert_note: bool = False,
    digital_arts_note: bool = False,  
) -> int:
    numbered = split_numbered_items(value)
    if numbered:
        used_rows = 0
        for block in numbered:
            t, lks = split_text_and_links(block)


            if (not t.strip()) and lks:
                first = True
                for filename, url in lks:
                    c = ws.cell(row=start_row + used_rows, column=col_idx)
                    display = _display_name_for_link(filename)
                    c.value = display
                    c.alignment = Alignment(wrap_text=True, vertical="top")

                    final_url = url
                    if not final_url and attachment_urls:
                        final_url = _lookup_attachment_url(attachment_urls, filename)

                    if final_url:
                        c.hyperlink = final_url
                        c.font = Font(color="0000FF", underline="single")

                    used_rows += 1
                    first = False
                continue

            cell = ws.cell(row=start_row + used_rows, column=col_idx)
            cell.value = t
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            used_rows += 1

            for filename, url in lks:
                c = ws.cell(row=start_row + used_rows, column=col_idx)
                display = _display_name_for_link(filename)
                c.value = display

                final_url = url
                if not final_url and attachment_urls:
                    final_url = _lookup_attachment_url(attachment_urls, filename)

                if final_url:
                    c.hyperlink = final_url
                    c.font = Font(color="0000FF", underline="single")

                used_rows += 1


        return max(used_rows, 1)
    
    text, links = split_text_and_links(value)

    rows10 = _try_parse_section10_json(value)
    if rows10:
        used_rows = _write_section10_block(ws, start_row, col_idx, rows10)
        return used_rows

    if digital_arts_note and links:
        has_verify = any((name or "").strip().lower() == "certificate verification" and url for name, url in links)
        if has_verify:
            note = "Сертификат от [пройдите по Certificate Verification]"
            if text:
                if note not in text:
                    text = f"{note}\n{text}"
            else:
                text = note


    print("\n=== CERT DEBUG: write_value_with_dynamic_links ===")
    print("enable_cert_note:", enable_cert_note)
    print("has certificate_dates:", bool(certificate_dates))
    print("certificate_dates size:", len(certificate_dates or {}))
    print("value preview:", repr((value or "")[:250]))
    print("text preview:", repr((text or "")[:250]))
    print("links count:", len(links))
    if links:
        for i, (fname, url) in enumerate(links[:15], start=1):
            print(f"  link[{i}] fname={repr(fname)} url={repr(url)} norm={repr(normalize_filename(fname))}")
    print("=== /CERT DEBUG ===")


    if enable_cert_note and certificate_dates and links:
        print("CERT DEBUG: trying to attach date...")
        for fname, _ in links:
            if not fname:
                continue
            if not fname.lower().endswith(".pdf"):
                print("CERT DEBUG: skip (not pdf):", repr(fname))
                continue

            key = normalize_filename(fname)
            d = certificate_dates.get(key)

            print("CERT DEBUG: lookup:", repr(fname), "-> key:", repr(key), "-> date:", d)

            if d:
                if text:
                    text = f"Сертификат от {d}\n{text}"
                else:
                    text = f"Сертификат от {d}"
                print("CERT DEBUG: date attached:", d)
                break
        else:
            print("CERT DEBUG: no matching pdf key found in certificate_dates")
    else:
        print("CERT DEBUG: date attach skipped because:",
            "enable_cert_note=", enable_cert_note,
            "certificate_dates=", bool(certificate_dates),
            "links=", bool(links))



    cell = ws.cell(row=start_row, column=col_idx)
    cell.value = text
    cell.alignment = Alignment(wrap_text=True, vertical="top")

    used_rows = 1

    for filename, url in links:
        r = start_row + used_rows
        c = ws.cell(row=r, column=col_idx)
        display = _display_name_for_link(filename)
        c.value = display

        final_url = url

        if not final_url and attachment_urls:
            final_url = _lookup_attachment_url(attachment_urls, filename)

        if final_url:
            c.hyperlink = final_url
            c.font = Font(color="0000FF", underline="single")

        print("LINK:", filename, "=>", final_url)
        used_rows += 1

    return used_rows



def read_supplier_headers(template_path: str) -> List[str]:
    wb = load_workbook(template_path)
    ws = wb.active
    suppliers: List[str] = []
    row_idx = 2
    col_idx = 3
    while True:
        value = ws.cell(row=row_idx, column=col_idx).value
        if value is None:
            if suppliers:
                break
            col_idx += 1
            if col_idx > ws.max_column:
                break
            continue
        suppliers.append(str(value).strip())
        col_idx += 1
    return suppliers


def read_supplier_values(template_path: str) -> List[SupplierValue]:
    wb = load_workbook(template_path)
    ws = wb.active

    headers = read_supplier_headers(template_path)
    col_start = 3
    supplier_map: Dict[str, SupplierValue] = {
        name: SupplierValue(supplier_name=name, values_by_code={}) for name in headers
    }

    for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
        code = row[0].value
        if not code:
            continue
        code = str(code).strip()
        for idx, name in enumerate(headers):
            cell = row[col_start - 1 + idx]
            if cell.value:
                supplier_map[name].values_by_code[code] = str(cell.value).strip()

    return list(supplier_map.values())


def read_section_titles(template_path: str) -> Dict[str, str]:
    wb = load_workbook(template_path)
    ws = wb.active
    mapping: Dict[str, str] = {}

    for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
        code, title = row[0].value, row[1].value
        if code and title:
            mapping[str(code).strip()] = str(title).strip()

    return mapping

def write_top_meta_block(ws, meta: Dict[str, Any], start_col: int = 2) -> None:
    ws.merge_cells(start_row=2, start_column=start_col, end_row=2, end_column=start_col)
    ws.cell(row=2, column=start_col + 1).value = (
        "После доработки Чек-лист по рассмотрению документов от потенциальных Поставщиков"
    )
    ws.cell(row=2, column=start_col).font = Font(bold=True, color="008000")
    ws.cell(row=2, column=start_col).alignment = Alignment(vertical="center", wrap_text=True)

    rows = [
        (3, "№ Открытого тендера", meta.get("tender_number")),
        (4, "Наименование Открытого тендера", meta.get("tender_name")),
        (5, "№ лота", meta.get("lot_number")),
        (6, "Сумма объявления", meta.get("announcement_sum")),
        (7, "Сумма обеспечения 1%", meta.get("guarantee_sum")),
        (8, "Крайний срок рассмотрения", meta.get("deadline")),
    ]

    for r, label, val in rows:
        ws.cell(row=r, column=start_col, value=label).font = Font(bold=True)
        c = ws.cell(row=r, column=start_col + 1, value="" if val is None else val)
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left")

    ws.row_dimensions[2].height = 30
 
    ws.column_dimensions[get_column_letter(start_col)].width = 38   
    ws.column_dimensions[get_column_letter(start_col + 1)].width = 55 


def _iter_sections_with_numbering(sections: List[Section]):
    def _walk(sec: Section, gen_code: str):
        yield sec, gen_code
        if sec.children:
            for idx, child in enumerate(sec.children, start=1):
                child_code = f"{gen_code}.{idx}"
                yield from _walk(child, child_code)

    for section in sections:
        yield from _walk(section, str(section.code))


def _is_4_subsection(code: str) -> bool:
    return bool(re.fullmatch(r"4\.\d+", (code or "").strip()))


def export_checklist_xlsx(
    checklist: Checklist,
    path: str,
    supplier_headers: Optional[List[str]] = None,
    embed_images: bool = False,
    attachments_log: Optional[List[Attachment]] = None,
    attachment_url_map: Optional[Dict[str, Any]] = None,
    top_meta: Optional[Dict[str, Any]] = None,
) -> Path:

    cert_dir = Path("retrieve date from certificates")
    enable_cert_note = cert_dir.exists() and cert_dir.is_dir()

    digital_arts_note = False

    if isinstance(attachment_url_map, dict):
        for k in attachment_url_map.keys():
            if not isinstance(k, str):
                continue
            nk = normalize_filename(k)
            if nk == "onelab.pdf":
                enable_cert_note = True
            if nk == "digital arts.pdf":
                digital_arts_note = True

    print("\n=== CERT DEBUG: after pre-flatten ONELAB check ===")
    print("enable_cert_note:", enable_cert_note)
    print("attachment_url_map is None:", attachment_url_map is None)
    print("attachment_url_map type:", type(attachment_url_map).__name__)
    if isinstance(attachment_url_map, dict):
        keys_preview = [str(x) for x in list(attachment_url_map.keys())[:15]]
        print("attachment_url_map keys preview:", keys_preview)
    print("=== /CERT DEBUG ===\n")

    if attachment_url_map is None:
        attachment_url_map = build_attachment_url_map(attachments_log)
    else:
        if attachment_url_map is not None:
            attachment_url_map = flatten_attachment_url_map(attachment_url_map)

        merged: Dict[str, Any] = dict(attachment_url_map or {})
        for k, v in (attachment_url_map or {}).items():
            if not isinstance(k, str) or not k:
                continue

            ks = normalize_filename(k)
            if ks and ks not in merged:
                merged[ks] = v

            ki = _norm_fname_like_ingest(k)
            if ki and ki not in merged:
                merged[ki] = v

        attachment_url_map = merged

    print("\n=== CERT DEBUG: after attachment_url_map build/merge ===")
    print("attachment_url_map type:", type(attachment_url_map).__name__)
    if isinstance(attachment_url_map, dict):
        has_onelab = any(
            isinstance(k, str) and normalize_filename(k) == "onelab.pdf"
            for k in attachment_url_map.keys()
        )
        print("has onelab.pdf key:", has_onelab)
        keys_preview = [str(x) for x in list(attachment_url_map.keys())[:20]]
        print("keys preview:", keys_preview)
    print("=== /CERT DEBUG ===\n")

    if not enable_cert_note and isinstance(attachment_url_map, dict):
        for k in attachment_url_map.keys():
            if isinstance(k, str) and normalize_filename(k) == "onelab.pdf":
                enable_cert_note = True
                break

    print("\n=== CERT DEBUG: after post-merge ONELAB check ===")
    print("enable_cert_note:", enable_cert_note)
    print("=== /CERT DEBUG ===\n")

    certificate_dates: Dict[str, str] = {}
    if enable_cert_note:
        certificate_dates = _build_certificate_date_map(cert_dir)

        print("\n=== CERT DEBUG: certificate_dates built ===")
        print("enable_cert_note:", enable_cert_note)
        print("cert dir exists:", Path("retrieve date from certificates").exists())
        print("certificate_dates size:", len(certificate_dates))
        if certificate_dates:
            sample = list(certificate_dates.items())[:20]
            print("certificate_dates sample (key -> date):")
            for k, v in sample:
                print("  ", repr(k), "=>", v)
        print("=== /CERT DEBUG ===\n")

    wb = Workbook()
    ws = wb.active
    ws.title = "лот"

    META_START_COL = 2  
    TABLE_START_ROW = 10
    TABLE_START_COL = 1  

    top_meta = top_meta or {}
    write_top_meta_block(ws, top_meta, start_col=META_START_COL)

    supplier_headers = supplier_headers or []
    supplier_count = len(supplier_headers)
    total_cols = 2 + supplier_count if supplier_count else 2

    r = TABLE_START_ROW
    c0 = TABLE_START_COL  

    if supplier_headers:
        ws.cell(row=r, column=c0,     value="№")
        ws.cell(row=r, column=c0 + 1, value="Перечень требований")
        ws.cell(row=r, column=c0 + 2, value="Потенциальные поставщики")
        for c in range(c0 + 3, c0 + 2 + supplier_count):
            ws.cell(row=r, column=c, value="")

        rr = r + 1
        ws.cell(row=rr, column=c0,     value="")
        ws.cell(row=rr, column=c0 + 1, value="")
        for i, name in enumerate(supplier_headers, start=c0 + 2):
            ws.cell(row=rr, column=i, value=name)

        current_row = TABLE_START_ROW + 2
    else:
        ws.cell(row=r, column=c0,     value="№")
        ws.cell(row=r, column=c0 + 1, value="Перечень требований")
        current_row = TABLE_START_ROW + 1


    flat_sections = _flatten_sections(checklist.sections)
    supplier_lookup: Dict[str, SupplierValue] = {
        sv.supplier_name: sv for sv in checklist.supplier_values
    }


    for section, generated_code in _iter_sections_with_numbering(checklist.sections):
        is_4_sub = _is_4_subsection(generated_code)
 
        code_col = c0

        if is_4_sub:
            ws.cell(row=current_row, column=code_col, value="")
        else:
            ws.cell(row=current_row, column=code_col, value=generated_code)

        ws.cell(row=current_row, column=c0 + 1, value=section.title)

        max_rows_used = 1

        if supplier_headers:
            col = c0 + 2  
            is_parent_section = bool(section.children)

            for header in supplier_headers:
                value = ""
                if not is_parent_section:
                    supplier_value = supplier_lookup.get(header, SupplierValue("", {}))
                    value = supplier_value.values_by_code.get(section.code, "")
                    if section.code == "10":
                        value = supplier_value.values_by_code.get("10_rows_json", "") or value

                rows_used = write_value_with_dynamic_links(
                    ws,
                    current_row,
                    col,
                    value,
                    attachment_urls=attachment_url_map,
                    certificate_dates=certificate_dates,
                    enable_cert_note=enable_cert_note,
                    digital_arts_note=digital_arts_note,
                )

                max_rows_used = max(max_rows_used, rows_used)
                col += 1

            if max_rows_used > 1:
                if not is_4_sub:
                    ws.merge_cells(
                        start_row=current_row,
                        start_column=code_col,
                        end_row=current_row + max_rows_used - 1,
                        end_column=code_col,
                    )

                ws.merge_cells(
                    start_row=current_row,
                    start_column=c0 + 1,
                    end_row=current_row + max_rows_used - 1,
                    end_column=c0 + 1,
                )

        if is_4_sub:
            for i in range(max_rows_used):
                ws.cell(row=current_row + i, column=c0, value=f"{generated_code}.{i+1}")

        current_row += max_rows_used

    widths = {TABLE_START_COL: 28, TABLE_START_COL + 1: 80}
    for idx in range(TABLE_START_COL + 2, TABLE_START_COL + total_cols):
        widths[idx] = 40
    _set_column_widths(ws, widths)

    ws.column_dimensions["A"].width = 15

    _apply_styles(
        ws,
        total_cols,
        supplier_count,
        bool(supplier_headers),
        header_start_row=TABLE_START_ROW,
        start_col=TABLE_START_COL,
    )

    output_path = Path(path)
    wb.save(output_path)
    return output_path
