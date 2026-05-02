from __future__ import annotations

import argparse
import re
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Optional, Tuple
import json

import pdfplumber


TARGET_PHRASE_RE = re.compile(
    r"общая\s+сумма\s*,?\s*без\s+уч[её]та\s+налога\s+на\s+добавленную\s+стоимость",
    re.IGNORECASE,
)

AMOUNT_RE = re.compile(
    r"(?P<num>\d(?:[\s\u00A0\u202F]*\d){3,}(?:[.,]\d+)?)"
)


@dataclass
class PriceParseResult:
    value: Decimal
    page_index: int
    matched_text: str


def _norm_text(s: str) -> str:
    if not s:
        return ""
    s = s.replace("\u00A0", " ").replace("\u202F", " ").replace("\ufeff", "")
    s = re.sub(r"[ \t]+", " ", s)
    s = re.sub(r"\n{3,}", "\n\n", s)
    return s.strip()


def _to_decimal(num_raw: str) -> Optional[Decimal]:
    if not num_raw:
        return None
    s = num_raw.replace("\u00A0", " ").replace("\u202F", " ").strip()
    s = re.sub(r"\s+", "", s)  
    s = s.replace(",", ".")  
    try:
        return Decimal(s)
    except InvalidOperation:
        return None


def _find_in_text(page_text: str) -> Optional[Tuple[Decimal, str]]:
    t = _norm_text(page_text)

    m = TARGET_PHRASE_RE.search(t)
    if not m:
        return None

    tail = t[m.end():]
    tail = tail[:3000]

    cands = list(AMOUNT_RE.finditer(tail))
    if not cands:
        return None

    best = max(
        cands,
        key=lambda m: len(re.sub(r"\D", "", m.group("num")))
    )

    dec = _to_decimal(best.group("num"))
    if dec is None:
        return None

    ctx = tail[:200].replace("\n", " ")
    return dec, ctx


def _find_in_tables(pdf: pdfplumber.PDF) -> Optional[Tuple[Decimal, int, str]]:
    for pi, page in enumerate(pdf.pages):
        try:
            tables = page.extract_tables()
        except Exception:
            tables = []

        for tbl in tables or []:
            for row in tbl or []:
                cells = [c or "" for c in row]
                row_text = _norm_text(" ".join(cells))
                if not row_text:
                    continue

                if TARGET_PHRASE_RE.search(row_text):
                    nums = list(AMOUNT_RE.finditer(row_text))
                    if not nums:
                        continue

                    dec = _to_decimal(nums[-1].group("num"))
                    if dec is None:
                        continue

                    return dec, pi, row_text[:220]

    return None


def parse_total_amount(pdf_path: str | Path) -> PriceParseResult:
    pdf_path = Path(pdf_path)
    if not pdf_path.exists():
        raise FileNotFoundError(f"PDF not found: {pdf_path}")

    with pdfplumber.open(str(pdf_path)) as pdf:
        for pi, page in enumerate(pdf.pages):
            try:
                text = page.extract_text() or ""
            except Exception:
                text = ""

            found = _find_in_text(text)
            if found:
                dec, ctx = found
                return PriceParseResult(value=dec, page_index=pi, matched_text=ctx)
 
        tbl_found = _find_in_tables(pdf)
        if tbl_found:
            dec, pi, ctx = tbl_found
            return PriceParseResult(value=dec, page_index=pi, matched_text=ctx)

    raise ValueError(
        "Не удалось найти строку 'Общая сумма, без учета налога на добавленную стоимость' и сумму в PDF."
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Parse total amount (without VAT) from Appendix 9 PDF.")
    parser.add_argument("--pdf", required=True, help="Path to offer_appendix_9_*.pdf")
    parser.add_argument("--json", action="store_true", help="Print result as JSON")
    args = parser.parse_args()

    res = parse_total_amount(args.pdf)

    if args.json:
        data = {
            "pdf": Path(args.pdf).name,
            "page_index": res.page_index,
            "amount": float(res.value),
            "matched": res.matched_text,
        }
        print(json.dumps(data, ensure_ascii=False))
    else:
        print(float(res.value))


if __name__ == "__main__":
    main()