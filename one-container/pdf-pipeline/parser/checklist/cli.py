from __future__ import annotations

import argparse
from pathlib import Path
from decimal import Decimal, ROUND_HALF_UP

from .builder import build_checklist
from .export import (
    export_checklist_xlsx,
    read_supplier_headers,
    read_supplier_values,
    read_section_titles,
)
from .ingest_docx import parse_docx
from .ingest_pdf import parse_pdf, download_attachments, load_local_attachments
from .ingest_pdf import dump_pdf_link_log
from .models import Attachment, SupplierValue
from .get_price import parse_total_amount


def load_all_pdfs(pdf_path: Path) -> list[Path]:
    if pdf_path.is_file():
        return [pdf_path]

    if pdf_path.is_dir():
        return sorted(
            p for p in pdf_path.iterdir()
            if p.is_file() and p.suffix.lower() == ".pdf"
        )

    return []


def infer_labor_code_from_text(text: str) -> str:
    t = (text or "").lower()
    if "linux" in t:
        return "4.1"
    if "project" in t or "менеджер" in t or "pmp" in t or "проектный" in t:
        return "4.2"
    if "информацион" in t or "безопас" in t or "infosec" in t:
        return "4.3"
    if "ai" in t or "genai" in t or "искусственн" in t:
        return "4.4"
    return "4"


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate checklist from DOCX/PDF.")
    parser.add_argument("--docx", required=True)
    parser.add_argument("--pdf", required=True, help="Path to a PDF file OR a directory with PDF appendices.")
    parser.add_argument("--out", default="checklist.xlsx")
    parser.add_argument("--template-xlsx", required=False)
    parser.add_argument("--download-attachments", action="store_true")
    parser.add_argument("--input-dir", default="input")
    parser.add_argument("--embed-images", action="store_true")
    parser.add_argument(
        "--price-pdf",
        required=False,
        help="Path to Appendix 9 PDF with announcement total amount",
    )
    args = parser.parse_args()

    docx_path = Path(args.docx)
    pdf_path = Path(args.pdf)
    price_pdf_path = Path(args.price_pdf) if args.price_pdf else None
    template_path = Path(args.template_xlsx) if args.template_xlsx else None

    docx_result = parse_docx(str(docx_path))
    print(f"[DOCX] labor resources found: {len(docx_result.labor_resources)}")

    pdf_files = load_all_pdfs(pdf_path)
    print(f"[PDF] found {len(pdf_files)} pdf file(s)")

    announcement_sum: Decimal | None = None
    guarantee_sum: Decimal | None = None

    if price_pdf_path and price_pdf_path.exists():
        try:
            price_res = parse_total_amount(price_pdf_path)

            announcement_sum = price_res.value.quantize(Decimal("1"), rounding=ROUND_HALF_UP)

            guarantee_sum = (announcement_sum * Decimal("0.01")).quantize(
                Decimal("1"), rounding=ROUND_HALF_UP
            )

            print(f"[PRICE] announcement_sum parsed: {announcement_sum}")
            print(f"[PRICE] guarantee_sum (1%) parsed: {guarantee_sum}")

        except Exception as e:
            print(f"[PRICE] failed to parse announcement_sum: {e}")

    supplier_headers: list[str] = []
    supplier_values: list[SupplierValue] = []
    all_attachments: list[Attachment] = []

    tender_number = None
    tender_name = None
    lot_number = None

    for pdf_file in pdf_files:
        print(f"[PDF] parsing: {pdf_file.name}")
        res = parse_pdf(str(pdf_file), guarantee_sum=guarantee_sum)

        if not tender_number and res.tender_number:
            tender_number = res.tender_number
        if not tender_name and res.tender_name:
            tender_name = res.tender_name
        if not lot_number and res.lot_number:
            lot_number = res.lot_number

        name = res.supplier.name
        bin_ = res.supplier.supplier_id

        if name and bin_:
            supplier_name = f"{bin_} {name}"
        else:
            supplier_name = name or bin_ or pdf_file.stem

        supplier_headers.append(supplier_name)

        sv = SupplierValue(
            supplier_name=supplier_name,
            supplier_id=bin_,
            values_by_code=res.section_values.copy(),
            attachments_by_code={},
        )

        if res.labor_rows:
            for row in res.labor_rows:
                text = " | ".join(cell for cell in row if cell).strip()
                if not text:
                    continue
                code = infer_labor_code_from_text(text)
                sv.values_by_code[code] = text

        supplier_values.append(sv)
        all_attachments.extend(res.attachments)

    dump_pdf_link_log("pdf_link_log.json")
    print("[DEBUG] pdf_link_log.json saved")

    if args.download_attachments and all_attachments:
        all_attachments = download_attachments(
            all_attachments,
            output_dir=args.input_dir,
            company_hint=None,
        )

    local_atts = load_local_attachments(args.input_dir)
    all_attachments.extend(local_atts)

    section_title_overrides: dict[str, str] = {}

    if template_path and template_path.exists():
        supplier_headers = read_supplier_headers(str(template_path))
        supplier_values = read_supplier_values(str(template_path))
        section_title_overrides = read_section_titles(str(template_path))

        print(
            f"[TEMPLATE] supplier headers: {len(supplier_headers)}; "
            f"supplier rows: {len(supplier_values)}; "
            f"title overrides: {len(section_title_overrides)}"
        )

    checklist = build_checklist(docx_result.labor_resources)
    checklist.supplier_values = supplier_values

    if section_title_overrides:
        for section in checklist.sections:
            if section.code in section_title_overrides:
                section.title = section_title_overrides[section.code]
            for child in section.children:
                if child.code in section_title_overrides:
                    child.title = section_title_overrides[child.code]

    top_meta = {
        "tender_number": tender_number,
        "tender_name": tender_name,
        "lot_number": lot_number,
        "announcement_sum": "" if announcement_sum is None else str(announcement_sum),
        "guarantee_sum": "" if guarantee_sum is None else str(guarantee_sum),
        "deadline": None,
    }

    output = export_checklist_xlsx(
        checklist,
        args.out,
        supplier_headers=supplier_headers,
        embed_images=args.embed_images,
        attachments_log=all_attachments,
        top_meta=top_meta,
    )

    print(f"[OK] Checklist written to: {output}")


if __name__ == "__main__":
    main()