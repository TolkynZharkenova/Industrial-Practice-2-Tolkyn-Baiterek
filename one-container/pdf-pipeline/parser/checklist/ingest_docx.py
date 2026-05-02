from __future__ import annotations

from dataclasses import dataclass, field
from typing import List, Optional

from docx import Document

from .models import LaborResource


@dataclass
class TableMeta:
    """Lightweight description of tables found in DOCX."""

    index: int
    rows: int
    cols: int
    headers: List[str] = field(default_factory=list)


@dataclass
class DocxParseResult:
    """Parsed data extracted from DOCX."""

    labor_resources: List[LaborResource]
    tables_meta: List[TableMeta]


def _clean(text: str) -> str:
    return text.replace("\n", " ").strip()


def _table_headers(table) -> List[str]:
    if not table.rows:
        return []
    return [_clean(cell.text).lower() for cell in table.rows[0].cells]


def _find_labor_table(doc: Document) -> Optional[int]:
    """Try to locate labor resources table by header markers."""
    for idx, table in enumerate(doc.tables):
        header_text = " ".join(_table_headers(table))
        if "трудовых ресурсов" in header_text or "еңбек ресурстары" in header_text:
            return idx
    # fallback to known indexes from sample file
    for idx in (3, 8):
        if idx < len(doc.tables):
            return idx
    return None


def _parse_labor_resources_table(table) -> List[LaborResource]:
    resources: List[LaborResource] = []
    rows = list(table.rows)
    if len(rows) <= 1:
        return resources

    for row in rows[1:]:
        cells = [_clean(cell.text) for cell in row.cells]
        if not cells:
            continue
        # Expected columns: № | Наименование | Количество | Стаж
        title = cells[1] if len(cells) > 1 else ""
        quantity = cells[2] if len(cells) > 2 else ""
        experience = cells[3] if len(cells) > 3 else ""
        if not title:
            continue
        resources.append(
            LaborResource(
                title=title,
                quantity=quantity or None,
                experience=experience or None,
            )
        )
    return resources


def parse_docx(path: str) -> DocxParseResult:
    """Parse DOCX and extract labor resources plus table metadata."""
    doc = Document(path)

    tables_meta: List[TableMeta] = []
    for idx, table in enumerate(doc.tables):
        tables_meta.append(
            TableMeta(
                index=idx,
                rows=len(table.rows),
                cols=len(table.columns) if table.columns else 0,
                headers=_table_headers(table),
            )
        )

    labor_idx = _find_labor_table(doc)
    labor_resources: List[LaborResource] = []
    if labor_idx is not None and labor_idx < len(doc.tables):
        labor_resources = _parse_labor_resources_table(doc.tables[labor_idx])

    return DocxParseResult(labor_resources=labor_resources, tables_meta=tables_meta)

