from __future__ import annotations

from dataclasses import dataclass, field
from typing import List, Optional, Dict


@dataclass
class Attachment:
    """Attachment or link mentioned in source documents."""

    name: str
    href: Optional[str] = None
    note: Optional[str] = None
    local_path: Optional[str] = None
    status: Optional[str] = None  


@dataclass
class SupplierInfo:
    name: Optional[str] = None
    supplier_id: Optional[str] = None  


@dataclass
class LaborResource:
    """Labor resource row extracted from DOCX."""

    title: str
    quantity: Optional[str] = None
    experience: Optional[str] = None
    attachments: List[Attachment] = field(default_factory=list)


@dataclass
class Section:
    """Checklist section (1–10) with optional nested items like 4.x."""

    code: str
    title: str
    description: Optional[str] = None
    attachments: List[Attachment] = field(default_factory=list)
    children: List["Section"] = field(default_factory=list)


@dataclass
class SupplierValue:
    """Value of a section for a specific supplier."""

    supplier_name: str
    supplier_id: Optional[str] = None
    values_by_code: Dict[str, str] = field(default_factory=dict)
    attachments_by_code: Dict[str, List[Attachment]] = field(default_factory=dict)


@dataclass
class Checklist:
    """Normalized checklist ready for export."""

    sections: List[Section]
    supplier_values: List[SupplierValue] = field(default_factory=list)

