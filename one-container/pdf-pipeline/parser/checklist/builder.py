from __future__ import annotations

from typing import List

from .models import Checklist, Section, LaborResource


SECTION_TITLES = {
    "1": "Лицензия/разрешительный документ",
    "2": "Сведения о квалификации",
    "3": "Сведения о наличии требуемых материальных ресурсов",
    "4": "Сведения о наличии требуемых трудовых ресурсов",
    "5": "Общие документы",
    "6": "Согласие поставщика",
    "7": "Сведения о субподрядчиках",
    "8": "Документы субподрядчиков",
    "9": "Техническая спецификация",
    "10": "Критерии расчета условных скидок",
}


def _labor_description(resource: LaborResource) -> str:
    parts = []
    if resource.quantity:
        parts.append(f"Количество: {resource.quantity}")
    if resource.experience:
        parts.append(f"Стаж: {resource.experience}")
    return "; ".join(parts) if parts else ""


def build_checklist(labor_resources: List[LaborResource]) -> Checklist:
    """Build base checklist tree with labor resources as nested 4.x items."""
    sections: List[Section] = []

    for code, title in SECTION_TITLES.items():
        section = Section(code=code, title=title)
        if code == "4":
            for idx, res in enumerate(labor_resources, start=1):
                child_code = f"4.{idx}"
                section.children.append(
                    Section(
                        code=child_code,
                        title=res.title,
                        description=_labor_description(res),
                        attachments=res.attachments,
                    )
                )
        sections.append(section)

    return Checklist(sections=sections)

