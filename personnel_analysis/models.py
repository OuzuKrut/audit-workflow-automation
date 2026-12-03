"""Uygulamanın ortak veri modelleri."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date
from typing import Any


@dataclass
class WarningItem:
    warning_type: str
    reason: str
    source_pdf: str = ""
    page: int | None = None
    raw_value: str = ""
    severity: str = "UYARI"
    branch: str = ""


@dataclass
class PersonRecord:
    year: int | None
    month: int | None
    branch: str
    employer_title: str
    workplace_registration_no: str
    sgk_no: str
    first_name: str
    last_name: str
    maiden_name: str = ""
    wage: str = ""
    bonus: str = ""
    days: str = ""
    ucg: str = ""
    missing_days: str = ""
    entry_code: str = ""
    exit_code: str = ""
    icn: str = ""
    egn: str = ""
    occupation_code: str = ""
    entry_date: date | None = None
    exit_date: date | None = None
    document_type: str = ""
    nature: str = ""
    law: str = ""
    source_pdf: str = ""
    source_page: int = 0
    source_row: int = 0
    sno: str = ""
    control_status: str = "OK"
    raw_line: str = ""

    @property
    def full_name(self) -> str:
        return " ".join(p for p in (self.first_name, self.last_name) if p).strip()

    @property
    def has_entry(self) -> bool:
        return bool(self.entry_code and self.entry_code != "0")

    @property
    def has_exit(self) -> bool:
        return bool(self.exit_code and self.exit_code != "0")


@dataclass
class EventRecord:
    year: int | None
    month: int | None
    branch: str
    workplace_registration_no: str
    sgk_no: str
    full_name: str
    movement_type: str
    raw_date_code: str
    process_date: date | None
    document_type: str
    law: str
    source_pdf: str
    source_page: int
    source_row: int


@dataclass
class FileControl:
    file_name: str
    year: int | None
    month: int | None
    branch: str
    workplace_registration_no: str
    employer_title: str
    page_count: int
    person_count: int
    entry_count: int
    exit_count: int
    status: str
    warning_count: int
    file_hash: str = ""


@dataclass
class ReportData:
    records: list[PersonRecord] = field(default_factory=list)
    events: list[EventRecord] = field(default_factory=list)
    file_controls: list[FileControl] = field(default_factory=list)
    warnings: list[WarningItem] = field(default_factory=list)
    duplicate_hashes: list[str] = field(default_factory=list)

    def to_summary_rows(self) -> list[dict[str, Any]]:
        groups: dict[tuple[Any, ...], list[PersonRecord]] = {}
        for rec in self.records:
            key = (rec.year or "", rec.month or "", rec.branch)
            groups.setdefault(key, []).append(rec)
        rows: list[dict[str, Any]] = []
        for (year, month, branch), values in sorted(
            groups.items(), key=lambda item: (str(item[0][0]), int(item[0][1] or 0), item[0][2])
        ):
            unique = {r.sgk_no for r in values if r.sgk_no}
            rows.append(
                {
                    "Yıl": year,
                    "Ay": month,
                    "Şube": branch,
                    "Personel Sayısı": len(values),
                    "İşe Giriş": sum(r.has_entry for r in values),
                    "İşten Çıkış": sum(r.has_exit for r in values),
                    "Benzersiz Personel Sayısı": len(unique),
                }
            )
        return rows
