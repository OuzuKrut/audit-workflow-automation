"""Uygulama boyunca kullanılan veri modelleri."""

from dataclasses import dataclass, field
from pathlib import Path


@dataclass(frozen=True)
class ExcelOccurrence:
    invoice_number: str
    sheet_name: str
    row_number: int
    reference: str = ""
    sort_value: str = ""
    excel_date: object = None
    expected_amount: object = None
    excel_invoice_number: str = ""
    account_name: str = ""
    description: str = ""
    matched_pdf_amount: str = ""


@dataclass
class ExcelScanResult:
    invoice_index: dict[str, list[ExcelOccurrence]]
    existing_references: set[str] = field(default_factory=set)
    amount_occurrences: list[ExcelOccurrence] = field(default_factory=list)
    invoice_number_index: dict[str, list[ExcelOccurrence]] = field(default_factory=dict)
    description_index: dict[str, list[ExcelOccurrence]] = field(default_factory=dict)
    fallback_index: dict[str, list[ExcelOccurrence]] = field(default_factory=dict)
    all_text_index: dict[str, list[ExcelOccurrence]] = field(default_factory=dict)
    reference_columns: dict[str, int] = field(default_factory=dict)
    reference_header_rows: dict[str, int] = field(default_factory=dict)
    reference_counts: dict[str, int] = field(default_factory=dict)


@dataclass(frozen=True)
class PdfRecord:
    path: Path
    invoice_number: str


@dataclass
class PlanItem:
    pdf: PdfRecord
    sheet: str = "-"
    old_reference: str = ""
    new_reference: str = ""
    status: str = ""
    detail: str = ""
    occurrences: list[ExcelOccurrence] = field(default_factory=list)
    excel_date: str = ""
    expected_pdf_number: str = ""
    pdf_filename_number: str = ""
    pdf_content_invoice_number: str = ""
    h_column_match: str = ""
    invoice_number_check: str = ""
    match_source: str = ""
    pdf_number_check: str = ""
    date_check: str = ""
    excel_amount: str = ""
    amount_check: str = ""
    found_pdf_amount: str = ""
    amount_detail: str = ""
    verification_status: str = ""
    suspicion_reasons: list[str] = field(default_factory=list)
    manual_decision: str = ""
    match_method: str = ""
    exact_match_candidate_count: int = 0
    amount_date_candidates: list[ExcelOccurrence] = field(default_factory=list)
    pdf_invoice_number: str = ""
    pdf_date: str = ""
    excel_invoice_number: str = ""
    excel_account_name: str = ""
    pdf_account_name: str = ""
    account_check: str = ""

    @property
    def excel_rows(self) -> str:
        if not self.occurrences:
            return ""
        sheets = {occurrence.sheet_name for occurrence in self.occurrences}
        if len(sheets) == 1:
            return ", ".join(str(occurrence.row_number) for occurrence in self.occurrences)
        return ", ".join(
            f"{occurrence.sheet_name}:{occurrence.row_number}" for occurrence in self.occurrences
        )

    @property
    def target_filename(self) -> str:
        return f"{self.new_reference}.pdf" if self.new_reference else ""

    @property
    def target_path(self) -> Path | None:
        return self.pdf.path.with_name(self.target_filename) if self.target_filename else None


@dataclass
class ExcelUnmatched:
    invoice_number: str
    sheet_name: str
    row_number: int
    status: str = "PDF'Sİ YOK"


@dataclass
class MatchingPlan:
    items: list[PlanItem]
    excel_without_pdf: list[ExcelUnmatched] = field(default_factory=list)
    used_references: set[str] = field(default_factory=set)
    reference_columns: dict[str, int] = field(default_factory=dict)
    reference_header_rows: dict[str, int] = field(default_factory=dict)
