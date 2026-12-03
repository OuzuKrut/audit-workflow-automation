"""Kontrollü APPLY, yedekleme, Excel yazma ve PDF taşıma işlemleri."""

from __future__ import annotations

import os
import shutil
import tempfile
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

from config import BACKUP_DIR, LOG_FILENAME
from matcher import find_reference_columns, scan_existing_pdf_references, used_mdt_numbers
from models import MatchingPlan, PlanItem


def _editable_workbook(path: Path):
    options = {"data_only": False}
    if path.suffix.lower() == ".xlsm":
        options["keep_vba"] = True
    return load_workbook(path, **options)


def _can_apply(item: PlanItem) -> bool:
    if not item.new_reference or item.manual_decision == "ATLA":
        return False
    if item.status == "MANUEL E\u015eLE\u015eME - HESAP ADI":
        return item.verification_status == "KULLANICI SE\u00c7T\u0130" and item.manual_decision == "SE\u00c7\u0130LD\u0130"
    if item.status not in {"E\u015eLE\u015eT\u0130", "MEVCUT REF", "KES\u0130N E\u015eLE\u015eME - TUTAR + TAR\u0130H"}:
        return False
    if (
        item.match_source in {"DOSYA ADI", "PDF İÇERİĞİ"}
        and item.occurrences
        and item.pdf_number_check == "DOĞRULANDI"
        and item.date_check == "DOĞRULANDI"
    ):
        # Number + E date is sufficient regardless of amount/account diagnostics.
        return True
    if item.verification_status == "DO\u011eRULANDI":
        return True
    return item.verification_status == "\u015e\u00dcPHEL\u0130" and item.manual_decision == "ONAY"


def _planned_new_references(plan: MatchingPlan) -> dict[str, set[int]]:
    planned: dict[str, set[int]] = {}
    for item in plan.items:
        if not _can_apply(item) or not item.new_reference:
            continue
        parts = item.new_reference.rsplit(".MDT.", 1)
        if len(parts) == 2 and parts[1].isdigit():
            planned.setdefault(parts[0], set()).add(int(parts[1]))
    return planned


def _check_reference_maxima(plan: MatchingPlan, workbook) -> None:
    planned = _planned_new_references(plan)
    if not planned:
        return
    excel_refs: set[str] = set()
    for sheet_name in planned:
        if sheet_name not in workbook.sheetnames:
            raise RuntimeError(f"Apply durduruldu: '{sheet_name}' sheet'i Excel'de bulunamadı.")
        current_columns, _ = find_reference_columns(workbook, sheet_name)
        column = current_columns[sheet_name]
        if column != plan.reference_columns.get(sheet_name):
            raise RuntimeError(
                f"Apply durduruldu: {sheet_name} sheet'indeki Referans sütunu Dry Run'dan sonra değişti. "
                "Lütfen Dry Run'ı yeniden çalıştırın."
            )
        sheet = workbook[sheet_name]
        for row in range(1, sheet.max_row + 1):
            value = sheet.cell(row, column).value
            if value is not None:
                excel_refs.add(str(value).strip())
    pdf_refs = scan_existing_pdf_references(
        next((item.pdf.path.parent for item in plan.items if item.pdf.path.parent.exists()), Path.cwd())
    )
    excel_maxima = used_mdt_numbers(excel_refs)
    pdf_maxima = used_mdt_numbers(pdf_refs)
    for sheet_name, numbers in planned.items():
        maximum = max(
            max(excel_maxima.get(sheet_name, []), default=0),
            max(pdf_maxima.get(sheet_name, []), default=0),
        )
        conflicting = min((number for number in numbers if number <= maximum), default=None)
        if conflicting is not None:
            raise RuntimeError(
                f"Apply durduruldu: {sheet_name}.MDT.{conflicting:03d} artık güvenli değil. "
                f"Güncel en yüksek MDT: {maximum:03d}. Lütfen Dry Run'ı yeniden çalıştırın."
            )



def create_backup(workbook_path: Path) -> Path:
    workbook_path = Path(workbook_path)
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate = BACKUP_DIR / f"{workbook_path.stem}_BACKUP_{timestamp}{workbook_path.suffix}"
    counter = 2
    while candidate.exists():
        candidate = BACKUP_DIR / f"{workbook_path.stem}_BACKUP_{timestamp}_{counter}{workbook_path.suffix}"
        counter += 1
    shutil.copy2(workbook_path, candidate)
    return candidate


def apply_excel_changes(workbook_path: Path, plan: MatchingPlan) -> int:
    updates: dict[tuple[str, int], str] = {}
    for item in plan.items:
        if not _can_apply(item):
            continue
        for occurrence in item.occurrences:
            if not occurrence.reference:
                updates[(occurrence.sheet_name, occurrence.row_number)] = item.new_reference

    if not updates:
        return 0

    workbook_path = Path(workbook_path)
    workbook = _editable_workbook(workbook_path)
    temporary_name: str | None = None
    try:
        _check_reference_maxima(plan, workbook)
        for (sheet_name, row_number), reference in updates.items():
            column = plan.reference_columns[sheet_name]
            workbook[sheet_name].cell(row_number, column).value = reference

        fd, temporary_name = tempfile.mkstemp(
            prefix=f".{workbook_path.stem}_apply_",
            suffix=workbook_path.suffix,
            dir=workbook_path.parent,
        )
        os.close(fd)
        workbook.save(temporary_name)
        workbook.close()
        os.replace(temporary_name, workbook_path)
        temporary_name = None
    finally:
        try:
            workbook.close()
        except Exception:
            pass
        if temporary_name:
            Path(temporary_name).unlink(missing_ok=True)
    return len(updates)


def check_plan_reference_maxima(workbook_path: Path, plan: MatchingPlan) -> None:
    """Fail early before creating a backup if a planned reference is now occupied."""
    workbook = _editable_workbook(Path(workbook_path))
    try:
        _check_reference_maxima(plan, workbook)
    finally:
        workbook.close()


def rename_pdfs(plan: MatchingPlan) -> int:
    renamed = 0
    for item in plan.items:
        if not _can_apply(item) or item.target_path is None:
            continue
        source = item.pdf.path
        target = item.target_path
        if source.resolve() == target.resolve():
            item.status = "ZATEN UYGULANDI"
            item.detail = "PDF adı hedef adla aynı"
            continue
        if not source.exists():
            item.status = "KAYNAK DOSYA YOK"
            item.detail = f"Kaynak PDF bulunamadı: {source.name}"
            continue
        if target.exists():
            item.status = "DOSYA ADI ÇAKIŞMASI"
            item.detail = f"Hedef dosya zaten var: {target.name}"
            continue
        try:
            source.rename(target)
            item.status = "UYGULANDI"
            item.detail = "Excel güncellendi ve PDF yeniden adlandırıldı"
            renamed += 1
        except OSError as error:
            item.status = "YENİDEN ADLANDIRMA HATASI"
            item.detail = str(error)
    return renamed


def append_log(pdf_directory: Path, message: str) -> None:
    log_path = Path(pdf_directory) / LOG_FILENAME
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with log_path.open("a", encoding="utf-8") as log_file:
        log_file.write(f"[{timestamp}] {message}\n")
