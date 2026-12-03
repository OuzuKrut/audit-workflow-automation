"""PDF sonuçlarını toplar, hareketleri üretir ve denetim kontrollerini çalıştırır."""

from __future__ import annotations

import hashlib
from collections import defaultdict
from pathlib import Path
from typing import Callable, Iterable

from models import EventRecord, FileControl, ReportData, WarningItem
from pdf_parser import load_config, parse_sgk_pdf


ProgressCallback = Callable[[int, int, str], None]


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def collect_pdf_paths(inputs: Iterable[str | Path]) -> list[Path]:
    result: list[Path] = []
    seen: set[str] = set()
    for item in inputs:
        path = Path(item)
        candidates = sorted(path.rglob("*.pdf")) if path.is_dir() else [path]
        for candidate in candidates:
            if not candidate.is_file():
                continue
            key = str(candidate.resolve()).casefold()
            if key not in seen:
                result.append(candidate)
                seen.add(key)
    return result


def analyze_pdfs(
    inputs: Iterable[str | Path],
    *,
    config_path: str | Path | None = None,
    ocr_enabled: bool = False,
    progress_callback: ProgressCallback | None = None,
) -> ReportData:
    config = load_config(Path(config_path) if config_path else None)
    paths = collect_pdf_paths(inputs)
    report = ReportData()
    seen_hashes: dict[str, Path] = {}
    total = len(paths)
    for index, path in enumerate(paths, start=1):
        if progress_callback:
            progress_callback(index - 1, total, f"Okunuyor: {path.name}")
        try:
            file_hash = sha256_file(path)
        except OSError as exc:
            report.warnings.append(WarningItem("DOSYA OKUMA HATASI", str(exc), path.name, severity="HATA"))
            continue
        if file_hash in seen_hashes:
            report.duplicate_hashes.append(file_hash)
            report.warnings.append(
                WarningItem(
                    "MÜKERRER PDF",
                    f"Dosya daha önce işlendi: {seen_hashes[file_hash].name}",
                    path.name,
                    raw_value=file_hash,
                    severity="UYARI",
                )
            )
            continue
        seen_hashes[file_hash] = path
        parsed = parse_sgk_pdf(path, config, ocr_enabled=ocr_enabled)
        report.records.extend(parsed.records)
        report.warnings.extend(parsed.warnings)
        for record in parsed.records:
            if record.has_entry:
                report.events.append(
                    EventRecord(
                        record.year,
                        record.month,
                        record.branch,
                        record.workplace_registration_no,
                        record.sgk_no,
                        record.full_name,
                        "GİRİŞ",
                        record.entry_code,
                        record.entry_date,
                        record.document_type,
                        record.law,
                        record.source_pdf,
                        record.source_page,
                        record.source_row,
                    )
                )
            if record.has_exit:
                report.events.append(
                    EventRecord(
                        record.year,
                        record.month,
                        record.branch,
                        record.workplace_registration_no,
                        record.sgk_no,
                        record.full_name,
                        "ÇIKIŞ",
                        record.exit_code,
                        record.exit_date,
                        record.document_type,
                        record.law,
                        record.source_pdf,
                        record.source_page,
                        record.source_row,
                    )
                )
        report.file_controls.append(
            FileControl(
                path.name,
                parsed.year,
                parsed.month,
                parsed.branch,
                parsed.workplace_registration_no,
                parsed.employer_title,
                parsed.page_count,
                len(parsed.records),
                sum(r.has_entry for r in parsed.records),
                sum(r.has_exit for r in parsed.records),
                "HATA" if any(w.severity == "HATA" for w in parsed.warnings) else ("UYARI" if parsed.warnings else "OK"),
                len(parsed.warnings),
                file_hash,
            )
        )
        if progress_callback:
            progress_callback(index, total, f"Tamamlandı: {path.name}")

    _add_duplicate_person_warnings(report)
    _add_registration_change_warnings(report)
    return report


def _add_duplicate_person_warnings(report: ReportData) -> None:
    groups: dict[tuple, list] = defaultdict(list)
    for record in report.records:
        if record.sgk_no:
            groups[(record.year, record.month, record.branch, record.sgk_no)].append(record)
    for key, records in groups.items():
        source_files = {r.source_pdf for r in records}
        if len(records) > 1 and len(source_files) > 1:
            report.warnings.append(
                WarningItem(
                    "MÜKERRER / ÇOKLU BELGE KAYDI",
                    "Aynı kişi aynı dönem ve şubede birden fazla belgede bulundu; ham kayıtlar korundu.",
                    ", ".join(sorted(source_files)),
                    raw_value=f"SGK={key[3]}",
                    branch=key[2],
                )
            )


def _add_registration_change_warnings(report: ReportData) -> None:
    by_branch: dict[str, set[str]] = defaultdict(set)
    for record in report.records:
        if record.workplace_registration_no:
            by_branch[record.branch].add(record.workplace_registration_no)
    for branch, registrations in by_branch.items():
        if len(registrations) > 1:
            report.warnings.append(
                WarningItem(
                    "İŞYERİ SİCİL DEĞİŞİKLİĞİ",
                    "Aynı şube adı altında birden fazla işyeri sicil numarası görüldü.",
                    raw_value=", ".join(sorted(registrations)),
                    branch=branch,
                )
            )
