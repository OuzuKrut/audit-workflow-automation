"""CLI ve masaüstü giriş noktası."""

from __future__ import annotations

import argparse
import sys

from aggregator import analyze_pdfs, collect_pdf_paths
from excel_exporter import export_report
from gui import run_gui
from validators import validate_report


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="SGK hizmet listelerinden denetlenebilir Excel raporu üretir.")
    parser.add_argument("--input", nargs="+", help="PDF dosyası veya PDF klasörü")
    parser.add_argument("--output", help="Excel çıktı klasörü")
    parser.add_argument("--ocr", action="store_true", help="Metin katmanı yoksa 140 DPI Türkçe OCR kullan")
    parser.add_argument("--gui", action="store_true", help="Masaüstü arayüzünü başlat")
    return parser


def cli(args: list[str] | None = None) -> int:
    parser = build_parser()
    options = parser.parse_args(args)
    if options.gui or not options.input:
        run_gui()
        return 0
    paths = collect_pdf_paths(options.input)
    if not paths:
        parser.error("PDF dosyası bulunamadı.")
    output_dir = options.output or "raporlar"
    def progress(done: int, total: int, message: str) -> None:
        print(f"[{done}/{total}] {message}")
    report = analyze_pdfs(paths, ocr_enabled=options.ocr, progress_callback=progress)
    report.warnings.extend(validate_report(report))
    target = export_report(report, output_dir)
    summary = report.to_summary_rows()
    print(f"Excel: {target}")
    print(f"PDF: {len(report.file_controls)}, kayıt: {len(report.records)}, hareket: {len(report.events)}, uyarı: {len(report.warnings)}")
    for row in summary:
        print(row)
    return 0 if not any(w.severity == "HATA" for w in report.warnings) else 2


if __name__ == "__main__":
    sys.exit(cli())
