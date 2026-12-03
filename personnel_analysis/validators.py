"""Rapor verisi için bağımsız ve tekrar çalıştırılabilir kontroller."""

from __future__ import annotations

from collections import defaultdict

from models import ReportData, WarningItem


def validate_report(report: ReportData) -> list[WarningItem]:
    warnings: list[WarningItem] = []
    file_counts = defaultdict(lambda: [0, 0, 0])
    for control in report.file_controls:
        key = (control.year, control.month, control.branch)
        file_counts[key][0] += control.person_count
        file_counts[key][1] += control.entry_count
        file_counts[key][2] += control.exit_count
    summary = {(r["Yıl"], r["Ay"], r["Şube"]): r for r in report.to_summary_rows()}
    for key, values in file_counts.items():
        if key not in summary:
            warnings.append(WarningItem("TUTARSIZ TOPLAM", f"Dosya kontrolü için aylık özet satırı bulunamadı: {key}"))
            continue
        row = summary[key]
        expected = (row["Personel Sayısı"], row["İşe Giriş"], row["İşten Çıkış"])
        if tuple(values) != expected:
            warnings.append(WarningItem("TUTARSIZ TOPLAM", f"Dosya toplamları ile aylık özet uyuşmuyor: dosya={values}, özet={expected}"))
    return warnings
