"""SGK Ggün/Çgün kodlarını güvenli şekilde takvim tarihine çevirir."""

from __future__ import annotations

import calendar
import re
from dataclasses import dataclass
from datetime import date


@dataclass(frozen=True)
class DateParseResult:
    raw_value: str
    normalized_code: str
    value: date | None
    valid: bool
    warning: str = ""


def normalize_period(year: int | str | None, month: int | str | None) -> tuple[int | None, int | None]:
    try:
        y = int(str(year).strip())
        m = int(str(month).strip())
    except (TypeError, ValueError):
        return None, None
    if y < 1900 or y > 2200 or m < 1 or m > 12:
        return None, None
    return y, m


def parse_period(text: str) -> tuple[int | None, int | None]:
    """Metin içinde YYYY/MM, YYYY-MM veya Yıl-Ay çiftini arar."""
    patterns = (
        r"(?<!\d)(20\d{2})\s*[/.-]\s*(0?[1-9]|1[0-2])(?!\d)",
        r"(?:yıl|yil)\s*[-:]?\s*(20\d{2})\D+(?:ay)\s*[-:]?\s*(0?[1-9]|1[0-2])",
        r"(?<!\d)(20\d{2})\s+([0-9]{1,2})(?!\d)",
    )
    for pattern in patterns:
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if match:
            return normalize_period(match.group(1), match.group(2))
    return None, None


def normalize_day_month_code(raw_value: str | int | None) -> str:
    raw = "" if raw_value is None else str(raw_value).strip()
    if not raw:
        return ""
    if raw == "0":
        return "0"
    if not re.fullmatch(r"\d{1,4}", raw):
        return ""
    return raw.zfill(4)


def parse_day_month_code(
    raw_value: str | int | None,
    year: int | None,
    period_month: int | None,
) -> DateParseResult:
    raw = "" if raw_value is None else str(raw_value).strip()
    if not raw or raw == "0":
        return DateParseResult(raw, "0" if raw == "0" else "", None, True)
    normalized = normalize_day_month_code(raw)
    if not normalized:
        return DateParseResult(raw, "", None, False, "Tarih kodu yalnızca 1-4 basamaklı sayı olmalı.")
    if year is None or period_month is None:
        return DateParseResult(raw, normalized, None, False, "Belge dönemi bulunamadığı için tarih oluşturulamadı.")
    day = int(normalized[:2])
    code_month = int(normalized[2:])
    if code_month != period_month:
        return DateParseResult(
            raw,
            normalized,
            None,
            False,
            f"Tarih kodundaki ay ({code_month:02d}) belge dönemiyle ({period_month:02d}) uyuşmuyor.",
        )
    try:
        value = date(year, code_month, day)
    except ValueError:
        max_day = calendar.monthrange(year, code_month)[1] if 1 <= code_month <= 12 else 0
        return DateParseResult(
            raw,
            normalized,
            None,
            False,
            f"Geçersiz takvim tarihi: gün={day:02d}, ay={code_month:02d}; ayın son günü={max_day:02d}.",
        )
    return DateParseResult(raw, normalized, value, True)
