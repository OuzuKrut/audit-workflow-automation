"""Text normalization and numeric conversion inside extracted cells."""
import re
import unicodedata
from decimal import Decimal, InvalidOperation


TRANSLATE = str.maketrans({"İ": "I", "ı": "i", "Ş": "S", "ş": "s", "Ğ": "G", "ğ": "g", "Ü": "U", "ü": "u", "Ö": "O", "ö": "o", "Ç": "C", "ç": "c"})


def normalize(text: str) -> str:
    text = unicodedata.normalize("NFKC", text).translate(TRANSLATE).upper()
    return re.sub(r"[^A-Z0-9]+", " ", text).strip()


def join_text(parts: list[str]) -> str:
    text = re.sub(r"\s+", " ", " ".join(parts).replace("\u00ad", "-")).strip()
    # These common Turkish words use glyphs missing from this PDF's ToUnicode map.
    # Repair only unambiguous, known sequences; leave any other source text intact.
    for broken, correct in (
        ("OF\ufffdS\ufffd", "OF\u0130S\u0130"),
        ("ANON\ufffdM", "ANON\u0130M"),
        ("\ufffd\ufffdRKET\ufffd", "\u015e\u0130RKET\u0130"),
        ("\ufffdR\ufffdNLER\ufffd", "\u00dcR\u00dcNLER\u0130"),
        ("L\ufffdM\ufffdTED", "L\u0130M\u0130TED"),
        ("y\ufffdll\ufffdk", "y\u0131ll\u0131k"),
    ):
        text = text.replace(broken, correct)
    return text


MONEY = re.compile(r"(?<!\d)([+-]?(?:\d{1,3}(?:[.,]\d{3})+|\d+)(?:[.,]\d{1,2})?)\s*([A-Za-zÇĞİÖŞÜçğıöşü]{2,8}|[₺€$])(?!\w)", re.UNICODE)


def parse_money(text: str) -> tuple[Decimal | None, str]:
    """Interpret the rightmost separator as decimal when 1–2 digits follow it."""
    match = MONEY.search(text.replace("\u00a0", " "))
    if not match:
        return None, ""
    raw, currency = match.groups()
    currency = {"₺": "TL", "€": "EUR", "$": "USD"}.get(currency, currency.upper())
    if "," in raw and "." in raw:
        decimal_sep = "," if raw.rfind(",") > raw.rfind(".") else "."
    elif "," in raw:
        decimal_sep = "," if len(raw.rsplit(",", 1)[1]) <= 2 else ""
    elif "." in raw:
        decimal_sep = "." if len(raw.rsplit(".", 1)[1]) <= 2 else ""
    else:
        decimal_sep = ""
    if decimal_sep:
        whole, fractional = raw.rsplit(decimal_sep, 1)
        normalized = re.sub(r"[.,]", "", whole) + "." + fractional
    else:
        normalized = re.sub(r"[.,]", "", raw)
    try:
        return Decimal(normalized), currency
    except InvalidOperation:
        return None, currency
