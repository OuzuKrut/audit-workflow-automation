"""Extract main property facts from adjacent label/value cells in the PDF text layer."""
from dataclasses import dataclass

from models import PageData, Word
from utils import join_text, normalize


# The three surface-area labels are boundaries only; they never become output fields.
LABELS = {
    "zemin_type": ("Zemin Tipi",),
    "property_id": ("Taşınmaz Kimlik No",),
    "province_district": ("İl/İlçe", "İl İlçe"),
    "institution": ("Kurum Adı",),
    "neighborhood": ("Mahalle/Köy Adı", "Mahalle Köy Adı"),
    "locality": ("Mevkii",),
    "volume_page": ("Cilt/Sayfa No", "Cilt Sayfa No"),
    "record_status": ("Kayıt Durum", "Kayıt Durumu"),
    "block_parcel": ("Ada/Parsel", "Ada Parsel"),
    "unit_quality": ("Bağımsız Bölüm Nitelik", "Bağımsız Bölüm Niteliği"),
    "block_floor_entrance_unit": ("Blok/Kat/Giriş/BBNo", "Blok Kat Giriş BB No"),
    "land_share": ("Arsa Payı/Payda", "Arsa Payı Payda"),
    "main_quality": ("Ana Taşınmaz Nitelik", "Ana Taşınmaz Niteliği"),
    None: ("AT Yüzölçüm(m2)", "AT Yüzölçümü(m2)",
           "Bağımsız Bölüm Brüt Yüzölçümü", "Bağımsız Bölüm Net Yüzölçümü"),
}


@dataclass(frozen=True)
class PropertyField:
    key: str
    value: str
    y: float
    x: float
    label_box: tuple[float, float, float, float]
    value_box: tuple[float, float, float, float] | None


@dataclass(frozen=True)
class _Label:
    key: str | None
    words: tuple[Word, ...]
    x0: float
    y0: float
    x1: float
    y1: float


def _tokens(page: PageData) -> list[tuple[str, Word, int]]:
    tokens = []
    for word in page.words:
        for index, token in enumerate(normalize(word.text).split()):
            tokens.append((token, word, index))
    return tokens


def _can_follow(previous: tuple[str, Word, int], current: tuple[str, Word, int],
                start: Word, tokens: list[tuple[str, Word, int]]) -> bool:
    _, prior_word, prior_index = previous
    _, word, index = current
    if word is prior_word:
        return index == prior_index + 1
    if abs(word.y0 - prior_word.y0) <= 3:
        if not -2 <= word.x0 - prior_word.x1 <= 55:
            return False
        # A label must use adjacent meaningful words: "1641 Ada - 1 Parsel"
        # is parcel data, while "Ada / Parsel" is a label.
        return not any(other_word is not prior_word and other_word is not word
                       and abs(other_word.y0 - word.y0) <= 3
                       and prior_word.x1 - 1 <= other_word.x0 < word.x0
                       for _, other_word, _ in tokens)
    # A label may wrap onto its next printed line at its own left edge.
    return 3 < word.y0 - prior_word.y0 <= 17 and abs(word.x0 - start.x0) <= 24


def _find_labels(page: PageData) -> list[_Label]:
    tokens = _tokens(page)
    labels: list[_Label] = []
    seen = set()
    for key, variants in LABELS.items():
        for variant in variants:
            expected = normalize(variant).split()
            for first in tokens:
                if first[0] != expected[0]:
                    continue
                chain = [first]
                for token in expected[1:]:
                    eligible = [candidate for candidate in tokens
                                if candidate[0] == token and _can_follow(chain[-1], candidate, first[1], tokens)]
                    if not eligible:
                        break
                    chain.append(min(eligible, key=lambda c: (abs(c[1].y0 - chain[-1][1].y0),
                                                               max(0.0, c[1].x0 - chain[-1][1].x1))))
                if len(chain) != len(expected):
                    continue
                words = tuple(dict.fromkeys(item[1] for item in chain))
                box = (min(w.x0 for w in words), min(w.y0 for w in words),
                       max(w.x1 for w in words), max(w.y1 for w in words))
                identity = (key, round(box[0], 1), round(box[1], 1))
                if identity not in seen:
                    seen.add(identity)
                    labels.append(_Label(key, words, *box))
    return sorted(labels, key=lambda label: (label.y0, label.x0))


def _value(page: PageData, label: _Label, labels: list[_Label]) -> tuple[str, tuple[float, float, float, float] | None]:
    # Adjacent left/right info tables are separated by the next label column.
    other_columns = [other.x0 for other in labels if other.x0 > label.x0 + 150]
    right = min(other_columns) - 4 if other_columns else page.width
    same_row = [other.x0 for other in labels
                if other is not label and other.x0 > label.x1 + 10 and abs(other.y0 - label.y0) <= 7]
    if same_row:
        right = min(right, min(same_row) - 4)
    next_rows = [other.y0 for other in labels
                 if other is not label and abs(other.x0 - label.x0) <= 90 and other.y0 > label.y1 + 3]
    bottom = min(label.y0 + 44, min(next_rows) - 2 if next_rows else page.height)
    label_words = {id(word) for item in labels for word in item.words}
    words = [word for word in page.words
             if label.y0 - 2 <= word.y0 < bottom and label.x1 + 1 <= word.x0 < right
             and id(word) not in label_words]
    words.sort(key=lambda word: (round(word.y0 / 3) * 3, word.x0))
    value = join_text([word.text for word in words]).lstrip(" :")
    if not words:
        return value, None
    return value, (min(w.x0 for w in words), min(w.y0 for w in words),
                   max(w.x1 for w in words), max(w.y1 for w in words))


def extract_property_fields(page: PageData) -> list[PropertyField]:
    labels = _find_labels(page)
    fields = []
    for label in labels:
        if label.key is None:
            continue
        value, value_box = _value(page, label, labels)
        if value:
            fields.append(PropertyField(label.key, value, label.y0, label.x0,
                                        (label.x0, label.y0, label.x1, label.y1), value_box))
    return sorted(fields, key=lambda field: (field.y, field.x))
