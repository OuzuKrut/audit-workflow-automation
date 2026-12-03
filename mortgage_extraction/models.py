"""Extraction data structures shared by the reader, parser and writer."""
from dataclasses import dataclass, field


@dataclass(frozen=True)
class Word:
    x0: float
    y0: float
    x1: float
    y1: float
    text: str


@dataclass
class PageData:
    number: int
    width: float
    height: float
    words: list[Word]
    horizontal_rules: list[tuple[float, float, float]] = field(default_factory=list)
    vertical_rules: list[tuple[float, float, float]] = field(default_factory=list)
    grids: list["GridTable"] = field(default_factory=list)


@dataclass
class GridTable:
    bbox: tuple[float, float, float, float]
    rows: list[tuple[tuple[float, float, float, float], list[tuple[float, float, float, float] | None], list[str]]] = field(default_factory=list)


@dataclass
class Table:
    kind: str
    page: PageData
    title_y: float
    header_y: float
    data_y: float
    end_y: float
    anchors: dict[str, Word]
    boundaries: list[float]
    cell_boxes: dict[str, tuple[float, float, float, float]] = field(default_factory=dict)
    row_boxes: list[dict[str, tuple[float, float, float, float]]] = field(default_factory=list)


@dataclass(frozen=True)
class PropertyContext:
    zemin_type: str = ""
    property_id: str = ""
    province_district: str = ""
    institution: str = ""
    neighborhood: str = ""
    locality: str = ""
    volume_page: str = ""
    record_status: str = ""
    block_parcel: str = ""
    unit_quality: str = ""
    block_floor_entrance_unit: str = ""
    land_share: str = ""
    main_quality: str = ""


@dataclass
class MortgageRow:
    source_pdf: str
    page_no: int
    property_info: PropertyContext = field(default_factory=PropertyContext)
    creditor: str = ""
    joint: str = ""
    amount: object = None
    currency: str = ""
    interest: str = ""
    rank: str = ""
    duration: str = ""
    establishment: str = ""
    property: str = ""
    share: str = ""
    owner: str = ""
    owner_amount: object = None
    registration: str = ""
    cancellation: str = ""
    status: str = "Kontrol Gerekli"
    issues: list[str] = field(default_factory=list)


@dataclass
class Progress:
    file: str
    page: int
    total_pages: int
    found: int
    errors: int
    message: str = ""
