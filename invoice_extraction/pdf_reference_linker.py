"""Link Excel reference cells to local PDF files by filename."""
from __future__ import annotations

from copy import copy
from dataclasses import dataclass
import os
from pathlib import Path
import re
import tempfile
import warnings
import zipfile
from typing import Iterable, Mapping, Optional
from urllib.parse import unquote, urlsplit

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.workbook.workbook import Workbook


class ReferenceLinkError(ValueError):
    """A workbook or folder cannot be safely processed for PDF links."""


class ReferenceColumnNotFoundError(ReferenceLinkError):
    """No cell headed Referans was found in the workbook."""


class UnsupportedWorkbookError(ReferenceLinkError):
    """The workbook contains package features that openpyxl may discard."""


@dataclass(frozen=True)
class LinkResult:
    linked_cells: int
    output_path: Path


def normalize_reference(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip().casefold()


def _path_key(value: str | Path) -> str:
    return os.path.normcase(os.path.normpath(str(value))).casefold()


def _index_paths(paths: Iterable[Path], root: Optional[Path] = None) -> dict[str, Path]:
    candidates = [Path(path).resolve() for path in paths if Path(path).is_file() and Path(path).suffix.casefold() == ".pdf"]
    if root is not None:
        root = root.resolve()
        candidates.sort(
            key=lambda path: (
                0 if path.parent == root else 1,
                path.relative_to(root).as_posix().casefold(),
                path.relative_to(root).as_posix(),
            )
        )
    else:
        candidates.sort(key=lambda path: (str(path).casefold(), str(path)))
    index: dict[str, Path] = {}
    for path in candidates:
        index.setdefault(normalize_reference(path.stem), path)
    return index


def scan_pdf_directory(pdf_folder: str | Path) -> dict[str, Path]:
    """Walk one folder tree once and index PDF paths by trimmed, casefolded stem."""
    root = Path(pdf_folder).expanduser().resolve()
    if not root.is_dir():
        raise ReferenceLinkError(f"PDF klasörü bulunamadı: {root}")

    def raise_walk_error(error: OSError) -> None:
        raise error

    files: list[Path] = []
    for current, directories, filenames in os.walk(root, topdown=True, onerror=raise_walk_error):
        directories.sort(key=str.casefold)
        for filename in filenames:
            if Path(filename).suffix.casefold() == ".pdf":
                files.append(Path(current) / filename)
    return _index_paths(files, root=root)


def build_pdf_index_from_paths(pdf_paths: Iterable[str | Path]) -> dict[str, Path]:
    """Index explicitly selected source PDFs for the PDF-to-Excel workflow."""
    return _index_paths((Path(path) for path in pdf_paths))


def find_reference_columns(workbook: Workbook) -> list[tuple[object, int, int]]:
    """Find every cell whose exact heading is Referans, across all worksheets."""
    matches: list[tuple[object, int, int]] = []
    for worksheet in workbook.worksheets:
        cells = getattr(worksheet, "_cells", {}).values()
        for cell in sorted(cells, key=lambda item: (item.row, item.column)):
            if isinstance(cell.value, str) and cell.value.strip().casefold() == "referans":
                matches.append((worksheet, cell.row, cell.column))
    if not matches:
        raise ReferenceColumnNotFoundError("Excel dosyasında 'Referans' başlığı bulunamadı.")
    return matches


def _expected_path_from_hyperlink(target: str) -> str:
    if target.casefold().startswith("file:"):
        parsed = urlsplit(target)
        path = unquote(parsed.path)
        if parsed.netloc:
            path = f"//{parsed.netloc}{path}"
        if os.name == "nt" and re.match(r"^/[A-Za-z]:/", path):
            path = path[1:]
    else:
        path = unquote(target)
    return _path_key(path)


def _same_target(cell, pdf_path: Path) -> bool:
    hyperlink = cell.hyperlink
    target = getattr(hyperlink, "target", None) if hyperlink else None
    return bool(target) and _expected_path_from_hyperlink(target) == _path_key(pdf_path.resolve())


def _set_hyperlink_style(cell) -> None:
    font = copy(cell.font)
    font.color = "FF0000FF"
    font.underline = "single"
    cell.font = font


def apply_reference_links(
    workbook: Workbook,
    pdf_index: Mapping[str, Path],
    row_pdf_paths: Optional[Mapping[tuple[str, int], Path]] = None,
) -> int:
    """Update matched reference cells in an already-loaded workbook."""
    columns = find_reference_columns(workbook)
    linked = 0
    row_pdf_paths = row_pdf_paths or {}

    for worksheet, header_row, column in columns:
        for row in range(header_row + 1, worksheet.max_row + 1):
            cell = worksheet.cell(row=row, column=column)
            if isinstance(cell, MergedCell):
                continue
            key = normalize_reference(cell.value)
            if not key:
                continue

            pdf_path = row_pdf_paths.get((worksheet.title, row))
            if pdf_path is not None and normalize_reference(pdf_path.stem) != key:
                pdf_path = None
            if pdf_path is None:
                pdf_path = pdf_index.get(key)
            if pdf_path is None:
                continue

            pdf_path = Path(pdf_path).resolve()
            if not _same_target(cell, pdf_path):
                cell.hyperlink = pdf_path.as_uri()
            _set_hyperlink_style(cell)
            linked += 1
    return linked
_UNSUPPORTED_PART_MARKERS = (
    "xl/activex/", "xl/ctrlprops/", "xl/slicers/", "xl/timelines/",
    "xl/pivotcache/", "xl/pivottables/", "xl/model/", "xl/diagrams/",
    "xl/threadedcomments/", "xl/persons/", "xl/richdata/",
    "customxml/", "customui/",
)


def _check_package_support(source: Path) -> None:
    try:
        with zipfile.ZipFile(source) as archive:
            names = [name.replace("\\", "/").casefold() for name in archive.namelist()]
            unsupported = sorted({
                marker.rstrip("/")
                for marker in _UNSUPPORTED_PART_MARKERS
                if any(name.startswith(marker) for name in names)
            })
            if source.suffix.casefold() != ".xlsm" and any(name.endswith("vbaproject.bin") for name in names):
                unsupported.append("VBA macro project in a non-XLSM file")
            if any(name.endswith("vbaprojectsignature.bin") for name in names):
                unsupported.append("digitally signed VBA project")
            for name in names:
                if name.startswith("xl/drawings/drawing") and name.endswith(".xml"):
                    data = archive.read(name)
                    if re.search(rb"<(?:[A-Za-z0-9_]+:)?(?:sp|grpSp)(?:\s|>)", data):
                        unsupported.append("Excel drawing shapes")
                        break
            if unsupported:
                details = ", ".join(sorted(set(unsupported)))
                raise UnsupportedWorkbookError(
                    "Bu çalışma kitabı openpyxl'nin güvenle koruyamayabileceği özellikler içeriyor "
                    f"({details}). Kaynak dosyaya dokunulmadı."
                )
    except zipfile.BadZipFile as error:
        raise ReferenceLinkError("Seçilen dosya geçerli bir Excel çalışma kitabı değil.") from error


def _lossy_warnings(caught) -> list[str]:
    messages = []
    for item in caught:
        message = str(item.message)
        lowered = message.casefold()
        if "not supported" in lowered and ("removed" in lowered or "will be removed" in lowered):
            messages.append(message)
    return messages


def _close_workbook(workbook: Workbook) -> None:
    workbook.close()
    vba_archive = getattr(workbook, "vba_archive", None)
    if vba_archive is not None:
        vba_archive.close()

def _load_supported_workbook(source: Path) -> Workbook:
    if source.suffix.casefold() not in {".xlsx", ".xlsm"}:
        raise ReferenceLinkError("Yalnızca .xlsx ve .xlsm dosyaları desteklenir.")
    _check_package_support(source)
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        workbook = load_workbook(
            source,
            data_only=False,
            keep_vba=source.suffix.casefold() == ".xlsm",
            keep_links=True,
            read_only=False,
        )
    lossy = _lossy_warnings(caught)
    if lossy:
        _close_workbook(workbook)
        raise UnsupportedWorkbookError(
            "openpyxl bu çalışma kitabındaki bir özelliği koruyamayabilir: "
            + "; ".join(lossy)
            + ". Kaynak dosyaya dokunulmadı."
        )
    return workbook


def link_workbook_references(
    workbook_path: str | Path,
    pdf_folder: str | Path,
    output_path: str | Path | None = None,
) -> LinkResult:
    """Link matching Referans cells and save a separate XLSX/XLSM copy."""
    source = Path(workbook_path).expanduser().resolve()
    if not source.is_file():
        raise ReferenceLinkError(f"Excel dosyası bulunamadı: {source}")
    suffix = source.suffix.casefold()
    if suffix not in {".xlsx", ".xlsm"}:
        raise ReferenceLinkError("Yalnızca .xlsx ve .xlsm dosyaları desteklenir.")

    output = (
        Path(output_path).expanduser().resolve()
        if output_path is not None
        else source.with_name(f"{source.stem}_linkli{source.suffix}")
    )
    if _path_key(source) == _path_key(output):
        raise ReferenceLinkError("Kaynak dosyanın üzerine yazılmaz; farklı kaydetme konumu seçin.")
    if output.suffix.casefold() != suffix:
        raise ReferenceLinkError("Çıktı dosyasının uzantısı kaynak dosyayla aynı olmalıdır.")

    pdf_index = scan_pdf_directory(pdf_folder)
    workbook = _load_supported_workbook(source)
    temp_path: Optional[Path] = None
    try:
        linked = apply_reference_links(workbook, pdf_index)
        output.parent.mkdir(parents=True, exist_ok=True)
        handle, temporary_name = tempfile.mkstemp(
            prefix=f".{output.stem}.",
            suffix=output.suffix,
            dir=output.parent,
        )
        os.close(handle)
        temp_path = Path(temporary_name)

        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always")
            workbook.save(temp_path)
        lossy = _lossy_warnings(caught)
        if lossy:
            raise UnsupportedWorkbookError(
                "Kaydetme sırasında openpyxl koruyamayacağı bir özellik bildirdi: "
                + "; ".join(lossy)
                + ". Çıktı kaydedilmedi."
            )
        os.replace(temp_path, output)
        temp_path = None
        return LinkResult(linked_cells=linked, output_path=output)
    finally:
        _close_workbook(workbook)
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)