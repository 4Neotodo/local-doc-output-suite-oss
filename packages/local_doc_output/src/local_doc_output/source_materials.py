"""Business-neutral source material contracts and workbook serialization."""

from __future__ import annotations

import hashlib
import io
import json
import math
import re
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from decimal import Decimal
from pathlib import Path, PurePosixPath, PureWindowsPath
from xml.etree import ElementTree
from zipfile import ZipFile
import posixpath
import struct

from openpyxl import load_workbook
from openpyxl.cell.cell import Cell


class WorkbookSerializationError(ValueError):
    """A workbook could not be converted into neutral AI text material."""


CANONICAL_SOURCE_ROW_TOKEN_PREFIX = "source-row:v1:"


def _validate_source_name(source_name: object) -> str:
    if not isinstance(source_name, str):
        raise TypeError("source_name must be a string")
    if not source_name.strip():
        raise ValueError("source_name must not be empty or whitespace")
    if source_name != source_name.strip():
        raise ValueError("source_name must not have surrounding whitespace")
    if source_name in {".", ".."}:
        raise ValueError("source_name must be a single file name")
    if (
        PurePosixPath(source_name).name != source_name
        or PureWindowsPath(source_name).name != source_name
    ):
        raise ValueError("source_name must be a single file name")
    return source_name


def validate_source_name(source_name: object) -> str:
    """Validate and return one business-visible source file name."""

    return _validate_source_name(source_name)


def _validate_worksheet_name(worksheet_name: object) -> str:
    if not isinstance(worksheet_name, str):
        raise TypeError("worksheet_name must be a string")
    if not worksheet_name:
        raise ValueError("worksheet_name must not be empty")
    return worksheet_name


def _validate_physical_row(physical_row: object) -> int:
    if type(physical_row) is not int:
        raise TypeError("physical_row must be a non-boolean integer")
    if physical_row <= 0:
        raise ValueError("physical_row must be positive")
    return physical_row


@dataclass(frozen=True, slots=True)
class CanonicalSourceRow:
    """One business-neutral physical source-row identity."""

    source_name: str
    worksheet_name: str
    physical_row: int

    def __post_init__(self) -> None:
        _validate_source_name(self.source_name)
        _validate_worksheet_name(self.worksheet_name)
        _validate_physical_row(self.physical_row)


def canonical_source_row_token(
    source_name: str,
    worksheet_name: str,
    physical_row: int,
) -> str:
    """Return the unique v1 token for one physical workbook row."""

    identity = CanonicalSourceRow(
        source_name=source_name,
        worksheet_name=worksheet_name,
        physical_row=physical_row,
    )
    payload = json.dumps(
        {
            "source_name": identity.source_name,
            "worksheet_name": identity.worksheet_name,
            "physical_row": identity.physical_row,
        },
        ensure_ascii=False,
        separators=(",", ":"),
    )
    return f"{CANONICAL_SOURCE_ROW_TOKEN_PREFIX}{payload}"


def parse_canonical_source_row_token(token: object) -> CanonicalSourceRow:
    """Strictly parse a canonical v1 token and reject non-canonical spellings."""

    if not isinstance(token, str):
        raise TypeError("source-row token must be a string")
    if not token.startswith(CANONICAL_SOURCE_ROW_TOKEN_PREFIX):
        raise ValueError("source-row token has an unsupported prefix or version")
    payload_text = token[len(CANONICAL_SOURCE_ROW_TOKEN_PREFIX) :]
    try:
        payload = json.loads(payload_text)
    except json.JSONDecodeError as exc:
        raise ValueError("source-row token payload must be valid JSON") from exc
    if type(payload) is not dict:
        raise ValueError("source-row token payload must be a plain object")
    if set(payload) != {"source_name", "worksheet_name", "physical_row"}:
        raise ValueError("source-row token payload has invalid fields")
    identity = CanonicalSourceRow(
        source_name=payload["source_name"],
        worksheet_name=payload["worksheet_name"],
        physical_row=payload["physical_row"],
    )
    if token != canonical_source_row_token(
        identity.source_name,
        identity.worksheet_name,
        identity.physical_row,
    ):
        raise ValueError("source-row token is not in canonical form")
    return identity


# These limits bound optional visual evidence, not supported business volume.
MAX_AI_IMAGES = 16
MAX_AI_IMAGE_BYTES = 5 * 1024 * 1024
MAX_AI_TOTAL_IMAGE_BYTES = 32 * 1024 * 1024
MAX_AI_IMAGE_DIMENSION = 8192
MAX_AI_IMAGE_PIXELS = 16 * 1024 * 1024


@dataclass(frozen=True, slots=True)
class AIImageMaterial:
    """Actual immutable image bytes, anchored to one original input snapshot."""

    source_name: str
    source_sha256: str
    media_type: str
    data: bytes
    worksheet_name: str | None = None
    page_number: int = 1

    def __post_init__(self) -> None:
        _validate_source_name(self.source_name)
        if type(self.source_sha256) is not str or re.fullmatch(r"[0-9a-f]{64}", self.source_sha256) is None:
            raise ValueError("image source_sha256 must identify the original snapshot")
        if self.media_type not in {"image/png", "image/jpeg"}:
            raise ValueError("image media_type must be image/png or image/jpeg")
        if type(self.data) is not bytes or not 0 < len(self.data) <= MAX_AI_IMAGE_BYTES:
            raise ValueError("image data must be non-empty bounded bytes")
        if self.media_type == "image/png" and not self.data.startswith(b"\x89PNG\r\n\x1a\n"):
            raise ValueError("PNG image signature is invalid")
        if self.media_type == "image/jpeg" and not (self.data.startswith(b"\xff\xd8") and self.data.endswith(b"\xff\xd9")):
            raise ValueError("JPEG image signature is invalid")
        try:
            from PIL import Image
            with Image.open(io.BytesIO(self.data)) as decoded:
                expected_format = "PNG" if self.media_type == "image/png" else "JPEG"
                width, height = decoded.size
                if (decoded.format != expected_format or min(width, height) <= 0
                        or max(width, height) > MAX_AI_IMAGE_DIMENSION
                        or width * height > MAX_AI_IMAGE_PIXELS):
                    raise ValueError("image dimensions or decoded type are invalid")
                decoded.verify()
        except Exception as exc:
            raise ValueError("controlled image payload cannot be verified") from exc
        if self.worksheet_name is not None:
            _validate_worksheet_name(self.worksheet_name)
        if type(self.page_number) is not int or self.page_number <= 0:
            raise ValueError("image page_number must be a positive integer")

    @property
    def sha256(self) -> str:
        return hashlib.sha256(self.data).hexdigest()


def validate_ai_images(value: object) -> tuple[AIImageMaterial, ...]:
    if type(value) is not tuple or len(value) > MAX_AI_IMAGES:
        raise ValueError("images must be a bounded tuple")
    seen: set[tuple[str, str | None, int]] = set()
    total = 0
    for image in value:
        if type(image) is not AIImageMaterial:
            raise TypeError("images must contain AIImageMaterial instances")
        image.__post_init__()
        identity = (image.source_name, image.worksheet_name, image.page_number)
        if identity in seen:
            raise ValueError("duplicate image source/page identity")
        seen.add(identity)
        total += len(image.data)
    if total > MAX_AI_TOTAL_IMAGE_BYTES:
        raise ValueError("total image bytes exceed the controlled limit")
    return value


@dataclass(frozen=True, slots=True)
class AITextMaterial:
    """One immutable, named text material supplied to AI structuring."""

    source_name: str
    content: str
    images: tuple[AIImageMaterial, ...] = ()

    def __post_init__(self) -> None:
        _validate_source_name(self.source_name)
        if not isinstance(self.content, str):
            raise TypeError("content must be a string")
        if not self.content.strip():
            raise ValueError("content must not be empty or whitespace")
        for image in validate_ai_images(self.images):
            if image.source_name != self.source_name:
                raise ValueError("image source_name differs from its text material")


def validate_ai_text_materials(
    source_materials: object,
    *, enforce_request_image_limits: bool = True,
) -> tuple[AITextMaterial, ...]:
    """Validate the complete material tuple without adding business meaning."""

    if type(source_materials) is not tuple:
        raise TypeError("source_materials must be a tuple")
    if not source_materials:
        raise ValueError("source_materials must not be empty")

    validated: list[AITextMaterial] = []
    seen_names: set[str] = set()
    for index, material in enumerate(source_materials):
        if type(material) is not AITextMaterial:
            raise TypeError(
                f"source_materials[{index}] must be an AITextMaterial"
            )
        try:
            source_name = _validate_source_name(material.source_name)
        except (TypeError, ValueError) as exc:
            raise ValueError(
                f"source_materials[{index}].source_name is invalid: {exc}"
            ) from exc
        if not isinstance(material.content, str) or not material.content.strip():
            raise ValueError(
                f"source_materials[{index}].content must be a non-empty string"
            )
        if source_name in seen_names:
            raise ValueError(
                f"source_materials contains duplicate source_name "
                f"{source_name!r}"
            )
        material.__post_init__()
        seen_names.add(source_name)
        validated.append(material)
    if enforce_request_image_limits:
        validate_ai_images(tuple(image for material in validated for image in material.images))
    return tuple(validated)


def _json_string(value: str) -> str:
    return json.dumps(value, ensure_ascii=False)


def _cell_value_text(cell: Cell) -> tuple[str, str]:
    value = cell.value
    if cell.data_type == "f":
        if not isinstance(value, str):
            raise WorkbookSerializationError(
                f"formula cell {cell.coordinate} does not contain a string"
            )
        return "FORMULA", _json_string(value)
    if cell.data_type == "e":
        if not isinstance(value, str):
            raise WorkbookSerializationError(
                f"error cell {cell.coordinate} does not contain a string"
            )
        return "ERROR", _json_string(value)
    if isinstance(value, str):
        return "STRING", _json_string(value)
    if type(value) is bool:
        return "BOOLEAN", "true" if value else "false"
    if type(value) is int:
        return "INTEGER", str(value)
    if type(value) is float:
        if not math.isfinite(value):
            raise WorkbookSerializationError(
                f"cell {cell.coordinate} contains a non-finite number"
            )
        return "NUMBER", json.dumps(value, allow_nan=False)
    if isinstance(value, Decimal):
        if not value.is_finite():
            raise WorkbookSerializationError(
                f"cell {cell.coordinate} contains a non-finite decimal"
            )
        return "DECIMAL", format(value, "f")
    if isinstance(value, datetime):
        return "DATETIME", value.isoformat()
    if isinstance(value, date):
        return "DATE", value.isoformat()
    if isinstance(value, time):
        return "TIME", value.isoformat()
    if isinstance(value, timedelta):
        total_microseconds = (
            value.days * 86_400_000_000
            + value.seconds * 1_000_000
            + value.microseconds
        )
        return "DURATION_MICROSECONDS", str(total_microseconds)
    raise WorkbookSerializationError(
        f"cell {cell.coordinate} contains unsupported value type "
        f"{type(value).__name__}"
    )


def _formula_cell_text(
    formula_cell: Cell,
    cached_cell: Cell,
) -> str:
    formula_type, formula_text = _cell_value_text(formula_cell)
    if formula_type != "FORMULA":
        raise WorkbookSerializationError(
            f"cell {formula_cell.coordinate} is not a formula"
        )
    if cached_cell.value is None:
        return (
            f"{formula_cell.coordinate}\t{formula_type}\t{formula_text}"
            "\tCACHED_RESULT_MISSING"
        )
    cached_type, cached_text = _cell_value_text(cached_cell)
    if cached_type == "FORMULA":
        raise WorkbookSerializationError(
            f"cached result cell {cached_cell.coordinate} is still a formula"
        )
    return (
        f"{formula_cell.coordinate}\t{formula_type}\t{formula_text}"
        f"\tCACHED_{cached_type}\t{cached_text}"
    )


def _merged_range_sort_key(cell_range: object) -> tuple[int, int, int, int]:
    return (
        int(getattr(cell_range, "min_row")),
        int(getattr(cell_range, "min_col")),
        int(getattr(cell_range, "max_row")),
        int(getattr(cell_range, "max_col")),
    )


_CELL_COORDINATE = re.compile(r"([A-Z]{1,3})([1-9][0-9]{0,6})\Z")
_NUMERIC_TYPES = frozenset({"INTEGER", "NUMBER", "DECIMAL"})


def validate_cell_coordinate(value: object) -> tuple[int, int]:
    if type(value) is not str or (match := _CELL_COORDINATE.fullmatch(value)) is None:
        raise ValueError("cell coordinate must be canonical A1 notation")
    column = 0
    for character in match.group(1):
        column = column * 26 + ord(character) - ord("A") + 1
    row = int(match.group(2))
    if column > 16384 or row > 1048576:
        raise ValueError("cell coordinate is outside workbook bounds")
    return row, column


@dataclass(frozen=True, slots=True)
class WorkbookCellFact:
    source_name: str
    worksheet_name: str
    coordinate: str
    value_type: str
    value_text: str | None
    is_formula: bool = False
    formula_text: str | None = None

    def numeric_value(self) -> Decimal:
        if self.value_type not in _NUMERIC_TYPES or self.value_text is None:
            raise ValueError("source cell is not an original number or numeric formula cache")
        try:
            value = Decimal(self.value_text)
        except Exception as exc:
            raise ValueError("source numeric cell is invalid") from exc
        if not value.is_finite():
            raise ValueError("source numeric cell is not finite")
        return value


def workbook_cell_facts(material: AITextMaterial, *, allow_empty: bool = False) -> dict[tuple[str, str], WorkbookCellFact]:
    """Read neutral serializer records, never business labels or display formats."""
    if type(material) is not AITextMaterial:
        raise TypeError("material must be an AITextMaterial")
    lines = material.content.splitlines()
    if not lines or lines[0] != "WORKBOOK_SOURCE_BEGIN" or lines[-1] != "WORKBOOK_SOURCE_END":
        raise ValueError("original workbook cell material is required")
    if len(lines) < 3 or not lines[1].startswith("SOURCE_NAME "):
        raise ValueError("workbook source identity is missing")
    if json.loads(lines[1][len("SOURCE_NAME "):]) != material.source_name:
        raise ValueError("workbook source identity does not match material")
    if material.source_name.lower().endswith(".xls"):
        authority = [line for line in lines if line.startswith("ORIGINAL_BIFF8_NUMERIC_SHA256 ")]
        if len(authority) != 1 or re.fullmatch(r"ORIGINAL_BIFF8_NUMERIC_SHA256 [0-9a-f]{64}", authority[0]) is None:
            # A converted XLSX merely relabelled as XLS cannot certify original
            # numeric caches. Old neutral text APIs remain readable, but not
            # eligible as an original-XLS numerical oracle for this package.
            raise ValueError("original XLS numerical provenance is unavailable")
    facts: dict[tuple[str, str], WorkbookCellFact] = {}
    worksheet: str | None = None
    row: CanonicalSourceRow | None = None
    rows: set[tuple[str, int]] = set()
    for line in lines[2:-1]:
        if line.startswith("WORKSHEET_NAME "):
            worksheet = json.loads(line[len("WORKSHEET_NAME "):])
            _validate_worksheet_name(worksheet)
            row = None
        elif line.startswith("SOURCE_ROW_TOKEN "):
            row = parse_canonical_source_row_token(line[len("SOURCE_ROW_TOKEN "):])
            if row.source_name != material.source_name or row.worksheet_name != worksheet:
                raise ValueError("workbook source-row identity does not match worksheet")
            identity = (row.worksheet_name, row.physical_row)
            if identity in rows:
                raise ValueError("duplicate workbook source-row identity")
            rows.add(identity)
        elif line == "SOURCE_ROW_END" or line.startswith("WORKSHEET_END "):
            row = None
        elif "\t" in line:
            if row is None:
                raise ValueError("cell record has no bound source row")
            parts = line.split("\t")
            if len(parts) < 3:
                raise ValueError("cell record is malformed")
            coordinate, kind, text = parts[:3]
            physical_row, _ = validate_cell_coordinate(coordinate)
            if physical_row != row.physical_row:
                raise ValueError("cell coordinate does not match its source row")
            formula = kind == "FORMULA"
            formula_text = json.loads(text) if formula else None
            if formula:
                if len(parts) == 4 and parts[3] == "CACHED_RESULT_MISSING":
                    kind, text = "CACHED_RESULT_MISSING", None
                elif len(parts) == 5 and parts[3].startswith("CACHED_"):
                    kind, text = parts[3][len("CACHED_"):], parts[4]
                else:
                    raise ValueError("formula record does not identify its original cache")
            elif len(parts) != 3:
                raise ValueError("cell record contains extra fields")
            key = (row.worksheet_name, coordinate)
            if key in facts:
                raise ValueError("duplicate workbook cell identity")
            fact = WorkbookCellFact(material.source_name, row.worksheet_name, coordinate, kind, text, formula, formula_text)
            if kind in _NUMERIC_TYPES:
                fact.numeric_value()
            facts[key] = fact
    if not facts and not allow_empty:
        raise ValueError("workbook material contains no cell facts")
    return facts


def _raw_xlsx_numbers(path: Path) -> dict[tuple[str, str], str]:
    """Keep serialized OOXML numeric lexemes instead of a float round trip."""
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    relation_attribute = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    values: dict[tuple[str, str], str] = {}
    with ZipFile(path) as archive:
        workbook = ElementTree.fromstring(archive.read("xl/workbook.xml"))
        relationships = ElementTree.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        targets = {item.attrib["Id"]: item.attrib["Target"] for item in relationships
                   if item.attrib.get("TargetMode") != "External"}
        for sheet in workbook.findall("m:sheets/m:sheet", ns):
            target = targets.get(sheet.attrib[relation_attribute])
            if target is None:
                raise WorkbookSerializationError("workbook worksheet relationship is unavailable")
            member = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("xl", target))
            if not member.startswith("xl/") or ".." in member.split("/"):
                raise WorkbookSerializationError("workbook worksheet relationship is outside the archive")
            root = ElementTree.fromstring(archive.read(member))
            for cell in root.findall("m:sheetData/m:row/m:c", ns):
                value = cell.find("m:v", ns)
                if cell.attrib.get("t", "n") != "n" or value is None or value.text is None or not value.text.strip():
                    continue
                text = value.text.strip()
                if not Decimal(text).is_finite():
                    raise WorkbookSerializationError("workbook numeric value is not finite")
                key = (sheet.attrib["name"], cell.attrib["r"])
                if key in values:
                    raise WorkbookSerializationError("duplicate numeric cell record")
                values[key] = text
    return values


def serialize_workbook_to_text_material(
    path: Path,
    *,
    source_name: str | None = None,
    preserve_empty_formula_strings: bool = False,
) -> AITextMaterial:
    """Serialize one materialized .xlsx workbook without business meaning."""

    if not isinstance(path, Path):
        raise TypeError("path must be a pathlib.Path")
    effective_source_name = (
        path.name if source_name is None else _validate_source_name(source_name)
    )
    if not path.exists():
        raise WorkbookSerializationError(
            f"workbook does not exist: {path.name or str(path)}"
        )
    if not path.is_file():
        raise WorkbookSerializationError(
            f"workbook path is not a regular file: {path.name or str(path)}"
        )
    if path.suffix.lower() != ".xlsx":
        raise WorkbookSerializationError(
            f"unsupported workbook format {path.suffix or '<none>'}; "
            "only .xlsx is supported by this serializer"
        )

    formula_workbook = None
    cached_workbook = None
    try:
        formula_workbook = load_workbook(
            path,
            data_only=False,
            read_only=False,
            keep_links=False,
        )
        cached_workbook = load_workbook(
            path,
            data_only=True,
            read_only=False,
            keep_links=False,
        )
    except Exception as exc:
        if formula_workbook is not None:
            formula_workbook.close()
        if cached_workbook is not None:
            cached_workbook.close()
        raise WorkbookSerializationError(
            f"could not open workbook {path.name!r} ({type(exc).__name__})"
        ) from exc

    formula_sheet_names = tuple(formula_workbook.sheetnames)
    cached_sheet_names = tuple(cached_workbook.sheetnames)
    if formula_sheet_names != cached_sheet_names:
        formula_workbook.close()
        cached_workbook.close()
        raise WorkbookSerializationError(
            f"workbook {path.name!r} worksheet topology mismatch between "
            "formula and cached-result views"
        )

    try:
        original_numbers = _raw_xlsx_numbers(path)
        empty_formula_strings = _raw_empty_formula_strings(path) if preserve_empty_formula_strings else set()
    except Exception as exc:
        formula_workbook.close()
        cached_workbook.close()
        raise WorkbookSerializationError("original workbook numeric records cannot be read") from exc

    lines = [
        "WORKBOOK_SOURCE_BEGIN",
        f"SOURCE_NAME {_json_string(effective_source_name)}",
        f"WORKSHEET_COUNT {len(formula_workbook.worksheets)}",
    ]
    try:
        for sheet_index, worksheet in enumerate(
            formula_workbook.worksheets,
            start=1,
        ):
            cached_worksheet = cached_workbook.worksheets[sheet_index - 1]
            lines.extend(
                (
                    f"WORKSHEET_BEGIN {sheet_index}",
                    f"WORKSHEET_NAME {_json_string(worksheet.title)}",
                    "MERGED_RANGES_BEGIN",
                )
            )
            merged_ranges = sorted(
                worksheet.merged_cells.ranges,
                key=_merged_range_sort_key,
            )
            lines.extend(str(cell_range) for cell_range in merged_ranges)
            lines.append("MERGED_RANGES_END")
            image_count = len(worksheet._images)
            chart_count = len(worksheet._charts)
            if image_count or chart_count:
                # Presence metadata only; no rendering or OCR on the text path.
                lines.append("VISUAL_OBJECTS " + json.dumps({"images": image_count, "charts": chart_count}))
            lines.append("NON_EMPTY_CELLS_BEGIN")

            for physical_row, row in enumerate(
                worksheet.iter_rows(),
                start=1,
            ):
                serialized_cells: list[str] = []
                for cell in row:
                    if cell.value is None or cell.value == "":
                        continue
                    if cell.data_type == "f":
                        record = _formula_cell_text(cell, cached_worksheet[cell.coordinate])
                        if (worksheet.title, cell.coordinate) in empty_formula_strings:
                            record = f"{cell.coordinate}\tFORMULA\t{_json_string(cell.value)}\tCACHED_STRING\t{_json_string('')}"
                        raw = original_numbers.get((worksheet.title, cell.coordinate))
                        if raw is not None and any("\tCACHED_" + kind + "\t" in record for kind in _NUMERIC_TYPES):
                            fields = record.split("\t")
                            fields[-1] = raw
                            record = "\t".join(fields)
                        serialized_cells.append(record)
                        continue
                    value_type, value_text = _cell_value_text(cell)
                    if value_type in _NUMERIC_TYPES:
                        value_text = original_numbers.get((worksheet.title, cell.coordinate), value_text)
                    serialized_cells.append(
                        f"{cell.coordinate}\t{value_type}\t{value_text}"
                    )
                if not serialized_cells:
                    continue
                row_token = canonical_source_row_token(
                    effective_source_name,
                    worksheet.title,
                    physical_row,
                )
                lines.extend(
                    (
                        "SOURCE_ROW_BEGIN",
                        f"SOURCE_ROW_TOKEN {row_token}",
                        *serialized_cells,
                        "SOURCE_ROW_END",
                    )
                )

            lines.extend(
                (
                    "NON_EMPTY_CELLS_END",
                    f"WORKSHEET_END {sheet_index}",
                )
            )
        lines.append("WORKBOOK_SOURCE_END")
    except WorkbookSerializationError:
        raise
    except Exception as exc:
        raise WorkbookSerializationError(
            f"could not serialize workbook {path.name!r} "
            f"({type(exc).__name__})"
        ) from exc
    finally:
        formula_workbook.close()
        cached_workbook.close()

    return AITextMaterial(
        source_name=effective_source_name,
        content="\n".join(lines),
    )


def workbook_worksheet_names(material: AITextMaterial) -> tuple[str, ...]:
    """Return serializer-owned worksheet order, not a model-supplied order."""
    names = tuple(json.loads(line[len("WORKSHEET_NAME "):])
                  for line in material.content.splitlines()
                  if line.startswith("WORKSHEET_NAME "))
    for name in names:
        _validate_worksheet_name(name)
    if not names or len(names) != len(set(names)):
        raise WorkbookSerializationError("workbook worksheet identities are invalid")
    return names


def _biff_records(data: bytes, offset: int = 0):
    """Bounded BIFF record reader; no formulas are evaluated."""
    position = offset
    while position + 4 <= len(data):
        opcode, length = struct.unpack_from("<HH", data, position)
        position += 4
        end = position + length
        if end > len(data):
            raise WorkbookSerializationError("truncated original XLS record")
        yield opcode, data[position:end]
        position = end
        if opcode == 0x000A:  # EOF of this BIFF substream
            return
    raise WorkbookSerializationError("original XLS substream has no EOF")


def _biff_number(value: float) -> str:
    if not math.isfinite(value):
        raise WorkbookSerializationError("original XLS contains a non-finite number")
    # The shortest round-trippable spelling retains the stored double without
    # introducing display-format rounding (e.g. 0.459 must not become 0.46).
    return repr(value)


def _biff_rk(raw: bytes) -> str:
    value = struct.unpack("<I", raw)[0]
    if value & 2:
        number = Decimal(struct.unpack("<i", raw)[0] >> 2)
    else:
        number = Decimal(_biff_number(struct.unpack("<d", struct.pack("<II", 0, value & 0xFFFFFFFC))[0]))
    if value & 1:
        number /= Decimal(100)
    return format(number, "f")


def _biff_numeric_records(data: bytes) -> tuple[tuple[str, ...], dict[tuple[str, str], tuple[bool, str | None]]]:
    """Read only visible original BIFF8 NUMBER/RK/MULRK/FORMULA cache facts.

    Non-top-left cells inside a worksheet's declared MERGEDCELLS ranges are
    hidden in Excel and omitted here. LibreOffice remains the existing
    text/layout converter; its recalculated values are never an authority for
    an original XLS numerical cell.
    """
    sheets: list[tuple[str, int]] = []
    first = True
    for opcode, payload in _biff_records(data):
        if first:
            if opcode != 0x0809 or len(payload) < 4 or struct.unpack_from("<HH", payload) != (0x0600, 0x0005):
                raise WorkbookSerializationError("original XLS requires an unencrypted BIFF8 workbook")
            first = False
        if opcode == 0x002F:
            raise WorkbookSerializationError("encrypted original XLS is unsupported")
        if opcode == 0x01AE and (len(payload) != 4 or payload[2:4] not in (b"\x01\x04", b"\x01\x3a")):
            raise WorkbookSerializationError("external XLS workbook links are not a controlled source")
        if opcode == 0x0085:
            if len(payload) < 8 or payload[5] != 0:
                raise WorkbookSerializationError("original XLS worksheet topology is unsupported")
            offset = struct.unpack_from("<I", payload)[0]
            length, flags = payload[6:8]
            if flags not in (0, 1) or length == 0:
                raise WorkbookSerializationError("original XLS worksheet name is invalid")
            encoded = payload[8:]
            if len(encoded) != length * (2 if flags else 1):
                raise WorkbookSerializationError("original XLS worksheet name is truncated")
            name = encoded.decode("utf-16-le" if flags else "latin-1")
            _validate_worksheet_name(name)
            sheets.append((name, offset))
    names = tuple(name for name, _ in sheets)
    if not names or len(names) != len(set(names)) or len({offset for _, offset in sheets}) != len(sheets):
        raise WorkbookSerializationError("original XLS worksheet identities are invalid")
    result: dict[tuple[str, str], tuple[bool, str | None]] = {}

    def coordinate(row: int, column: int) -> str:
        column += 1
        letters = ""
        while column:
            column, remainder = divmod(column - 1, 26)
            letters = chr(65 + remainder) + letters
        return letters + str(row + 1)

    for name, offset in sheets:
        first = True
        sheet_cells: dict[tuple[int, int], tuple[bool, str | None]] = {}
        merged_ranges: list[tuple[int, int, int, int]] = []

        def add(row: int, column: int, formula: bool, number: str | None) -> None:
            if row > 65535 or column > 255:
                raise WorkbookSerializationError("original XLS coordinate is invalid")
            position = (row, column)
            if position in sheet_cells:
                raise WorkbookSerializationError("duplicate original XLS numeric cell")
            sheet_cells[position] = (formula, number)

        for opcode, payload in _biff_records(data, offset):
            if first:
                if opcode != 0x0809 or len(payload) < 4 or struct.unpack_from("<HH", payload) != (0x0600, 0x0010):
                    raise WorkbookSerializationError("original XLS worksheet offset is invalid")
                first = False
            if opcode in (0x0203, 0x027E, 0x0006):
                expected = 10 if opcode == 0x027E else (22 if opcode == 0x0006 else 14)
                if len(payload) < expected:
                    raise WorkbookSerializationError("original XLS numeric cell is truncated")
                row, column = struct.unpack_from("<HH", payload)
                if opcode == 0x027E:
                    number = _biff_rk(payload[6:10])
                elif opcode == 0x0006 and payload[12:14] == b"\xff\xff":
                    # String/bool/error/empty formula results are not numbers.
                    number = None
                else:
                    number = _biff_number(struct.unpack_from("<d", payload, 6)[0])
                add(row, column, opcode == 0x0006, number)
            elif opcode == 0x00BD:
                if len(payload) < 12 or (len(payload) - 6) % 6:
                    raise WorkbookSerializationError("original XLS MULRK record is invalid")
                row, first_column = struct.unpack_from("<HH", payload)
                last_column = struct.unpack_from("<H", payload, len(payload) - 2)[0]
                count = (len(payload) - 6) // 6
                if last_column - first_column + 1 != count:
                    raise WorkbookSerializationError("original XLS MULRK range is inconsistent")
                for index in range(count):
                    add(row, first_column + index, False, _biff_rk(payload[6 + index * 6:10 + index * 6]))
            elif opcode == 0x00E5:
                if len(payload) < 2:
                    raise WorkbookSerializationError("original XLS MERGEDCELLS record is invalid")
                count = struct.unpack_from("<H", payload)[0]
                if len(payload) != 2 + count * 8:
                    raise WorkbookSerializationError("original XLS MERGEDCELLS record is invalid")
                for index in range(count):
                    first_row, last_row, first_column, last_column = struct.unpack_from(
                        "<HHHH", payload, 2 + index * 8
                    )
                    if (
                        first_row > last_row
                        or first_column > last_column
                        or first_column > 255
                        or last_column > 255
                    ):
                        raise WorkbookSerializationError("original XLS MERGEDCELLS range is invalid")
                    merged_ranges.append((first_row, last_row, first_column, last_column))
        for (row, column), cell_fact in sheet_cells.items():
            if merged_ranges and any(
                first_row <= row <= last_row
                and first_column <= column <= last_column
                and (row, column) != (first_row, first_column)
                for first_row, last_row, first_column, last_column in merged_ranges
            ):
                continue
            result[(name, coordinate(row, column))] = cell_fact
    return names, result



def read_legacy_numeric_source(original_path: Path):
    """Read the original BIFF records before any controlled conversion runs."""
    try:
        import olefile
        with olefile.OleFileIO(original_path) as container:
            stream_name = "Workbook" if container.exists("Workbook") else "Book"
            data = container.openstream(stream_name).read()
        return _biff_numeric_records(data)
    except WorkbookSerializationError:
        raise
    except Exception as exc:
        raise WorkbookSerializationError("original XLS numerical evidence cannot be read") from exc


def serialize_legacy_workbook_to_text_material(
    original_path: Path, converted_path: Path, *, source_name: str,
) -> AITextMaterial:
    """Use converted XLS text/layout but bind numbers to original BIFF bytes."""
    try:
        original_identity = hashlib.sha256(original_path.read_bytes()).hexdigest()
        names, originals = read_legacy_numeric_source(original_path)
        material = serialize_workbook_to_text_material(converted_path, source_name=source_name)
        if workbook_worksheet_names(material) != names:
            raise WorkbookSerializationError("XLS conversion changed worksheet identities or order")
        worksheet: str | None = None
        seen: set[tuple[str, str]] = set()
        output: list[str] = []
        for line in material.content.splitlines():
            if line.startswith("WORKSHEET_NAME "):
                worksheet = json.loads(line[len("WORKSHEET_NAME "):])
            if "\t" in line:
                fields = line.split("\t")
                key = (worksheet, fields[0])
                original = originals.get(key)
                if original is not None:
                    seen.add(key)
                    formula, number = original
                    if formula:
                        # Formula text is a layout/semantic aid only. The value
                        # below is the original cache, including missingness.
                        formula_text = fields[2] if fields[1] == "FORMULA" else json.dumps("ORIGINAL_BIFF_FORMULA")
                        fields = [fields[0], "FORMULA", formula_text]
                        fields += (["CACHED_RESULT_MISSING"] if number is None
                                   else ["CACHED_NUMBER", number])
                    elif fields[1] in {"DATE", "DATETIME", "TIME", "DURATION_MICROSECONDS"}:
                        pass  # Numeric date storage is not a business number.
                    else:
                        fields = [fields[0], "NUMBER", number]
                    line = "\t".join(fields)
                elif fields[1] in _NUMERIC_TYPES or fields[1] == "FORMULA":
                    raise WorkbookSerializationError("XLS conversion introduced an unbound numerical cell")
            output.append(line)
        if seen != set(originals):
            raise WorkbookSerializationError("XLS conversion omitted an original numerical cell")
        if hashlib.sha256(original_path.read_bytes()).hexdigest() != original_identity:
            raise WorkbookSerializationError("original XLS changed while binding numerical evidence")
        output.insert(2, "ORIGINAL_BIFF8_NUMERIC_SHA256 " + original_identity)
        return AITextMaterial(source_name, "\n".join(output))
    except WorkbookSerializationError:
        raise
    except Exception as exc:
        raise WorkbookSerializationError("original XLS numerical evidence cannot be read") from exc


def workbook_declared_extent(material, worksheet_name, facts):
    """Bound optional locations by cells and actual anchored merged ranges.

    Only neutral workbook geometry is inspected; no business value is assigned.
    Blank merged tails can extend beyond the last non-empty cell.
    """
    ends=[validate_cell_coordinate(cell) for sheet,cell in facts if sheet==worksheet_name]
    current=None
    merged=False
    for line in getattr(material,"content","").splitlines():
        try:
            if line.startswith("WORKSHEET_NAME "):
                current=json.loads(line[len("WORKSHEET_NAME "):])
            elif line=="MERGED_RANGES_BEGIN":
                merged=True
            elif line=="MERGED_RANGES_END":
                merged=False
            elif merged and current==worksheet_name and ":" in line:
                first,last=line.split(":",1)
                start,end=validate_cell_coordinate(first),validate_cell_coordinate(last)
                if (current,first) in facts and start[0]<=end[0] and start[1]<=end[1]:
                    ends.append(end)
        except (ValueError,TypeError):
            continue
    return (max(r for r,c in ends),max(c for r,c in ends)) if ends else (0,0)


FORMULA_RESULTS_POLICY = "xlsx-isolated-formula-results:v1"


@dataclass(frozen=True, slots=True)
class RecalculatedFormulaResult:
    worksheet_name: str
    coordinate: str
    formula: str
    value_type: str
    value_text: str

    def numeric_value(self) -> Decimal:
        if self.value_type not in _NUMERIC_TYPES:
            raise ValueError("recalculated formula result is not numeric")
        value = Decimal(self.value_text)
        if not value.is_finite():
            raise ValueError("recalculated formula result is not finite")
        return value


@dataclass(frozen=True, slots=True)
class WorkbookFormulaResults:
    policy_id: str
    original_sha256: str
    derived_sha256: str | None = None
    tool_version: str | None = None
    cells: tuple[RecalculatedFormulaResult, ...] = ()
    unresolved: tuple[tuple[str, str], ...] = ()
    error_code: str | None = None

    def text(self) -> str:
        from dataclasses import asdict
        return "RECALCULATED_FORMULA_RESULTS " + json.dumps(asdict(self), ensure_ascii=False, separators=(",", ":"))

    def cell(self, worksheet_name: str, coordinate: str) -> RecalculatedFormulaResult | None:
        return next((item for item in self.cells if (item.worksheet_name, item.coordinate)
                     == (worksheet_name, coordinate)), None)


def _check_formula_recalculation_source(path: Path, facts: dict) -> None:
    """Only deterministic internal arithmetic and supported Calc functions.

    Unknown functions/names, external connections and dynamic references cannot
    certify a missing original result, even when IFERROR could hide an error.
    This checks calculation eligibility, never business semantics.
    """
    from openpyxl.formula.tokenizer import Tokenizer
    functions = {"SUM", "PRODUCT", "ROUND", "ROUNDUP", "ROUNDDOWN", "ABS", "MIN", "MAX",
                 "AVERAGE", "COUNT", "COUNTA", "COUNTIF", "COUNTIFS", "SUMIF", "SUMIFS",
                 "IF", "IFERROR", "AND", "OR", "NOT", "INT", "MOD", "SUBTOTAL", "CEILING", "FLOOR"}
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with ZipFile(path) as archive:
        if any(name.startswith(("xl/externalLinks/", "xl/queryTables/"))
               or name in {"xl/connections.xml", "xl/vbaProject.bin"} for name in archive.namelist()):
            raise ValueError("external workbook dependency")
        workbook = ElementTree.fromstring(archive.read("xl/workbook.xml"))
        if any(not item.get("name", "").startswith("_xlnm.")
               for item in workbook.findall("m:definedNames/m:definedName", ns)):
            raise ValueError("named calculation dependency is not supported")
    for fact in facts.values():
        if not fact.is_formula:
            continue
        if not isinstance(fact.formula_text, str) or not fact.formula_text.startswith("="):
            raise ValueError("unsupported formula representation")
        for token in Tokenizer(fact.formula_text).items:
            if token.type == "FUNC" and token.subtype == "OPEN" and token.value[:-1].upper() not in functions:
                raise ValueError("unsupported calculation function")
            if token.type == "OPERAND" and token.subtype == "ERROR":
                raise ValueError("broken formula reference")
            if token.type == "OPERAND" and token.subtype == "RANGE":
                # Tokenizer leaves quoted worksheet names intact; bracketed book
                # references and DDE never enter the isolated Office process.
                if any(character in token.value for character in "[]|"):
                    raise ValueError("external formula reference")
                address = token.value.rsplit("!", 1)[-1]
                if re.fullmatch(r"\$?[A-Z]{1,3}\$?[1-9][0-9]*(?::\$?[A-Z]{1,3}\$?[1-9][0-9]*)?", address, re.I) is None:
                    raise ValueError("unsupported calculation reference")


def recover_workbook_formula_results(path: Path, material: AITextMaterial, recalculator) -> WorkbookFormulaResults:
    """Recover missing scalar results only; original facts remain authoritative."""
    from .workbook_materialization import NonCriticalTemporaryDirectory, RecalculatedWorkbook
    facts = workbook_cell_facts(material, allow_empty=True)
    missing = tuple(key for key, fact in facts.items() if fact.is_formula and fact.value_type == "CACHED_RESULT_MISSING")
    original_bytes = path.read_bytes()
    digest = hashlib.sha256(original_bytes).hexdigest()
    if not missing:
        return WorkbookFormulaResults(FORMULA_RESULTS_POLICY, digest)
    try:
        _check_formula_recalculation_source(path, facts)
    except Exception:
        return WorkbookFormulaResults(FORMULA_RESULTS_POLICY, digest, unresolved=missing,
                                      error_code="FORMULA_RECALCULATION_UNSUPPORTED")
    if recalculator is None:
        return WorkbookFormulaResults(FORMULA_RESULTS_POLICY, digest, unresolved=missing,
                                      error_code="FORMULA_RECALCULATOR_UNAVAILABLE")
    try:
        with NonCriticalTemporaryDirectory(prefix="ldos-formula-result-") as temporary:
            directory = Path(temporary)
            result = recalculator.recalculate(path, directory)
            if (not isinstance(result, RecalculatedWorkbook) or not result.tool_version
                    or result.path.is_symlink() or not result.path.is_file()
                    or result.path.resolve().parent != directory.resolve()
                    or result.path.suffix.lower() != ".xlsx"):
                raise ValueError("invalid formula derivative")
            derived_bytes = result.path.read_bytes()
            derivative = serialize_workbook_to_text_material(result.path, source_name=material.source_name,
                                                               preserve_empty_formula_strings=True)
            derived_facts = workbook_cell_facts(derivative, allow_empty=True)
            if workbook_worksheet_names(material) != workbook_worksheet_names(derivative) or facts.keys() != derived_facts.keys():
                raise ValueError("worksheet or cell topology changed")
            for key, original in facts.items():
                derived = derived_facts[key]
                if original.is_formula:
                    if not derived.is_formula or original.formula_text != derived.formula_text:
                        raise ValueError("formula changed")
                elif original.value_type in _NUMERIC_TYPES and derived.value_type in _NUMERIC_TYPES:
                    # XLSX stores Excel binary64 values. Tool serialization may
                    # use another decimal spelling of the same binary64 number.
                    if float(original.numeric_value()) != float(derived.numeric_value()):
                        raise ValueError("static number changed")
                elif (original.value_type, original.value_text, original.is_formula) != (derived.value_type, derived.value_text, derived.is_formula):
                    raise ValueError("static value changed")
            if path.is_symlink() or path.read_bytes() != original_bytes or result.path.read_bytes() != derived_bytes:
                raise ValueError("original or derivative changed while reading")
            cells = []
            unresolved = []
            for key in missing:
                derived = derived_facts[key]
                if derived.value_type in _NUMERIC_TYPES:
                    derived.numeric_value()  # finite, original OOXML decimal spelling
                elif derived.value_type == "STRING":
                    if not isinstance(json.loads(derived.value_text), str):
                        raise ValueError("invalid derived string")
                elif derived.value_type != "BOOLEAN" or derived.value_text not in {"true", "false"}:
                    unresolved.append(key)
                    continue
                cells.append(RecalculatedFormulaResult(*key, facts[key].formula_text,
                                                        derived.value_type, derived.value_text))
            return WorkbookFormulaResults(FORMULA_RESULTS_POLICY, digest,
                hashlib.sha256(derived_bytes).hexdigest(), result.tool_version, tuple(cells), tuple(unresolved),
                "FORMULA_RESULT_UNAVAILABLE" if unresolved else None)
    except Exception:
        # Preserve the original view and its independent fields. No raw tool
        # output or source contents are exposed in the user-facing diagnostic.
        return WorkbookFormulaResults(FORMULA_RESULTS_POLICY, digest, unresolved=missing,
                                      error_code="FORMULA_RECALCULATION_FAILED")


def _raw_empty_formula_strings(path: Path) -> set[tuple[str, str]]:
    """OOXML t=str with a present empty v is a cached empty string, not missing.

    openpyxl exposes both as None. Only the new opt-in policy distinguishes
    them; existing callers retain their historical serialized records.
    """
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    rid = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    values = set()
    with ZipFile(path) as archive:
        workbook = ElementTree.fromstring(archive.read("xl/workbook.xml"))
        relationships = ElementTree.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        targets = {item.attrib["Id"]: item.attrib["Target"] for item in relationships
                   if item.attrib.get("TargetMode") != "External"}
        for sheet in workbook.findall("m:sheets/m:sheet", ns):
            target = targets[sheet.attrib[rid]]
            member = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("xl", target))
            xml = ElementTree.fromstring(archive.read(member))
            for cell in xml.findall("m:sheetData/m:row/m:c", ns):
                value = cell.find("m:v", ns)
                if (cell.get("t") == "str" and cell.find("m:f", ns) is not None
                        and value is not None and value.text in (None, "")):
                    values.add((sheet.attrib["name"], cell.attrib["r"]))
    return values
