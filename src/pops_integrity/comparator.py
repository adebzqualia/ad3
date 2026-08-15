from __future__ import annotations

import hashlib
import math
import numbers
import re
import unicodedata
import zipfile
from dataclasses import dataclass
from datetime import date, datetime, time
from pathlib import Path
from typing import Any, Iterable
from xml.etree import ElementTree

from openpyxl import load_workbook
from openpyxl.cell.cell import Cell
from openpyxl.utils import get_column_letter
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from .grouping import group_findings


MAX_HEADER_ROWS = 120
MAX_HEADER_COLUMNS = 240
MAX_XLSX_BYTES = 512 * 1024 * 1024
MAX_ZIP_ENTRIES = 25_000
MAX_EXPANDED_BYTES = 4 * 1024 * 1024 * 1024

_DASHES = {"-", "–", "—", "−"}
_ZERO_TEXT = re.compile(r"^[+-]?0+(?:[.,]0+)?\s*%?$")
_YEAR = re.compile(r"(?:19|20)\d{2}|(?<!\d)\d{2}(?!\d)")
_PERIOD_WORDS = {
    "actual",
    "actuel",
    "reel",
    "realise",
    "forecast",
    "prevision",
    "budget",
    "plan",
    "fy",
    "ytd",
}
_MONTH_WORDS = {
    "jan",
    "janv",
    "january",
    "janvier",
    "feb",
    "fev",
    "fevr",
    "february",
    "fevrier",
    "mar",
    "mars",
    "march",
    "apr",
    "avr",
    "april",
    "avril",
    "may",
    "mai",
    "jun",
    "juin",
    "june",
    "jul",
    "juil",
    "july",
    "juillet",
    "aug",
    "aout",
    "august",
    "sep",
    "sept",
    "september",
    "oct",
    "october",
    "nov",
    "november",
    "dec",
    "december",
    "decembre",
}
_DESCRIPTOR_PHRASES = {
    "kpi",
    "source",
    "unit",
    "unite",
    "annual reference calculation",
    "annual reference",
    "reference calculation",
    "calcul de reference annuel",
    "reference annuelle",
}


@dataclass(frozen=True)
class KPIInfo:
    sheet: str
    header_row: int
    kpi_column: int
    input_columns: tuple[int, ...]
    headers: dict[int, str]
    score: int


def _plain_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, float):
        if math.isnan(value):
            return "NaN"
        if math.isinf(value):
            return "Infinity" if value > 0 else "-Infinity"
        return format(value, ".15g")
    return str(value)


def _header_text(value: Any) -> str:
    text = unicodedata.normalize("NFKD", _plain_text(value))
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.replace("\u00a0", " ").replace("\r", "\n")
    return " ".join(text.casefold().split())


def _is_period_header(value: Any) -> bool:
    text = _header_text(value)
    if not text or text in _DESCRIPTOR_PHRASES:
        return False
    tokens = set(re.findall(r"[a-z]+", text))
    has_period_word = bool(tokens & _PERIOD_WORDS)
    has_month = bool(tokens & _MONTH_WORDS)
    has_year = bool(_YEAR.search(text))
    return (has_period_word and has_year) or (has_month and has_year)


def is_placeholder(value: Any) -> bool:
    """Return whether a baseline value is an editable empty/zero placeholder."""

    if value is None:
        return True
    if isinstance(value, bool):
        return False
    if isinstance(value, numbers.Number):
        try:
            return value == 0
        except TypeError:
            return False
    if isinstance(value, str):
        text = unicodedata.normalize("NFKC", value).strip()
        return text == "" or text in _DASHES or bool(_ZERO_TEXT.fullmatch(text))
    return False


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _formula_signature(value: Any) -> tuple[Any, ...]:
    if isinstance(value, str):
        return ("formula", value.replace("\r\n", "\n").replace("\r", "\n"))
    # openpyxl represents array and data-table formulas as small value objects.
    fields = []
    for name in ("text", "ref", "t", "si", "dt2D", "dtr", "r1", "r2"):
        if hasattr(value, name):
            fields.append((name, _plain_text(getattr(value, name))))
    return (value.__class__.__name__, *fields)


def _cell_state(cell: Cell | None) -> tuple[str, Any]:
    if cell is None or cell.value is None:
        return ("blank", None)
    if cell.data_type == "f":
        return ("formula", _formula_signature(cell.value))
    if cell.data_type == "e":
        return ("error", _plain_text(cell.value))
    value = cell.value
    if isinstance(value, bool):
        return ("boolean", value)
    if isinstance(value, numbers.Number):
        if isinstance(value, float) and math.isnan(value):
            return ("number", "NaN")
        return ("number", value)
    if isinstance(value, (datetime, date, time)):
        return ("date", value.isoformat())
    return ("text", _plain_text(value).replace("\r\n", "\n").replace("\r", "\n"))


def _states_equal(left: tuple[str, Any], right: tuple[str, Any]) -> bool:
    if left[0] != right[0]:
        return False
    if left[0] == "number":
        try:
            return left[1] == right[1]
        except TypeError:
            return False
    return left[1] == right[1]


def _state_display(state: tuple[str, Any]) -> str:
    kind, value = state
    if kind == "blank":
        return "(blank)"
    if kind == "formula":
        if isinstance(value, tuple) and len(value) == 2 and value[0] == "formula":
            return _plain_text(value[1])
        return " | ".join(_plain_text(item) for item in value)
    return _plain_text(value)


def _meaningful_cells(ws: Worksheet) -> dict[tuple[int, int], Cell]:
    """Return populated cells without iterating inflated worksheet dimensions."""

    cells: dict[tuple[int, int], Cell] = {}
    internal = getattr(ws, "_cells", {})
    for key, cell in internal.items():
        if isinstance(cell, Cell) and cell.value is not None:
            cells[key] = cell
    return cells


def _candidate_header(ws: Worksheet) -> KPIInfo | None:
    sparse = _meaningful_cells(ws)
    candidate_rows = sorted(
        {
            row
            for row, column in sparse
            if row <= MAX_HEADER_ROWS and column <= MAX_HEADER_COLUMNS
        }
    )
    best: KPIInfo | None = None
    for row in candidate_rows:
        row_columns = [
            column
            for cell_row, column in sparse
            if cell_row == row and column <= MAX_HEADER_COLUMNS
        ]
        max_col = max(row_columns, default=1)
        values = [
            sparse[(row, col)].value if (row, col) in sparse else None
            for col in range(1, max_col + 1)
        ]
        normalized = [_header_text(value) for value in values]
        kpi_columns = [index + 1 for index, text in enumerate(normalized) if text == "kpi"]
        if not kpi_columns:
            continue
        score = 10
        score += 3 if "source" in normalized else 0
        score += 3 if "unit" in normalized or "unite" in normalized else 0
        score += 4 if any("annual" in text and "reference" in text for text in normalized) else 0
        period_columns = tuple(
            index + 1 for index, value in enumerate(values) if _is_period_header(value)
        )
        score += min(len(period_columns), 10)
        if score < 13:
            continue
        headers = {
            index + 1: _plain_text(value).replace("\r\n", "\n").replace("\r", "\n")
            for index, value in enumerate(values)
            if value is not None
        }
        candidate = KPIInfo(
            sheet=ws.title,
            header_row=row,
            kpi_column=kpi_columns[0],
            input_columns=period_columns,
            headers=headers,
            score=score,
        )
        if best is None or candidate.score > best.score:
            best = candidate
    return best


def detect_kpi_sheet(workbook: Workbook) -> KPIInfo | None:
    candidates = [candidate for ws in workbook.worksheets if (candidate := _candidate_header(ws))]
    if not candidates:
        return None
    candidates.sort(key=lambda item: (-item.score, workbook.sheetnames.index(item.sheet)))
    if len(candidates) > 1 and candidates[0].score == candidates[1].score:
        # Choosing between equally strong KPI tables would make the edit whitelist
        # arbitrary. A safe V1 result is indeterminate instead.
        return None
    return candidates[0]


def _finding(
    *,
    category: str,
    code: str,
    title: str,
    severity: str,
    sheet: str = "Workbook",
    row: int | None = None,
    column: int | None = None,
    expected: Any = "",
    actual: Any = "",
    kpi: str = "",
    period: str = "",
    detail: str = "",
) -> dict[str, Any]:
    cell = ""
    if row is not None and column is not None:
        cell = f"{get_column_letter(column)}{row}"
    return {
        "category": category,
        "code": code,
        "title": title,
        "severity": severity,
        "sheet": sheet,
        "cell": cell,
        "row": row,
        "column": column,
        "expected": _plain_text(expected),
        "actual": _plain_text(actual),
        "kpi": kpi,
        "period": period,
        "detail": detail,
    }


def _sheet_pairs(original: Workbook, returned: Workbook) -> tuple[dict[str, str], list[dict[str, Any]]]:
    original_names = original.sheetnames
    returned_names = returned.sheetnames
    findings: list[dict[str, Any]] = []
    mapping: dict[str, str] = {}

    common = set(original_names) & set(returned_names)
    for name in original_names:
        if name in common:
            mapping[name] = name

    if set(original_names) == set(returned_names):
        if original_names != returned_names:
            findings.append(
                _finding(
                    category="workbook_structure",
                    code="sheet_order_changed",
                    title="Worksheet order changed",
                    severity="high",
                    expected=" → ".join(original_names),
                    actual=" → ".join(returned_names),
                    detail="Worksheet names are unchanged, but their workbook order differs.",
                )
            )
        return mapping, findings

    missing = [name for name in original_names if name not in common]
    unexpected = [name for name in returned_names if name not in common]

    # A one-for-one replacement at the same ordinal position is safely reportable as
    # an observed name mapping change, without claiming which user action caused it.
    if len(missing) == len(unexpected) == 1:
        old_name, new_name = missing[0], unexpected[0]
        if original_names.index(old_name) == returned_names.index(new_name):
            mapping[old_name] = new_name
            findings.append(
                _finding(
                    category="workbook_structure",
                    code="sheet_name_changed",
                    title="Worksheet name at the expected position changed",
                    severity="high",
                    expected=old_name,
                    actual=new_name,
                    detail="The worksheet occupying this ordinal position has a different name. This describes the two observed states and does not infer the editing action.",
                )
            )
            return mapping, findings

    for name in missing:
        findings.append(
            _finding(
                category="workbook_structure",
                code="sheet_missing",
                title="Expected worksheet is missing",
                severity="critical",
                sheet=name,
                expected=name,
                actual="(missing)",
                detail="Cell-level differences for this missing worksheet are suppressed.",
            )
        )
    for name in unexpected:
        findings.append(
            _finding(
                category="workbook_structure",
                code="sheet_added",
                title="Unexpected worksheet was added",
                severity="high",
                sheet=name,
                expected="(absent)",
                actual=name,
                detail="Cell-level additions for this unexpected worksheet are suppressed.",
            )
        )
    return mapping, findings


def _kpi_sequence(ws: Worksheet, info: KPIInfo) -> list[str]:
    cells = _meaningful_cells(ws)
    sequence: list[str] = []
    rows = sorted(
        row
        for row, column in cells
        if column == info.kpi_column and row > info.header_row
    )
    for row in rows:
        value = cells[(row, info.kpi_column)].value
        if value is not None and _plain_text(value).strip():
            sequence.append(_plain_text(value).strip())
    return sequence


def _classify_protected_change(
    original_state: tuple[str, Any], returned_state: tuple[str, Any]
) -> tuple[str, str]:
    original_kind, returned_kind = original_state[0], returned_state[0]
    if original_kind == "formula" and returned_kind == "blank":
        return ("formula_deleted", "Protected formula deleted")
    if original_kind == "formula" and returned_kind != "formula":
        return ("formula_replaced", "Protected formula replaced with a value")
    if original_kind != "formula" and returned_kind == "formula":
        return ("formula_added", "Formula added to a protected cell")
    if original_kind == returned_kind == "formula":
        return ("formula_changed", "Protected formula changed")
    if original_kind == "blank":
        return ("protected_content_added", "Content added to a protected cell")
    if returned_kind == "blank":
        return ("protected_content_deleted", "Protected content deleted")
    return ("protected_value_changed", "Protected value changed")


def _compare_sheet_cells(
    original_ws: Worksheet,
    returned_ws: Worksheet,
    original_kpi: KPIInfo | None,
    returned_kpi: KPIInfo | None,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    findings: list[dict[str, Any]] = []
    valid_changes: list[dict[str, Any]] = []
    original_cells = _meaningful_cells(original_ws)
    returned_cells = _meaningful_cells(returned_ws)
    coordinates = sorted(set(original_cells) | set(returned_cells))

    is_kpi_pair = bool(
        original_kpi
        and returned_kpi
        and original_kpi.sheet == original_ws.title
        and returned_kpi.sheet == returned_ws.title
        and original_kpi.header_row == returned_kpi.header_row
        and original_kpi.kpi_column == returned_kpi.kpi_column
    )
    safe_input_columns: set[int] = set()
    if is_kpi_pair and original_kpi and returned_kpi:
        for column in original_kpi.input_columns:
            original_header = _cell_state(original_ws.cell(original_kpi.header_row, column))
            returned_header = _cell_state(returned_ws.cell(returned_kpi.header_row, column))
            if _states_equal(original_header, returned_header):
                safe_input_columns.add(column)

    for row, column in coordinates:
        original_cell = original_cells.get((row, column))
        returned_cell = returned_cells.get((row, column))
        original_state = _cell_state(original_cell)
        returned_state = _cell_state(returned_cell)
        if _states_equal(original_state, returned_state):
            continue

        kpi_label = ""
        period = ""
        authorized_coordinate = False
        if is_kpi_pair and original_kpi and returned_kpi and row > original_kpi.header_row:
            original_id = _cell_state(original_ws.cell(row, original_kpi.kpi_column))
            returned_id = _cell_state(returned_ws.cell(row, returned_kpi.kpi_column))
            same_kpi = _states_equal(original_id, returned_id) and original_id[0] != "blank"
            kpi_label = _state_display(original_id) if original_id[0] != "blank" else ""
            if column in safe_input_columns:
                period = original_kpi.headers.get(column, get_column_letter(column))
            authorized_coordinate = same_kpi and column in safe_input_columns

        if authorized_coordinate and is_placeholder(original_cell.value if original_cell else None):
            if returned_state[0] in {"formula", "error"}:
                findings.append(
                    _finding(
                        category="invalid_input",
                        code="invalid_kpi_formula" if returned_state[0] == "formula" else "invalid_kpi_error",
                        title=(
                            "Formula entered in a KPI input cell"
                            if returned_state[0] == "formula"
                            else "Excel error entered in a KPI input cell"
                        ),
                        severity="high",
                        sheet=returned_ws.title,
                        row=row,
                        column=column,
                        expected="Country-supplied value",
                        actual=_state_display(returned_state),
                        kpi=kpi_label,
                        period=period,
                        detail="The baseline was an editable placeholder, but formulas and Excel errors are not accepted as country input.",
                    )
                )
            else:
                valid_changes.append(
                    _finding(
                        category="authorized_change",
                        code="valid_kpi_input",
                        title="Authorized KPI input changes",
                        severity="info",
                        sheet=returned_ws.title,
                        row=row,
                        column=column,
                        expected=_state_display(original_state),
                        actual=_state_display(returned_state),
                        kpi=kpi_label,
                        period=period,
                        detail="The original value was an accepted blank, dash, or zero placeholder.",
                    )
                )
            continue

        code, title = _classify_protected_change(original_state, returned_state)
        if original_kpi and original_ws.title == original_kpi.sheet:
            if row == original_kpi.header_row:
                code, title = "kpi_header_changed", "KPI header changed"
            elif column == original_kpi.kpi_column:
                code, title = "kpi_identifier_changed", "KPI identifier or row structure changed"
        findings.append(
            _finding(
                category="protected_content",
                code=code,
                title=title,
                severity="high" if "formula" in code or "kpi_" in code else "medium",
                sheet=returned_ws.title,
                row=row,
                column=column,
                expected=_state_display(original_state),
                actual=_state_display(returned_state),
                kpi=kpi_label,
                period=period,
                detail="This coordinate is not authorized for modification, or its original value was not an editable placeholder.",
            )
        )
    return findings, valid_changes


def _data_validation_signatures(ws: Worksheet) -> set[tuple[str, ...]]:
    signatures: set[tuple[str, ...]] = set()
    container = getattr(ws, "data_validations", None)
    for rule in getattr(container, "dataValidation", []) if container else []:
        signatures.add(
            tuple(
                _plain_text(value)
                for value in (
                    rule.type,
                    rule.operator,
                    rule.sqref,
                    rule.formula1,
                    rule.formula2,
                    rule.allowBlank,
                    rule.showErrorMessage,
                    rule.errorStyle,
                )
            )
        )
    return signatures


def _table_signatures(ws: Worksheet) -> dict[str, tuple[Any, ...]]:
    signatures: dict[str, tuple[Any, ...]] = {}
    for table in ws.tables.values():
        columns = []
        for column in table.tableColumns:
            columns.append(
                (
                    _plain_text(column.name),
                    _plain_text(column.totalsRowFunction),
                    _plain_text(column.totalsRowFormula),
                    _plain_text(column.calculatedColumnFormula),
                )
            )
        signatures[_plain_text(table.displayName or table.name)] = (
            _plain_text(table.ref),
            _plain_text(table.headerRowCount),
            _plain_text(table.totalsRowCount),
            tuple(columns),
        )
    return signatures


def _defined_name_signatures(workbook: Workbook) -> dict[tuple[str, str], tuple[str, ...]]:
    signatures: dict[tuple[str, str], tuple[str, ...]] = {}
    def add_name(name: Any, scope: str) -> None:
        if name.name.startswith("_xlnm."):
            return
        signatures[(scope, name.name)] = (
            _plain_text(name.attr_text),
            _plain_text(name.hidden),
            _plain_text(name.function),
            _plain_text(name.vbProcedure),
        )

    for name in workbook.defined_names.values():
        scope = "workbook"
        if name.localSheetId is not None and 0 <= name.localSheetId < len(workbook.sheetnames):
            scope = workbook.sheetnames[name.localSheetId]
        add_name(name, scope)
    for worksheet in workbook.worksheets:
        for name in worksheet.defined_names.values():
            add_name(name, worksheet.title)
    return signatures


def _external_link_targets(path: Path) -> set[str]:
    targets: set[str] = set()
    relationship_suffix = "/relationships"
    try:
        with zipfile.ZipFile(path) as archive:
            for name in archive.namelist():
                if not name.endswith(".rels"):
                    continue
                try:
                    root = ElementTree.fromstring(archive.read(name))
                except ElementTree.ParseError:
                    continue
                for relationship in root:
                    if not relationship.tag.endswith("Relationship"):
                        continue
                    rel_type = relationship.attrib.get("Type", "")
                    if relationship_suffix not in root.tag and "relationships" not in root.tag:
                        continue
                    if rel_type.endswith("/externalLinkPath"):
                        targets.add(relationship.attrib.get("Target", ""))
    except (OSError, zipfile.BadZipFile):
        pass
    return targets


def _compare_dependency_objects(
    original: Workbook,
    returned: Workbook,
    mapping: dict[str, str],
    original_path: Path,
    returned_path: Path,
) -> list[dict[str, Any]]:
    findings: list[dict[str, Any]] = []
    for original_name, returned_name in mapping.items():
        original_ws = original[original_name]
        returned_ws = returned[returned_name]
        if original_ws.sheet_state != returned_ws.sheet_state:
            findings.append(
                _finding(
                    category="workbook_structure",
                    code="sheet_visibility_changed",
                    title="Worksheet visibility changed",
                    severity="high",
                    sheet=returned_name,
                    expected=original_ws.sheet_state,
                    actual=returned_ws.sheet_state,
                )
            )

        original_merges = {str(item) for item in original_ws.merged_cells.ranges}
        returned_merges = {str(item) for item in returned_ws.merged_cells.ranges}
        if original_merges != returned_merges:
            findings.append(
                _finding(
                    category="workbook_structure",
                    code="merged_ranges_changed",
                    title="Merged-cell structure changed",
                    severity="medium",
                    sheet=returned_name,
                    expected=", ".join(sorted(original_merges - returned_merges)) or "No removals",
                    actual=", ".join(sorted(returned_merges - original_merges)) or "No additions",
                    detail=f"{len(original_merges - returned_merges)} removed; {len(returned_merges - original_merges)} added.",
                )
            )

        original_validations = _data_validation_signatures(original_ws)
        returned_validations = _data_validation_signatures(returned_ws)
        if original_validations != returned_validations:
            findings.append(
                _finding(
                    category="dependency_configuration",
                    code="data_validation_changed",
                    title="Data-validation rules changed",
                    severity="high",
                    sheet=returned_name,
                    expected=f"{len(original_validations)} rule(s)",
                    actual=f"{len(returned_validations)} rule(s)",
                    detail=f"{len(original_validations - returned_validations)} removed or changed; {len(returned_validations - original_validations)} added or changed.",
                )
            )

        original_tables = _table_signatures(original_ws)
        returned_tables = _table_signatures(returned_ws)
        for table_name in sorted(set(original_tables) | set(returned_tables)):
            if original_tables.get(table_name) == returned_tables.get(table_name):
                continue
            findings.append(
                _finding(
                    category="dependency_configuration",
                    code="table_definition_changed",
                    title="Excel table definition changed",
                    severity="high",
                    sheet=returned_name,
                    expected=f"{table_name}: {_plain_text(original_tables.get(table_name, '(missing)'))}",
                    actual=f"{table_name}: {_plain_text(returned_tables.get(table_name, '(missing)'))}",
                )
            )

    original_names = _defined_name_signatures(original)
    returned_names = _defined_name_signatures(returned)
    for key in sorted(set(original_names) | set(returned_names)):
        if original_names.get(key) == returned_names.get(key):
            continue
        scope, name = key
        findings.append(
            _finding(
                category="dependency_configuration",
                code="defined_name_changed",
                title="Defined name changed",
                severity="high",
                sheet=scope,
                expected=f"{name}: {_plain_text(original_names.get(key, '(missing)'))}",
                actual=f"{name}: {_plain_text(returned_names.get(key, '(missing)'))}",
            )
        )

    original_links = _external_link_targets(original_path)
    returned_links = _external_link_targets(returned_path)
    if original_links != returned_links:
        findings.append(
            _finding(
                category="dependency_configuration",
                code="external_links_changed",
                title="External workbook links changed",
                severity="high",
                expected=", ".join(sorted(original_links)) or "No external workbook links",
                actual=", ".join(sorted(returned_links)) or "No external workbook links",
            )
        )
    return findings


def _scan_symptoms(workbook: Workbook) -> list[dict[str, Any]]:
    symptoms: list[dict[str, Any]] = []
    for ws in workbook.worksheets:
        for (row, column), cell in _meaningful_cells(ws).items():
            state = _cell_state(cell)
            display = _state_display(state)
            if state[0] == "formula" and "#REF!" in display.upper():
                symptoms.append(
                    _finding(
                        category="integrity_symptom",
                        code="broken_formula_reference",
                        title="Formula contains a broken reference",
                        severity="high",
                        sheet=ws.title,
                        row=row,
                        column=column,
                        actual=display,
                        detail="This is a symptom observed in the returned workbook, not a claimed root cause.",
                    )
                )
            elif state[0] == "error":
                symptoms.append(
                    _finding(
                        category="integrity_symptom",
                        code="stored_excel_error",
                        title="Stored Excel error value",
                        severity="medium",
                        sheet=ws.title,
                        row=row,
                        column=column,
                        actual=display,
                        detail="The checker does not recalculate Excel; this is the stored error value in the returned file.",
                    )
                )
    return symptoms


def _load_xlsx(path: Path) -> Workbook:
    if path.suffix.casefold() != ".xlsx":
        raise ValueError(f"Unsupported workbook format: {path.suffix or '(none)'}. V1 supports .xlsx only.")
    if not path.is_file():
        raise FileNotFoundError(path)
    if not zipfile.is_zipfile(path):
        raise ValueError(f"Not a readable OOXML .xlsx package: {path}")
    if path.stat().st_size > MAX_XLSX_BYTES:
        raise ValueError(f"Workbook exceeds the V1 compressed-size safety limit: {path}")
    with zipfile.ZipFile(path) as archive:
        entries = archive.infolist()
        if len(entries) > MAX_ZIP_ENTRIES:
            raise ValueError(f"Workbook contains too many OOXML package entries: {path}")
        if sum(entry.file_size for entry in entries) > MAX_EXPANDED_BYTES:
            raise ValueError(f"Workbook exceeds the V1 expanded-size safety limit: {path}")
        if any(entry.flag_bits & 0x1 for entry in entries):
            raise ValueError(f"Encrypted .xlsx packages are not supported in V1: {path}")
    return load_workbook(
        path,
        read_only=False,
        data_only=False,
        keep_links=True,
        rich_text=False,
    )


def compare_country(
    original_path: str | Path,
    returned_path: str | Path,
    *,
    country: str | None = None,
    sample_limit: int = 80,
) -> dict[str, Any]:
    """Compare one returned POPS workbook with its exact country baseline."""

    original_path = Path(original_path).resolve()
    returned_path = Path(returned_path).resolve()
    country = country or returned_path.stem

    original_hash = sha256_file(original_path)
    returned_hash = sha256_file(returned_path)
    original = _load_xlsx(original_path)
    returned = _load_xlsx(returned_path)
    try:
        original_kpi = detect_kpi_sheet(original)
        returned_kpi = detect_kpi_sheet(returned)
        mapping, findings = _sheet_pairs(original, returned)
        valid_changes: list[dict[str, Any]] = []

        if original_kpi and returned_kpi:
            mapped_returned_name = mapping.get(original_kpi.sheet)
            if mapped_returned_name == returned_kpi.sheet:
                original_sequence = _kpi_sequence(original[original_kpi.sheet], original_kpi)
                returned_sequence = _kpi_sequence(returned[returned_kpi.sheet], returned_kpi)
                if original_sequence != returned_sequence:
                    missing = [item for item in original_sequence if item not in returned_sequence]
                    added = [item for item in returned_sequence if item not in original_sequence]
                    code = "kpi_sequence_changed"
                    if not missing and not added:
                        code = "kpi_rows_reordered"
                    findings.append(
                        _finding(
                            category="workbook_structure",
                            code=code,
                            title="KPI row sequence changed",
                            severity="critical",
                            sheet=returned_kpi.sheet,
                            expected=f"{len(original_sequence)} KPI row(s); first: {', '.join(original_sequence[:8])}",
                            actual=f"{len(returned_sequence)} KPI row(s); first: {', '.join(returned_sequence[:8])}",
                            detail=f"Missing identifiers: {', '.join(missing[:12]) or 'none'}. Unexpected identifiers: {', '.join(added[:12]) or 'none'}.",
                        )
                    )
            else:
                findings.append(
                    _finding(
                        category="workbook_structure",
                        code="kpi_sheet_mapping_changed",
                        title="Returned KPI table is not on the expected worksheet",
                        severity="critical",
                        expected=original_kpi.sheet,
                        actual=returned_kpi.sheet,
                    )
                )

        for original_name, returned_name in mapping.items():
            sheet_findings, sheet_valid_changes = _compare_sheet_cells(
                original[original_name],
                returned[returned_name],
                original_kpi,
                returned_kpi,
            )
            findings.extend(sheet_findings)
            valid_changes.extend(sheet_valid_changes)

        findings.extend(
            _compare_dependency_objects(original, returned, mapping, original_path, returned_path)
        )
        symptoms = _scan_symptoms(returned)

        coverage_notes = [
            "Compared worksheet inventory/order/visibility, populated cell values and formulas, KPI row/header structure, merged ranges, data validation, Excel tables, user-defined names, and external workbook-link targets.",
            "Formula cached results, calculation chains, visual formatting, charts, shapes/images, comments, conditional formatting, print/view state, Pivot internals, Power Query, and data-model internals are outside V1 scope.",
            "KPI completeness is not scored in V1 because mandatory versus optional inputs have not been defined.",
            "Authorized input detection is based on the original KPI table: period-like headers plus an unchanged KPI identity at the same row.",
        ]
        if original_kpi is None:
            coverage_notes.append(
                "No KPI header could be detected in the original workbook; authorized input validation is indeterminate and all observed cell changes are treated as protected."
            )
        elif not original_kpi.input_columns:
            coverage_notes.append(
                "The KPI header was found, but no period input columns were recognized; no cell changes were treated as authorized input."
            )
        if returned_kpi is None:
            coverage_notes.append("No KPI header could be detected in the returned workbook.")

        primary = [item for item in findings if item["category"] != "invalid_input"]
        invalid = [item for item in findings if item["category"] == "invalid_input"]
        grouped_findings = group_findings(primary, sample_limit=sample_limit)
        grouped_invalid = group_findings(invalid, sample_limit=sample_limit)
        grouped_valid = group_findings(valid_changes, sample_limit=sample_limit)
        grouped_symptoms = group_findings(symptoms, sample_limit=sample_limit)

        if primary:
            integrity_status = "FAIL"
        elif original_kpi is None or returned_kpi is None or not original_kpi.input_columns:
            integrity_status = "INDETERMINATE"
        else:
            integrity_status = "PASS"
        input_status = "INVALID" if invalid else (
            "INDETERMINATE" if original_kpi is None or returned_kpi is None else "VALID"
        )
        status = "FAIL" if "FAIL" in {integrity_status, input_status} or input_status == "INVALID" else integrity_status

        category_counts: dict[str, int] = {}
        for item in findings:
            category_counts[item["category"]] = category_counts.get(item["category"], 0) + 1

        report = {
            "schema_version": 1,
            "country": country,
            "status": status,
            "integrity_status": integrity_status,
            "input_status": input_status,
            "original_file": str(original_path),
            "returned_file": str(returned_path),
            "original_sha256": original_hash,
            "returned_sha256": returned_hash,
            "kpi_sheet": original_kpi.sheet if original_kpi else "Not detected",
            "kpi_header_row": original_kpi.header_row if original_kpi else None,
            "kpi_input_columns": len(original_kpi.input_columns) if original_kpi else 0,
            "summary": {
                "finding_groups": len(grouped_findings) + len(grouped_invalid),
                "primary_deviations": len(primary),
                "invalid_inputs": len(invalid),
                "valid_changes": len(valid_changes),
                "symptoms": len(symptoms),
                **category_counts,
            },
            "groups": grouped_findings,
            "invalid_input_groups": grouped_invalid,
            "valid_change_groups": grouped_valid,
            "symptom_groups": grouped_symptoms,
            "coverage_notes": coverage_notes,
            "report_file": "",
        }
        return report
    finally:
        original.close()
        returned.close()
