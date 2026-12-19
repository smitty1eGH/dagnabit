"""Workbook storage for DagNabit.

The workbook has three kinds of sheets:

- ``dag_manifest`` lists every ingested document. ``doc_id`` is stored here
  so a document can still be removed after earlier rows are gone.
- ``{tab_name}_index`` stores the row span of each key in that document type.
- ``{tab_name}`` stores the indented key, value, and note cells.
"""

from __future__ import annotations

import os
import zipfile
from collections.abc import Sequence
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.utils.exceptions import IllegalCharacterError, InvalidFileException

MANIFEST_SHEET = "dag_manifest"
MANIFEST_COLUMNS = (
    "doc_id",
    "tab_name",
    "file_name",
    "source_path",
    "ingest_timestamp",
    "update_timestamp",
    "description",
)
INDEX_COLUMNS = (
    "doc_id",
    "key_value",
    "key_row_id_beg",
    "key_row_id_end",
)
_INVALID_SHEET_CHARS = set(r":\/?*[]")
_MAX_SHEET_NAME = 31


class DagNabitError(Exception):
    """A DagNabit operation could not be completed."""


class UnwritableWorkbookError(DagNabitError):
    """The target ``.xlsx`` file cannot be written."""


class DocumentNotFoundError(DagNabitError):
    """No ingested document has the requested ``doc_id``."""


def index_sheet_name(tab_name: str) -> str:
    return f"{tab_name}_index"


def validate_tab_name(name: str) -> str:
    """Return ``name`` when it can be used as a document-type sheet."""
    if not isinstance(name, str) or name != name.strip() or not name:
        raise DagNabitError(f"invalid tab_name: {name!r}")
    folded = name.casefold()
    if folded == MANIFEST_SHEET.casefold() or folded.endswith("_index"):
        raise DagNabitError(f"tab_name {name!r} is reserved")
    if any(char in _INVALID_SHEET_CHARS for char in name):
        raise DagNabitError(
            f"tab_name {name!r} contains characters Excel sheets cannot use"
        )
    if len(name) > _MAX_SHEET_NAME or len(index_sheet_name(name)) > _MAX_SHEET_NAME:
        raise DagNabitError(f"tab_name {name!r} is too long for an Excel sheet")
    return name


def ensure_writable(path: Path | str) -> Path:
    """Return the resolved workbook path, or raise when it cannot be written."""
    target = Path(path).expanduser().resolve()
    if target.suffix.lower() != ".xlsx":
        raise DagNabitError(f"workbook must be an .xlsx file: {target}")
    if target.exists():
        if not target.is_file() or not os.access(target, os.W_OK):
            raise UnwritableWorkbookError(f"target is unwritable: {target}")
        return target
    parent = target.parent
    if not parent.is_dir() or not os.access(parent, os.W_OK):
        raise UnwritableWorkbookError(f"target is unwritable: {target}")
    return target


def same_doc_id(cell: Any, doc_id: int) -> bool:
    if isinstance(cell, bool) or cell is None:
        return False
    if isinstance(cell, int):
        return cell == doc_id
    if isinstance(cell, float) and cell.is_integer():
        return int(cell) == doc_id
    if isinstance(cell, str) and cell.strip().isdigit():
        return int(cell.strip()) == doc_id
    return False


def sheet_header(ws: Any) -> list[Any]:
    rows = ws.iter_rows(min_row=1, max_row=1, values_only=True)
    header = next(rows, None)
    if header is None:
        return []
    values = list(header)
    while values and values[-1] is None:
        values.pop()
    return values


def _keep_text(cell: Any) -> None:
    if isinstance(cell.value, str) and cell.value.startswith("="):
        cell.data_type = "s"


def _first_row_blank(ws: Any) -> bool:
    """A new worksheet reports ``max_row == 1`` before any value is stored."""
    if ws.max_row > 1:
        return False
    for row in ws.iter_rows(min_row=1, max_row=1):
        return all(cell.value is None for cell in row)
    return True


def write_header(ws: Any, headers: Sequence[Any]) -> None:
    """Write ``headers`` on row 1.

    ``Worksheet.append`` starts at row 2 on a fresh sheet because that sheet
    already counts the empty first row. Headers have to be written in place.
    """
    if _first_row_blank(ws):
        for column, title in enumerate(headers, start=1):
            _keep_text(ws.cell(1, column, title))
    else:
        append_row(ws, headers)
    ws.freeze_panes = "A2"


def append_row(ws: Any, values: Sequence[Any]) -> None:
    """Append ``values``, keeping strings that start with ``=`` as text."""
    try:
        ws.append(list(values))
    except IllegalCharacterError as exc:
        raise DagNabitError(
            f"document contains a character Excel cannot store: {exc}"
        ) from exc
    for cell in ws[ws.max_row]:
        _keep_text(cell)


@dataclass
class WorkBookHolder:
    """Open, create, and update a DagNabit workbook.

    ``read_only`` skips the writability check and never saves. Create and
    other mutating commands leave it false so an unwritable target fails
    before any document is ingested.
    """

    wb_path: Path
    read_only: bool = False
    wb: Any = field(init=False, repr=False)
    ws: Any = field(init=False, repr=False)

    def __post_init__(self) -> None:
        if self.read_only:
            self.wb_path = Path(self.wb_path).expanduser().resolve()
            if not self.wb_path.is_file():
                raise DagNabitError(f"workbook not found: {self.wb_path}")
        else:
            self.wb_path = ensure_writable(self.wb_path)
        if self.wb_path.is_file():
            try:
                self.wb = load_workbook(self.wb_path)
            except (InvalidFileException, zipfile.BadZipFile, OSError, KeyError) as exc:
                raise DagNabitError(
                    f"cannot open workbook {self.wb_path}: {exc}"
                ) from exc
        elif self.read_only:
            raise DagNabitError(f"workbook not found: {self.wb_path}")
        else:
            self.wb = Workbook()
        self._ensure_manifest()

    def __enter__(self) -> WorkBookHolder:
        return self

    def __exit__(self, *exc: object) -> None:
        self.close()

    def close(self) -> None:
        workbook = getattr(self, "wb", None)
        if workbook is not None:
            workbook.close()

    def save(self) -> None:
        if self.read_only:
            raise UnwritableWorkbookError(f"target is unwritable: {self.wb_path}")
        if MANIFEST_SHEET in self.wb.sheetnames:
            self.wb.active = self.wb.sheetnames.index(MANIFEST_SHEET)
        try:
            self.wb.save(self.wb_path)
        except OSError as exc:
            raise UnwritableWorkbookError(
                f"target is unwritable: {self.wb_path}"
            ) from exc

    def _ensure_manifest(self) -> None:
        if MANIFEST_SHEET not in self.wb.sheetnames:
            if self.read_only:
                raise DagNabitError(f"{self.wb_path} has no {MANIFEST_SHEET} sheet")
            default = (
                self.wb.sheetnames == ["Sheet"] and self.wb["Sheet"]["A1"].value is None
            )
            if default and self.wb["Sheet"].max_row == 1:
                ws = self.wb.active
                ws.title = MANIFEST_SHEET
            else:
                ws = self.wb.create_sheet(MANIFEST_SHEET, 0)
            write_header(ws, MANIFEST_COLUMNS)
            self.ws = ws
            return
        ws = self.wb[MANIFEST_SHEET]
        header = sheet_header(ws)
        if list(header) != list(MANIFEST_COLUMNS):
            raise DagNabitError(
                f"{self.wb_path} dag_manifest columns do not match this workbook format"
            )
        self.ws = ws

    @property
    def title(self) -> str:
        return self.ws.title

    @title.setter
    def title(self, new_title: str) -> None:
        self.ws.title = new_title

    def canonical_sheet_name(self, name: str) -> str:
        for existing in self.wb.sheetnames:
            if existing.casefold() == name.casefold():
                return existing
        return name

    def normalize_tab_name(self, tab_name: str) -> str:
        return self.canonical_sheet_name(validate_tab_name(tab_name))

    def ensure_sheet(self, name: str, headers: Sequence[str]) -> Any:
        name = self.canonical_sheet_name(name)
        wanted = list(headers)
        if name not in self.wb.sheetnames:
            if self.read_only:
                raise DagNabitError(f"workbook is missing sheet {name}")
            ws = self.wb.create_sheet(name)
            write_header(ws, wanted)
            return ws
        ws = self.wb[name]
        current = sheet_header(ws)
        if current == wanted:
            return ws
        if len(wanted) > len(current) and wanted[: len(current)] == current:
            if self.read_only:
                raise DagNabitError(f"workbook is missing columns on {name}")
            for column, title in enumerate(
                wanted[len(current) :], start=len(current) + 1
            ):
                ws.cell(1, column, title)
            return ws
        if len(current) > len(wanted) and current[: len(wanted)] == wanted:
            return ws
        raise DagNabitError(f"sheet {name} has unexpected columns: {current}")

    def records(self, sheet_name: str) -> list[dict[str, Any]]:
        if sheet_name not in self.wb.sheetnames:
            return []
        ws = self.wb[sheet_name]
        header = sheet_header(ws)
        if not header:
            return []
        found: list[dict[str, Any]] = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row is None or all(cell is None for cell in row):
                continue
            found.append(
                {
                    str(column): row[index] if index < len(row) else None
                    for index, column in enumerate(header)
                }
            )
        return found

    def manifest_rows(self) -> list[dict[str, Any]]:
        return self.records(MANIFEST_SHEET)

    def manifest_by_id(self, doc_id: int) -> dict[str, Any] | None:
        for row in self.manifest_rows():
            if same_doc_id(row.get("doc_id"), doc_id):
                return row
        return None

    def next_doc_id(self) -> int:
        current: list[int] = []
        for row in self.manifest_rows():
            cell = row.get("doc_id")
            if isinstance(cell, bool) or cell is None:
                continue
            try:
                current.append(int(cell))
            except TypeError, ValueError:
                continue
        return max(current, default=0) + 1

    def update_manifest(self, doc_id: int, **fields: Any) -> None:
        ws = self.wb[MANIFEST_SHEET]
        header = sheet_header(ws)
        columns = {str(name): index + 1 for index, name in enumerate(header)}
        unknown = sorted(set(fields) - set(columns))
        if unknown:
            raise DagNabitError(f"unknown manifest fields: {unknown}")
        id_column = columns["doc_id"]
        for row_idx in range(2, ws.max_row + 1):
            if same_doc_id(ws.cell(row_idx, id_column).value, doc_id):
                for name, value in fields.items():
                    ws.cell(row_idx, columns[name]).value = value
                return
        raise DocumentNotFoundError(f"doc_id {doc_id} not found")

    def delete_doc_id(self, doc_id: int) -> None:
        removed = False
        for name in list(self.wb.sheetnames):
            ws = self.wb[name]
            header = sheet_header(ws)
            if "doc_id" not in header:
                continue
            column = header.index("doc_id")
            doomed = [
                row_idx
                for row_idx, row in enumerate(
                    ws.iter_rows(min_row=2, values_only=True), start=2
                )
                if row is not None
                and column < len(row)
                and same_doc_id(row[column], doc_id)
            ]
            if name == MANIFEST_SHEET and doomed:
                removed = True
            for row_idx in reversed(doomed):
                ws.delete_rows(row_idx)
        if not removed:
            raise DocumentNotFoundError(f"doc_id {doc_id} not found")
        self.drop_empty_data_sheets()

    def drop_empty_data_sheets(self) -> None:
        for name in list(self.wb.sheetnames):
            if name == MANIFEST_SHEET or name.endswith("_index"):
                continue
            if _body_count(self.wb[name]) > 0:
                continue
            index_name = index_sheet_name(name)
            index_exists = index_name in self.wb.sheetnames
            index_empty = not index_exists or _body_count(self.wb[index_name]) == 0
            if not index_empty:
                continue
            if index_exists:
                del self.wb[index_name]
            del self.wb[name]


def _body_count(ws: Any) -> int:
    count = 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row is not None and any(cell is not None for cell in row):
            count += 1
    return count


@dataclass
class SheetDoc:
    """This describes documents being read to/from the sheet."""

    doc_name: str
    doc_id: int = 0
