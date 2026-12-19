"""Flatten JSON documents into a DagNabit workbook and manage them from a CLI.

The program runs one CRUD command, or a REPL when the only argument is the
workbook path::

    dagnabit workbook.xlsx
    dagnabit workbook.xlsx create doc.json [doc.json ...]
    dagnabit workbook.xlsx review
    dagnabit workbook.xlsx update DOC_ID [--output PATH]
    dagnabit workbook.xlsx delete DOC_ID

Create checks that the ``.xlsx`` file can be written, reads each source into
JSON, then imports it with :meth:`DagNabit.from_json`. Documents of one type
share a data sheet and an index sheet. ``--save-every N`` writes the workbook
every N documents so an interrupted ingest keeps the documents saved so far.
"""

from __future__ import annotations

import json
import shlex
from collections.abc import Iterator, Sequence
from dataclasses import dataclass, field
from datetime import UTC, datetime
from itertools import pairwise
from pathlib import Path
from typing import Any

import click
from click.exceptions import Abort, ClickException

from dagnabit.workbookholder import (
    INDEX_COLUMNS,
    MANIFEST_COLUMNS,
    MANIFEST_SHEET,
    DagNabitError,
    DocumentNotFoundError,
    WorkBookHolder,
    append_row,
    ensure_writable,
    index_sheet_name,
    same_doc_id,
    validate_tab_name,
)

# TODO: default export to CSV as well as xlsx
# TODO: row and column grouping once YAML comments are supported
# TODO: pydantic validation of row extents

NOB = "***NOB***"
DEFAULT_COLS = ["doc_id", "row_id"]
LAYER_COLS = ["key%s", "val%s", "note%s"]
LEN_DEFAULT_COLS = len(DEFAULT_COLS)
LEN_LAYER_COLS = len(LAYER_COLS)
OPENERS = 2  # highest opener value in OBJECT_DELIMITERS
OBJECT_DELIMITERS = ("{", "[", "}", "]")
# Empty containers and empty strings are stored as these literal tokens so a
# later export can tell them from a blank cell.
LITERAL_TOKENS = ("{}", "[]", '""')

_REPL_ACTIVE = False


def utc_now() -> str:
    return datetime.now(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")


def layer_headers(max_depth: int) -> list[str]:
    headers = list(DEFAULT_COLS)
    for level in range(max_depth):
        headers.extend(pattern % level for pattern in LAYER_COLS)
    return headers


def workbook_path(path: Path | str) -> Path:
    return Path(path).expanduser().resolve()


@dataclass
class WalkVal:
    """One node from a source document, before it is placed on a data sheet."""

    depth: int
    key: str | None
    val: Any

    def get_prep(self, sheet_row_id: int, doc_row_id: int) -> list[Any]:
        """Place this node on the columns for its depth.

        ``sheet_row_id`` is the document id and ``doc_row_id`` is the row
        within that document. Deeper nodes are indented by leaving the
        shallower key/val/note layers empty.
        """
        is_delimiter = self.key in OBJECT_DELIMITERS
        if isinstance(self.val, bool):
            self.val = "true" if self.val else "false"
        elif not is_delimiter and self.val is None:
            self.val = "null"
        elif not is_delimiter and self.val == "":
            self.val = '""'

        padding = [None] * (LEN_LAYER_COLS * (self.depth - 1))
        if self.key is None:
            placed: tuple[Any, Any, Any] = (None, self.val, None)
        elif is_delimiter or self.val == NOB:
            placed = (self.key, None, None)
        else:
            placed = (self.key, self.val, None)
        return [sheet_row_id, doc_row_id, *padding, *placed]


@dataclass
class IndexEntry:
    """Row span of one key, including the rows of its nested value."""

    doc_id: int
    key_value: str
    key_row_id_beg: int
    key_row_id_end: int


@dataclass
class SourceDocument:
    """A JSON document that has already been read from disk."""

    source_path: Path
    data: Any
    file_name: str
    tab_name: str
    description: str = ""


def load_json_document(
    path: Path | str,
    *,
    tab_name: str | None = None,
    description: str = "",
) -> SourceDocument:
    """Read ``path`` into a JSON object or array."""
    source = Path(path)
    try:
        raw = source.read_text(encoding="utf-8")
    except OSError as exc:
        raise DagNabitError(f"cannot read {source}: {exc}") from exc
    try:
        data = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise DagNabitError(f"invalid JSON in {source}: {exc}") from exc
    if not isinstance(data, (dict, list)):
        raise DagNabitError(f"{source} must contain a JSON object or array")
    chosen = (
        tab_name
        if tab_name is not None
        else (source.suffix.lower().lstrip(".") or "json")
    )
    return SourceDocument(
        source_path=source.resolve(),
        data=data,
        file_name=source.name,
        tab_name=validate_tab_name(chosen),
        description=description,
    )


def build_index(walk_vals: list[WalkVal], doc_id: int) -> list[IndexEntry]:
    """Record each key's row span from a :meth:`DagNabit.walk_dag` walk.

    Paths use ``parent.child`` for objects and ``parent[i]`` for arrays.
    ``$`` covers the whole document.
    """
    entries: list[IndexEntry] = []
    cursor = 0

    def peek() -> WalkVal:
        if cursor >= len(walk_vals):
            raise DagNabitError("unexpected end of document while indexing")
        return walk_vals[cursor]

    def pop() -> tuple[WalkVal, int]:
        nonlocal cursor
        item = peek()
        cursor += 1
        return item, cursor

    def parse_object(path: str) -> tuple[int, int]:
        _, start = pop()
        while True:
            nxt = peek()
            if nxt.key == "}":
                _, end = pop()
                return start, end
            _item, key_row = pop()
            key_path = f"{path}.{_item.key}" if path else str(_item.key)
            entry = IndexEntry(doc_id, key_path, key_row, key_row)
            entries.append(entry)
            if _item.val == NOB:
                child = peek()
                if child.key == "{":
                    _, end = parse_object(key_path)
                elif child.key == "[":
                    _, end = parse_array(key_path)
                else:
                    raise DagNabitError(f"expected a nested value for {key_path}")
                entry.key_row_id_end = end

    def parse_array(path: str) -> tuple[int, int]:
        _, start = pop()
        index = 0
        while True:
            nxt = peek()
            if nxt.key == "]":
                _, end = pop()
                return start, end
            item_path = f"{path}[{index}]"
            if nxt.key == "{":
                entry = IndexEntry(doc_id, item_path, cursor + 1, cursor + 1)
                entries.append(entry)
                begin, end = parse_object(item_path)
                entry.key_row_id_beg = begin
                entry.key_row_id_end = end
            elif nxt.key == "[":
                entry = IndexEntry(doc_id, item_path, cursor + 1, cursor + 1)
                entries.append(entry)
                begin, end = parse_array(item_path)
                entry.key_row_id_beg = begin
                entry.key_row_id_end = end
            else:
                _item, item_row = pop()
                entries.append(IndexEntry(doc_id, item_path, item_row, item_row))
            index += 1

    if not walk_vals:
        return []
    root = IndexEntry(doc_id, "$", 1, 1)
    entries.append(root)
    opener = walk_vals[0].key
    if opener == "{":
        begin, end = parse_object("")
    elif opener == "[":
        begin, end = parse_array("")
    else:
        raise DagNabitError("JSON document must start with an object or array")
    root.key_row_id_beg = begin
    root.key_row_id_end = end
    if cursor != len(walk_vals):
        raise DagNabitError("index walk did not consume the whole document")
    return entries


@dataclass
class DagNabit:
    """Import JSON documents into a workbook and export them again.

    Rows are written to the workbook as each document is ingested rather than
    buffered in ``out_rows``.
    """

    out_rows: list[Any] = field(default_factory=list)
    max_depth: int = 0
    headers: list[str] = field(default_factory=list)
    doc_id: int = 1

    def __post_init__(self) -> None:
        self.headers = list(DEFAULT_COLS)

    def walk_dag(self, data: Any, depth: int = 1) -> Iterator[WalkVal]:
        """Yield a depth-first walk of a JSON object or array.

        Empty objects and arrays stay on the row that names them (``{}`` or
        ``[]``). Only non-empty containers are descended into.
        """

        def checked_object(value: Any) -> Any:
            """Replace a container with a literal or a descent marker."""
            if isinstance(value, dict):
                return "{}" if len(value) == 0 else NOB
            if isinstance(value, list):
                return "[]" if len(value) == 0 else NOB
            return value

        if isinstance(data, dict):
            yield WalkVal(depth, "{", "")
            for key, value in data.items():
                checked_key = checked_object(key)
                checked_value = checked_object(value)
                yield WalkVal(depth, checked_key, checked_value)
                if checked_value == NOB:
                    yield from self.walk_dag(value, depth + 1)
            yield WalkVal(depth, "}", "")
        elif isinstance(data, list):
            yield WalkVal(depth, "[", "")
            for item in data:
                checked_item = checked_object(item)
                if checked_item == NOB:
                    yield from self.walk_dag(item, depth + 1)
                else:
                    yield WalkVal(depth, None, checked_item)
            yield WalkVal(depth, "]", "")

    def from_json(
        self,
        wb: WorkBookHolder,
        input_docs: Sequence[Path | str | SourceDocument],
        doc_id: int = 1,
        *,
        periodic_save: bool = False,
        save_every: int = 1,
        description: str = "",
        tab_name: str | None = None,
    ) -> list[int]:
        """Import each document into ``wb`` and return the assigned ids.

        The target workbook must already be open. Callers that create the
        file check that it is writable before reading the sources. Each
        document is appended to ``dag_manifest``, indexed on
        ``{tab_name}_index``, and written to ``{tab_name}``.

        ``doc_id`` is the first id used when the workbook has no documents
        yet. Later ingests continue after the highest id already stored.
        When ``periodic_save`` is true, the workbook is saved every
        ``save_every`` documents.
        """
        if doc_id < 1:
            raise DagNabitError("doc_id must be a positive integer")
        if periodic_save and save_every < 1:
            raise DagNabitError("save_every must be a positive integer")
        documents = _coerce_documents(
            input_docs, tab_name=tab_name, description=description
        )
        if not documents:
            raise DagNabitError("no documents to ingest")

        next_id = doc_id if wb.next_doc_id() == 1 else wb.next_doc_id()
        assigned: list[int] = []
        saved_through = 0
        for count, document in enumerate(documents, start=1):
            self._write_document(wb, document, next_id)
            assigned.append(next_id)
            next_id += 1
            if periodic_save and count % save_every == 0:
                wb.save()
                saved_through = count
        if saved_through != len(documents):
            wb.save()
        return assigned

    def _write_document(
        self, wb: WorkBookHolder, document: SourceDocument, doc_id: int
    ) -> None:
        walk_vals = list(self.walk_dag(document.data))
        if not walk_vals:
            raise DagNabitError(
                f"{document.file_name} must contain a JSON object or array"
            )
        depth = max(item.depth for item in walk_vals)
        tab_name = wb.normalize_tab_name(document.tab_name)
        index_sheet = wb.ensure_sheet(index_sheet_name(tab_name), INDEX_COLUMNS)
        data_sheet = wb.ensure_sheet(tab_name, layer_headers(depth))
        tab_name = data_sheet.title
        entries = build_index(walk_vals, doc_id)
        for row_id, walk_val in enumerate(walk_vals, start=1):
            append_row(data_sheet, walk_val.get_prep(doc_id, row_id))
        for entry in entries:
            append_row(
                index_sheet,
                [
                    entry.doc_id,
                    entry.key_value,
                    entry.key_row_id_beg,
                    entry.key_row_id_end,
                ],
            )
        stamp = utc_now()
        append_row(
            wb.wb[MANIFEST_SHEET],
            [
                doc_id,
                tab_name,
                document.file_name,
                str(document.source_path),
                stamp,
                stamp,
                document.description,
            ],
        )
        self.doc_id = doc_id
        if depth > self.max_depth:
            self.max_depth = depth
            self.headers = layer_headers(depth)

    def review(self, wb: WorkBookHolder) -> list[dict[str, Any]]:
        """Return the ``dag_manifest`` rows. This does not write the file."""
        return wb.manifest_rows()

    def review_index(self, wb: WorkBookHolder, doc_id: int) -> list[dict[str, Any]]:
        """Return the index rows for one document."""
        manifest = wb.manifest_by_id(doc_id)
        if manifest is None:
            raise DocumentNotFoundError(f"doc_id {doc_id} not found")
        sheet_name = index_sheet_name(str(manifest["tab_name"]))
        return [
            row
            for row in wb.records(sheet_name)
            if same_doc_id(row.get("doc_id"), doc_id)
        ]

    def update(
        self,
        wb: WorkBookHolder,
        doc_id: int,
        output: Path | str | None = None,
    ) -> Path:
        """Write ``doc_id`` to its source path, or to ``output`` when given.

        The JSON is rebuilt from the data sheet, so edits made in the
        workbook are included. ``update_timestamp`` is refreshed. A new
        output path becomes the document's source path.
        """
        manifest = wb.manifest_by_id(doc_id)
        if manifest is None:
            raise DocumentNotFoundError(f"doc_id {doc_id} not found")
        tab_name = str(manifest["tab_name"])
        if tab_name not in wb.wb.sheetnames:
            raise DagNabitError(f"workbook is missing data sheet {tab_name}")
        text = self.to_json(wb.wb[tab_name], doc_id=doc_id)
        try:
            parsed = json.loads(text)
        except json.JSONDecodeError as exc:
            raise DagNabitError(
                f"could not reconstruct JSON for doc_id {doc_id}: {exc}"
            ) from exc
        if output is None:
            dest = Path(str(manifest["source_path"]))
        else:
            dest = Path(output).expanduser().resolve()
        if dest.resolve() == wb.wb_path.resolve():
            raise DagNabitError("refusing to overwrite the workbook with JSON")
        if not dest.parent.is_dir():
            raise DagNabitError(f"output directory does not exist: {dest.parent}")
        try:
            dest.write_text(
                json.dumps(parsed, indent=2, ensure_ascii=False) + "\n",
                encoding="utf-8",
            )
        except OSError as exc:
            raise DagNabitError(f"cannot write {dest}: {exc}") from exc
        fields: dict[str, Any] = {"update_timestamp": utc_now()}
        if output is not None:
            fields["source_path"] = str(dest)
            fields["file_name"] = dest.name
        wb.update_manifest(doc_id, **fields)
        wb.save()
        return dest

    def delete(self, wb: WorkBookHolder, doc_id: int) -> None:
        """Remove ``doc_id`` from the manifest, index, and data sheets."""
        wb.delete_doc_id(doc_id)
        wb.save()

    def to_json(self, sheet: Any, doc_id: int | None = None) -> str:
        """Rebuild JSON text for one document from a data sheet."""
        pairs = list(self.gen_kv_pair_from_sheet(sheet, doc_id))
        if not pairs:
            raise DagNabitError("document has no rows to export")
        fragments: list[str] = []
        for index, ((key_first, value_first), (key_second, _)) in enumerate(
            pairwise(pairs)
        ):
            fragments.append(
                self.get_out_row(index, key_first, value_first, key_second)
            )
        closer = pairs[-1][0]
        fragments.append(closer if closer in ("}", "]") else "}")
        return "".join(fragments)

    def gen_kv_pair_from_sheet(
        self, sheet: Any, doc_id: int | None = None
    ) -> Iterator[tuple[Any, Any]]:
        rows = sheet.iter_rows(values_only=True)
        header = next(rows, None)
        if header is None:
            return
        width = len(header)
        while width > 0 and header[width - 1] is None:
            width -= 1
        extra = width - LEN_DEFAULT_COLS
        if extra < 0 or extra % LEN_LAYER_COLS != 0:
            raise DagNabitError("data sheet columns are not key/val/note layers")
        layers = extra // LEN_LAYER_COLS
        for row in rows:
            if not row or all(cell is None for cell in row):
                continue
            if doc_id is not None and not same_doc_id(row[0], doc_id):
                continue
            for level in range(layers):
                base = LEN_DEFAULT_COLS + LEN_LAYER_COLS * level
                key = row[base] if base < len(row) else None
                value = row[base + 1] if base + 1 < len(row) else None
                if key is None and value is None:
                    continue
                yield key, value

    def get_out_row(self, i: int, kfirst: Any, vfirst: Any, ksec: Any) -> str:
        def get_key() -> str:
            """Return the key, quoted unless it is an object delimiter."""
            if kfirst in OBJECT_DELIMITERS:
                return str(kfirst)
            return "" if kfirst is None else json.dumps(kfirst)

        def get_col() -> str:
            """Insert a colon for a key/value pair."""
            if i == 0 or kfirst in OBJECT_DELIMITERS or kfirst is None:
                return ""
            return ":"

        def get_val() -> Any:
            """Format a cell value as a JSON token."""
            if isinstance(vfirst, str):
                if vfirst in ("true", "false", "null", *LITERAL_TOKENS):
                    return vfirst
                return json.dumps(vfirst)
            if kfirst in OBJECT_DELIMITERS:
                return "" if vfirst is None else vfirst
            # A blank value before ``{`` or ``[`` is a container marker.
            # A number or other scalar before ``}`` or ``]`` is still a value.
            if vfirst is None and kfirst is not None and ksec in OBJECT_DELIMITERS:
                return ""
            return '""' if vfirst is None else vfirst

        def get_com() -> str:
            """Insert a comma when another value follows in the same container."""
            if (
                kfirst not in OBJECT_DELIMITERS[:OPENERS]
                and ksec not in OBJECT_DELIMITERS
            ):
                return ","
            if kfirst is None and ksec in OBJECT_DELIMITERS[:OPENERS]:
                return ","
            if (
                kfirst in OBJECT_DELIMITERS[OPENERS:]
                and ksec in OBJECT_DELIMITERS[:OPENERS]
            ):
                return ","
            return ""

        return f"{get_key()} {get_col()} {get_val()}{get_com()}"


def _coerce_documents(
    input_docs: Sequence[Path | str | SourceDocument],
    *,
    tab_name: str | None,
    description: str,
) -> list[SourceDocument]:
    documents: list[SourceDocument] = []
    for doc in input_docs:
        if isinstance(doc, SourceDocument):
            documents.append(doc)
        else:
            documents.append(
                load_json_document(doc, tab_name=tab_name, description=description)
            )
    return documents


def create_documents(
    workbook: Path | str,
    sources: Sequence[Path | str],
    *,
    periodic_save: bool = False,
    save_every: int = 1,
    description: str = "",
    tab_name: str | None = None,
    doc_id: int = 1,
) -> list[int]:
    """Check the workbook, read each source, and import them in order."""
    if not sources:
        raise DagNabitError("create requires at least one JSON document")
    target = ensure_writable(workbook_path(workbook))
    documents = [
        load_json_document(source, tab_name=tab_name, description=description)
        for source in sources
    ]
    with WorkBookHolder(target) as holder:
        return DagNabit().from_json(
            holder,
            documents,
            doc_id,
            periodic_save=periodic_save,
            save_every=save_every,
        )


def review_documents(workbook: Path | str) -> list[dict[str, Any]]:
    """Return the manifest rows without modifying the workbook."""
    with WorkBookHolder(workbook_path(workbook), read_only=True) as holder:
        return DagNabit().review(holder)


def review_document_index(workbook: Path | str, doc_id: int) -> list[dict[str, Any]]:
    """Return one document's index rows without modifying the workbook."""
    with WorkBookHolder(workbook_path(workbook), read_only=True) as holder:
        return DagNabit().review_index(holder, doc_id)


def update_document(
    workbook: Path | str,
    doc_id: int,
    output: Path | str | None = None,
) -> Path:
    """Export ``doc_id`` to its source path or to ``output``."""
    with WorkBookHolder(workbook_path(workbook)) as holder:
        return DagNabit().update(holder, doc_id, output)


def delete_document(workbook: Path | str, doc_id: int) -> None:
    """Remove ``doc_id`` from every sheet."""
    with WorkBookHolder(workbook_path(workbook)) as holder:
        DagNabit().delete(holder, doc_id)


def format_table(
    rows: list[dict[str, Any]],
    columns: Sequence[str],
    *,
    empty: str = "no documents",
) -> str:
    if not rows:
        return empty
    rendered = [[_show(row.get(column)) for column in columns] for row in rows]
    widths = [len(column) for column in columns]
    for line in rendered:
        for index, cell in enumerate(line):
            widths[index] = max(widths[index], len(cell))

    def fmt(cells: Sequence[str]) -> str:
        return "  ".join(cell.ljust(widths[index]) for index, cell in enumerate(cells))

    return "\n".join([fmt(columns), *(fmt(line) for line in rendered)])


def _show(value: Any) -> str:
    if value is None:
        return ""
    return str(value)


REPL_HELP = """\
commands:
  create SOURCE [SOURCE ...] [--save-every N] [--description TEXT] [--tab-name NAME]
  review [--doc-id ID]
  update DOC_ID [--output PATH]
  delete DOC_ID
  help
  exit
"""


def _cli_error(exc: DagNabitError) -> ClickException:
    return ClickException(str(exc))


@click.group(invoke_without_command=True)
@click.argument("workbook", type=click.Path(path_type=Path, dir_okay=False))
@click.pass_context
def cli(ctx: click.Context, workbook: Path) -> None:
    """Manage JSON documents stored in a DagNabit workbook.

    With only WORKBOOK, start a REPL. Otherwise run create, review, update,
    or delete.
    """
    ctx.ensure_object(dict)
    ctx.obj["workbook"] = workbook
    if ctx.invoked_subcommand is None:
        if _REPL_ACTIVE:
            raise click.ClickException("enter a command, or 'exit' to leave the REPL")
        _repl(workbook)


@cli.command("create")
@click.argument(
    "sources",
    nargs=-1,
    type=click.Path(exists=True, dir_okay=False, path_type=Path),
)
@click.option(
    "--save-every",
    type=int,
    default=None,
    help="Save the workbook every N documents so an interrupted ingest can resume.",
)
@click.option(
    "--description", default="", help="Manifest description for each document."
)
@click.option(
    "--tab-name",
    default=None,
    help="Document type sheet. Defaults to the file extension.",
)
@click.pass_context
def create_cmd(
    ctx: click.Context,
    sources: tuple[Path, ...],
    save_every: int | None,
    description: str,
    tab_name: str | None,
) -> None:
    """Ingest JSON documents into the workbook."""
    if save_every is not None and save_every < 1:
        raise click.ClickException("--save-every must be a positive integer")
    try:
        ids = create_documents(
            ctx.obj["workbook"],
            sources,
            periodic_save=save_every is not None,
            save_every=save_every or 1,
            description=description,
            tab_name=tab_name,
        )
    except DagNabitError as exc:
        raise _cli_error(exc) from exc
    for doc_id, source in zip(ids, sources, strict=True):
        click.echo(f"ingested {source.name} as doc_id {doc_id}")


@cli.command("review")
@click.option(
    "--doc-id", type=int, default=None, help="Show index rows for one document."
)
@click.pass_context
def review_cmd(ctx: click.Context, doc_id: int | None) -> None:
    """Show the documents on dag_manifest, or one document's index."""
    try:
        if doc_id is None:
            rows = review_documents(ctx.obj["workbook"])
            click.echo(format_table(rows, MANIFEST_COLUMNS))
            return
        rows = review_document_index(ctx.obj["workbook"], doc_id)
        click.echo(
            format_table(
                rows, INDEX_COLUMNS, empty=f"no index rows for doc_id {doc_id}"
            )
        )
    except DagNabitError as exc:
        raise _cli_error(exc) from exc


@cli.command("update")
@click.argument("doc_id", type=int)
@click.option(
    "--output",
    "-o",
    type=click.Path(path_type=Path),
    default=None,
    help="Write the JSON here. Defaults to the document source path.",
)
@click.pass_context
def update_cmd(ctx: click.Context, doc_id: int, output: Path | None) -> None:
    """Write a document to its source path or to a new file."""
    try:
        dest = update_document(ctx.obj["workbook"], doc_id, output)
    except DagNabitError as exc:
        raise _cli_error(exc) from exc
    click.echo(f"wrote {dest}")


@cli.command("delete")
@click.argument("doc_id", type=int)
@click.pass_context
def delete_cmd(ctx: click.Context, doc_id: int) -> None:
    """Remove a document from every sheet."""
    try:
        delete_document(ctx.obj["workbook"], doc_id)
    except DagNabitError as exc:
        raise _cli_error(exc) from exc
    click.echo(f"deleted doc_id {doc_id}")


def _repl(workbook: Path) -> None:
    global _REPL_ACTIVE
    _REPL_ACTIVE = True
    click.echo(f"DagNabit REPL — {workbook}")
    click.echo("Commands: create, review, update, delete, help, exit")
    try:
        while True:
            try:
                line = input("dagnabit> ")
            except EOFError, KeyboardInterrupt:
                click.echo()
                return
            command = line.strip()
            if not command:
                continue
            if command in {"exit", "quit"}:
                return
            if command in {"help", "?"}:
                click.echo(REPL_HELP)
                continue
            try:
                cli.main(
                    args=[str(workbook), *shlex.split(command)],
                    prog_name="dagnabit",
                    standalone_mode=False,
                )
            except ClickException as exc:
                exc.show()
            except Abort:
                click.echo("aborted", err=True)
            except SystemExit:
                continue
    finally:
        _REPL_ACTIVE = False


def main() -> None:
    cli(prog_name="dagnabit")


if __name__ == "__main__":
    main()
