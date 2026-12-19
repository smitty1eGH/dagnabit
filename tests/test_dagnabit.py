"""CRUD, workbook layout, and round-trip tests for DagNabit."""

import json
from pathlib import Path
from typing import Any

import pytest
from openpyxl import load_workbook

from dagnabit.dagnabit import (
    DagNabit,
    create_documents,
    delete_document,
    review_document_index,
    review_documents,
    update_document,
)
from dagnabit.workbookholder import (
    INDEX_COLUMNS,
    MANIFEST_COLUMNS,
    MANIFEST_SHEET,
    DagNabitError,
    DocumentNotFoundError,
    UnwritableWorkbookError,
    WorkBookHolder,
)

SAMPLE = Path(__file__).resolve().parent / "data" / "sample.json"
ORIGINAL = json.loads(SAMPLE.read_text(encoding="utf-8"))
DATA_HEADERS = (
    "doc_id",
    "row_id",
    "key0",
    "val0",
    "note0",
    "key1",
    "val1",
    "note1",
    "key2",
    "val2",
    "note2",
)


def _rows(path: Path, sheet: str) -> list[tuple[Any, ...]]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        return [tuple(row) for row in workbook[sheet].iter_rows(values_only=True)]
    finally:
        workbook.close()


def _header(path: Path, sheet: str) -> tuple[Any, ...]:
    return _rows(path, sheet)[0]


def _write_json(directory: Path, name: str, payload: Any) -> Path:
    source = directory / name
    source.write_text(json.dumps(payload), encoding="utf-8")
    return source


def test_create_sample_layout(tmp_path: Path) -> None:
    before = SAMPLE.read_bytes()
    book = tmp_path / "book.xlsx"
    ids = create_documents(book, [SAMPLE], description="sample fixture")
    assert ids == [1]
    assert SAMPLE.read_bytes() == before

    workbook = load_workbook(book)
    try:
        assert workbook.sheetnames == [MANIFEST_SHEET, "json_index", "json"]
        assert workbook[MANIFEST_SHEET].freeze_panes == "A2"
        assert workbook["json"].freeze_panes == "A2"
        assert workbook["json_index"].freeze_panes == "A2"
    finally:
        workbook.close()

    assert _header(book, MANIFEST_SHEET) == MANIFEST_COLUMNS
    assert _header(book, "json_index") == INDEX_COLUMNS
    assert _header(book, "json") == DATA_HEADERS

    manifest = review_documents(book)
    assert len(manifest) == 1
    row = manifest[0]
    assert row["doc_id"] == 1
    assert row["tab_name"] == "json"
    assert row["file_name"] == "sample.json"
    assert Path(str(row["source_path"])) == SAMPLE.resolve()
    assert row["description"] == "sample fixture"
    assert row["ingest_timestamp"] == row["update_timestamp"]
    assert str(row["ingest_timestamp"]).endswith("Z")

    data = _rows(book, "json")
    assert len(data) - 1 == 46
    body = data[1:]
    by_key = {
        record[2]: record
        for record in body
        if record[2] not in (None, "{", "}", "[", "]")
    }
    assert by_key["stringBasic"][3] == "Hello, world!"
    assert by_key["stringEmpty"][3] == '""'
    assert by_key["booleanTrue"][3] == "true"
    assert by_key["nullValue"][3] == "null"
    assert by_key["emptyObject"][3] == "{}"
    assert by_key["emptyArray"][3] == "[]"
    created = next(record for record in body if record[8] == "created")
    assert created[2] is None and created[5] is None
    assert created[9] == "2026-11-21T21:30:00Z"
    nested_id = next(record for record in body if record[5] == "id")
    assert nested_id[6] == 101


def test_index_ranges_cover_nested_keys(tmp_path: Path) -> None:
    book = tmp_path / "book.xlsx"
    create_documents(book, [SAMPLE])
    indexed = review_document_index(book, 1)
    by_key = {str(row["key_value"]): row for row in indexed}
    expected = {
        "$",
        "stringBasic",
        "nestedObject",
        "nestedObject.id",
        "nestedObject.metadata",
        "nestedObject.metadata.created",
        "nestedObject.metadata.owner",
        "emptyObject",
        "emptyArray",
        "homogeneousArray",
        "homogeneousArray[0]",
        "homogeneousArray[2]",
        "mixedArray",
        "mixedArray[4]",
        "mixedArray[4].nestedInArray",
        "mixedArray[5]",
        "mixedArray[5][2]",
    }
    assert expected <= set(by_key)
    data_rows = len(_rows(book, "json")) - 1
    assert by_key["$"]["key_row_id_beg"] == 1
    assert by_key["$"]["key_row_id_end"] == data_rows
    assert (
        by_key["stringBasic"]["key_row_id_beg"]
        == by_key["stringBasic"]["key_row_id_end"]
    )
    assert (
        by_key["emptyObject"]["key_row_id_beg"]
        == by_key["emptyObject"]["key_row_id_end"]
    )
    assert (
        by_key["emptyArray"]["key_row_id_beg"] == by_key["emptyArray"]["key_row_id_end"]
    )
    nested = by_key["nestedObject"]
    metadata = by_key["nestedObject.metadata"]
    created = by_key["nestedObject.metadata.created"]
    assert nested["key_row_id_beg"] < metadata["key_row_id_beg"]
    assert metadata["key_row_id_beg"] <= created["key_row_id_beg"]
    assert (
        created["key_row_id_end"]
        <= metadata["key_row_id_end"]
        <= nested["key_row_id_end"]
    )
    assert (
        by_key["homogeneousArray[0]"]["key_row_id_beg"]
        == by_key["homogeneousArray[0]"]["key_row_id_end"]
    )
    assert all(row["doc_id"] == 1 for row in indexed)
    assert all(row["key_row_id_beg"] <= row["key_row_id_end"] for row in indexed)


def test_round_trip_sample_and_edited_cell(tmp_path: Path) -> None:
    book = tmp_path / "book.xlsx"
    create_documents(book, [SAMPLE])
    exported = tmp_path / "exported.json"
    update_document(book, 1, exported)
    assert json.loads(exported.read_text(encoding="utf-8")) == ORIGINAL

    workbook = load_workbook(book)
    try:
        sheet = workbook["json"]
        headers = [cell.value for cell in sheet[1]]
        key_col = headers.index("key0") + 1
        value_col = headers.index("val0") + 1
        for row_idx in range(2, sheet.max_row + 1):
            if sheet.cell(row_idx, key_col).value == "stringBasic":
                sheet.cell(row_idx, value_col).value = "Hello, DagNabit"
                break
        else:
            raise AssertionError("stringBasic was not stored")
        workbook.save(book)
    finally:
        workbook.close()

    edited = tmp_path / "edited.json"
    update_document(book, 1, edited)
    payload = json.loads(edited.read_text(encoding="utf-8"))
    assert payload["stringBasic"] == "Hello, DagNabit"
    payload["stringBasic"] = ORIGINAL["stringBasic"]
    assert payload == ORIGINAL


@pytest.mark.parametrize(
    "payload",
    [
        {},
        [],
        {"last": "", "emptyObj": {}, "emptyArr": []},
        {"arr": [{}, [], 1, {"a": ""}]},
        [1, {"b": None}, []],
        {"formula": "=1+2", "text": "ok"},
        {"n": 1, "m": -2.5},
    ],
)
def test_round_trip_shapes(tmp_path: Path, payload: Any) -> None:
    source = _write_json(tmp_path, "doc.json", payload)
    book = tmp_path / "book.xlsx"
    create_documents(book, [source])
    exported = tmp_path / "out.json"
    update_document(book, 1, exported)
    assert json.loads(exported.read_text(encoding="utf-8")) == payload


def test_append_assigns_new_ids_and_extends_headers(tmp_path: Path) -> None:
    shallow = _write_json(tmp_path, "shallow.json", {"a": 1})
    book = tmp_path / "book.xlsx"
    assert create_documents(book, [shallow]) == [1]
    assert _header(book, "json") == ("doc_id", "row_id", "key0", "val0", "note0")
    assert create_documents(book, [SAMPLE]) == [2]
    assert _header(book, "json") == DATA_HEADERS
    exported = tmp_path / "shallow-out.json"
    update_document(book, 1, exported)
    assert json.loads(exported.read_text(encoding="utf-8")) == {"a": 1}
    sample_out = tmp_path / "sample-out.json"
    update_document(book, 2, sample_out)
    assert json.loads(sample_out.read_text(encoding="utf-8")) == ORIGINAL


def test_update_rewrites_source_and_records_new_path(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    calls = {"n": 0}

    def clock() -> str:
        calls["n"] += 1
        return f"2026-04-{calls['n']:02d}T00:00:00Z"

    monkeypatch.setattr("dagnabit.dagnabit.utc_now", clock)
    source = tmp_path / "sample.json"
    source.write_text(SAMPLE.read_text(encoding="utf-8"), encoding="utf-8")
    book = tmp_path / "book.xlsx"
    create_documents(book, [source], description="kept")
    written = update_document(book, 1)
    assert written == source.resolve()
    assert json.loads(source.read_text(encoding="utf-8")) == ORIGINAL
    manifest = review_documents(book)[0]
    assert manifest["ingest_timestamp"] == "2026-04-01T00:00:00Z"
    assert manifest["update_timestamp"] == "2026-04-02T00:00:00Z"
    assert manifest["file_name"] == "sample.json"
    assert manifest["description"] == "kept"

    external = tmp_path / "elsewhere" / "renamed.json"
    with pytest.raises(DagNabitError, match="does not exist"):
        update_document(book, 1, external)
    external.parent.mkdir()
    update_document(book, 1, external)
    moved = review_documents(book)[0]
    assert moved["file_name"] == "renamed.json"
    assert Path(str(moved["source_path"])) == external.resolve()
    assert json.loads(external.read_text(encoding="utf-8")) == ORIGINAL


def test_delete_removes_doc_from_every_sheet(tmp_path: Path) -> None:
    other = _write_json(tmp_path, "other.json", {"only": 1, "nested": {"a": [1, 2]}})
    book = tmp_path / "book.xlsx"
    create_documents(book, [SAMPLE, other])
    delete_document(book, 1)
    manifest = review_documents(book)
    assert [row["doc_id"] for row in manifest] == [2]
    assert manifest[0]["file_name"] == "other.json"
    for sheet in (MANIFEST_SHEET, "json", "json_index"):
        assert all(row[0] != 1 for row in _rows(book, sheet)[1:])
    survivor = tmp_path / "survivor.json"
    update_document(book, 2, survivor)
    assert json.loads(survivor.read_text(encoding="utf-8")) == {
        "only": 1,
        "nested": {"a": [1, 2]},
    }
    delete_document(book, 2)
    assert review_documents(book) == []
    workbook = load_workbook(book, read_only=True)
    try:
        assert workbook.sheetnames == [MANIFEST_SHEET]
    finally:
        workbook.close()
    with pytest.raises(DocumentNotFoundError):
        delete_document(book, 2)


def test_review_is_read_only_even_when_unwritable(tmp_path: Path) -> None:
    book = tmp_path / "book.xlsx"
    create_documents(book, [SAMPLE])
    before = book.read_bytes()
    stamp = book.stat().st_mtime_ns
    rows = review_documents(book)
    assert len(rows) == 1
    assert book.stat().st_mtime_ns == stamp
    assert book.read_bytes() == before
    book.chmod(0o444)
    try:
        assert review_document_index(book, 1)
        assert len(review_documents(book)) == 1
    finally:
        book.chmod(0o644)


def test_unwritable_targets_are_rejected(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    missing = tmp_path / "missing" / "book.xlsx"

    def refuse_read(self: Path, *args: object, **kwargs: object) -> str:
        raise AssertionError(f"read {self} before the writability check")

    monkeypatch.setattr(Path, "read_text", refuse_read)
    with pytest.raises(UnwritableWorkbookError, match="unwritable"):
        create_documents(missing, [SAMPLE])
    assert not missing.exists()
    monkeypatch.undo()

    locked = tmp_path / "locked"
    locked.mkdir()
    target = locked / "book.xlsx"
    locked.chmod(0o555)
    try:
        with pytest.raises(UnwritableWorkbookError, match="unwritable"):
            create_documents(target, [SAMPLE])
        assert not target.exists()
    finally:
        locked.chmod(0o755)

    existing = tmp_path / "book.xlsx"
    create_documents(existing, [SAMPLE])
    original = existing.read_bytes()
    existing.chmod(0o444)
    try:
        with pytest.raises(UnwritableWorkbookError, match="unwritable"):
            create_documents(existing, [SAMPLE])
        assert existing.read_bytes() == original
    finally:
        existing.chmod(0o644)
    assert [row["doc_id"] for row in review_documents(existing)] == [1]


def test_invalid_json_does_not_create_workbook(tmp_path: Path) -> None:
    book = tmp_path / "book.xlsx"
    broken = _write_json(tmp_path, "broken.json", {"ok": 1})
    broken.write_text("{", encoding="utf-8")
    with pytest.raises(DagNabitError, match="invalid JSON"):
        create_documents(book, [broken])
    assert not book.exists()
    scalar = _write_json(tmp_path, "scalar.json", {"ok": 1})
    scalar.write_text("1", encoding="utf-8")
    with pytest.raises(DagNabitError, match="object or array"):
        create_documents(book, [scalar])
    assert not book.exists()
    with pytest.raises(DagNabitError, match="at least one"):
        create_documents(book, [])


def test_periodic_save_and_interruption(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    saves: list[int] = []
    original = WorkBookHolder.save

    def spy(self: WorkBookHolder) -> None:
        original(self)
        saves.append(len(self.manifest_rows()))

    monkeypatch.setattr(WorkBookHolder, "save", spy)
    book = tmp_path / "book.xlsx"
    sources = [SAMPLE, SAMPLE, SAMPLE, SAMPLE]
    create_documents(book, sources, periodic_save=True, save_every=2)
    assert saves == [2, 4]
    assert [row["doc_id"] for row in review_documents(book)] == [1, 2, 3, 4]

    saves.clear()
    quiet = tmp_path / "quiet.xlsx"
    create_documents(quiet, [SAMPLE, SAMPLE, SAMPLE], periodic_save=False, save_every=1)
    assert saves == [3]

    saves.clear()

    def interrupt(self: WorkBookHolder) -> None:
        original(self)
        saves.append(len(self.manifest_rows()))
        if len(saves) == 2:
            raise RuntimeError("interrupted")

    monkeypatch.setattr(WorkBookHolder, "save", interrupt)
    partial = tmp_path / "partial.xlsx"
    with pytest.raises(RuntimeError, match="interrupted"):
        create_documents(
            partial,
            [SAMPLE, SAMPLE, SAMPLE],
            periodic_save=True,
            save_every=1,
        )
    assert saves == [1, 2]
    assert [row["doc_id"] for row in review_documents(partial)] == [1, 2]


def test_tab_name_override_and_rejection(tmp_path: Path) -> None:
    book = tmp_path / "book.xlsx"
    create_documents(book, [SAMPLE], tab_name="payload")
    workbook = load_workbook(book, read_only=True)
    try:
        assert workbook.sheetnames == [MANIFEST_SHEET, "payload_index", "payload"]
    finally:
        workbook.close()
    with pytest.raises(DagNabitError, match="tab_name"):
        create_documents(book, [SAMPLE], tab_name="bad/name")
    with pytest.raises(DagNabitError, match="tab_name"):
        create_documents(book, [SAMPLE], tab_name="x" * 30)


def test_walk_and_direct_from_json_round_trip(tmp_path: Path) -> None:
    engine = DagNabit()
    walked = list(engine.walk_dag(ORIGINAL))
    assert len(walked) == 46
    assert max(item.depth for item in walked) == 3
    book = tmp_path / "direct.xlsx"
    with WorkBookHolder(book) as holder:
        assert engine.from_json(holder, [SAMPLE], periodic_save=True, save_every=1) == [
            1
        ]
    exported = tmp_path / "direct.json"
    assert json.loads(
        update_document(book, 1, exported).read_text(encoding="utf-8")
    ) == (ORIGINAL)
