"""Command-line and REPL tests for DagNabit."""

import json
import shlex
import subprocess
import sys
from pathlib import Path

from click.testing import CliRunner

from dagnabit.dagnabit import cli
from dagnabit.workbookholder import MANIFEST_SHEET

SAMPLE = Path(__file__).resolve().parent / "data" / "sample.json"
ORIGINAL = json.loads(SAMPLE.read_text(encoding="utf-8"))


def _output(result: object) -> str:
    output = getattr(result, "output", "")
    stderr = getattr(result, "stderr", "") or ""
    return f"{output}\n{stderr}"


def test_help_lists_crud_commands(tmp_path: Path) -> None:
    book = tmp_path / "book.xlsx"
    runner = CliRunner()
    result = runner.invoke(cli, [str(book), "--help"])
    text = _output(result)
    assert result.exit_code == 0, text
    for name in ("create", "review", "update", "delete", "REPL"):
        assert name in text


def test_cli_crud_round_trip(tmp_path: Path) -> None:
    source = tmp_path / "sample.json"
    source.write_text(SAMPLE.read_text(encoding="utf-8"), encoding="utf-8")
    book = tmp_path / "book.xlsx"
    runner = CliRunner()

    created = runner.invoke(
        cli,
        [str(book), "create", "--description", "cli", "--save-every", "1", str(source)],
    )
    assert created.exit_code == 0, _output(created)
    assert "doc_id 1" in created.output

    reviewed = runner.invoke(cli, [str(book), "review"])
    assert reviewed.exit_code == 0, _output(reviewed)
    assert "DagNabit REPL" not in reviewed.output
    assert "sample.json" in reviewed.output
    assert "cli" in reviewed.output

    indexed = runner.invoke(cli, [str(book), "review", "--doc-id", "1"])
    assert indexed.exit_code == 0, _output(indexed)
    assert "nestedObject" in indexed.output
    assert "stringBasic" in indexed.output

    exported = tmp_path / "out.json"
    updated = runner.invoke(cli, [str(book), "update", "1", "--output", str(exported)])
    assert updated.exit_code == 0, _output(updated)
    assert json.loads(exported.read_text(encoding="utf-8")) == ORIGINAL

    deleted = runner.invoke(cli, [str(book), "delete", "1"])
    assert deleted.exit_code == 0, _output(deleted)
    empty = runner.invoke(cli, [str(book), "review"])
    assert empty.exit_code == 0, _output(empty)
    assert "no documents" in empty.output

    missing = runner.invoke(cli, [str(book), "delete", "1"])
    assert missing.exit_code != 0
    assert "not found" in _output(missing).lower()


def test_repl_crud_and_bad_commands(tmp_path: Path) -> None:
    folder = tmp_path / "a folder"
    folder.mkdir()
    source = folder / "sample.json"
    source.write_text(SAMPLE.read_text(encoding="utf-8"), encoding="utf-8")
    book = folder / "book.xlsx"
    exported = folder / "out.json"
    runner = CliRunner()
    session = "\n".join(
        [
            "help",
            "create",
            f"create {shlex.quote(str(source))}",
            "review",
            "review --doc-id 1",
            f"update 1 --output {shlex.quote(str(exported))}",
            "delete 1",
            "review",
            "exit",
        ]
    )
    result = runner.invoke(cli, [str(book)], input=session)
    text = _output(result)
    assert result.exit_code == 0, text
    assert "DagNabit REPL" in text
    assert "dagnabit>" in text
    assert "requires at least one" in text
    assert "doc_id 1" in text
    assert "sample.json" in text
    assert "nestedObject" in text
    assert exported.is_file()
    assert json.loads(exported.read_text(encoding="utf-8")) == ORIGINAL
    assert "no documents" in text
    assert source.read_bytes() == SAMPLE.read_bytes()


def test_unknown_command_does_not_start_repl(tmp_path: Path) -> None:
    book = tmp_path / "book.xlsx"
    result = CliRunner().invoke(cli, [str(book), "nope"])
    text = _output(result)
    assert result.exit_code != 0
    assert "DagNabit REPL" not in text


def test_cli_unwritable_target(tmp_path: Path) -> None:
    locked = tmp_path / "locked"
    locked.mkdir()
    target = locked / "book.xlsx"
    locked.chmod(0o555)
    try:
        result = CliRunner().invoke(cli, [str(target), "create", str(SAMPLE)])
        text = _output(result)
        assert result.exit_code != 0
        assert "unwritable" in text.lower()
        assert not target.exists()
    finally:
        locked.chmod(0o755)

    book = tmp_path / "book.xlsx"
    first = CliRunner().invoke(cli, [str(book), "create", str(SAMPLE)])
    assert first.exit_code == 0, _output(first)
    book.chmod(0o444)
    try:
        denied = CliRunner().invoke(cli, [str(book), "create", str(SAMPLE)])
        assert denied.exit_code != 0
        assert "unwritable" in _output(denied).lower()
    finally:
        book.chmod(0o644)
    reviewed = CliRunner().invoke(cli, [str(book), "review"])
    assert reviewed.exit_code == 0, _output(reviewed)
    lines = reviewed.output.splitlines()
    assert sum(line.startswith("1 ") for line in lines) == 1
    assert not any(line.startswith("2 ") for line in lines)


def test_cli_save_every_rejects_zero(tmp_path: Path) -> None:
    book = tmp_path / "book.xlsx"
    result = CliRunner().invoke(
        cli, [str(book), "create", "--save-every", "0", str(SAMPLE)]
    )
    assert result.exit_code != 0
    assert "positive" in _output(result).lower()
    assert not book.exists()


def test_module_and_console_script(tmp_path: Path) -> None:
    book = tmp_path / "book.xlsx"
    module = subprocess.run(
        [sys.executable, "-m", "dagnabit", str(book), "create", str(SAMPLE)],
        check=False,
        capture_output=True,
        text=True,
    )
    assert module.returncode == 0, module.stderr
    assert "doc_id 1" in module.stdout
    review = subprocess.run(
        [sys.executable, "-m", "dagnabit", str(book), "review"],
        check=False,
        capture_output=True,
        text=True,
    )
    assert review.returncode == 0, review.stderr
    assert MANIFEST_SHEET not in review.stderr
    assert "sample.json" in review.stdout

    script = Path(sys.executable).parent / "dagnabit"
    assert script.is_file(), script
    via_script = subprocess.run(
        [str(script), str(book), "review"],
        check=False,
        capture_output=True,
        text=True,
    )
    assert via_script.returncode == 0, via_script.stderr
    assert "sample.json" in via_script.stdout
