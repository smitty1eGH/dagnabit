import json
from collections.abc import Iterator
from dataclasses import dataclass, field
from typing import Any

from openpyxl.cell.cell import _TYPES

# python -m pytest -s tests/test_dagnabit.py
#
#    TODO: factor out the workbook make the default a .csv dump
#    TODO: build doc tab and index the input documents by doc_id
#    TODO: capture the instance rows of the dictionaries and lists.
#    TODO: Allow row grouping
#    TODO: Allow column grouping, especially after YAML is brought
#            in and comments are supported
#    TODO: Allow pydantic validation of row extents

NOB = "***NOB***"
# TODO: make "note%s" an optional column at call-time
DEFAULT_COLS = ["doc_id", "row_id"]
LAYER_COLS = [
    "key%s",
    "value%s",
]  # each level adds a set of these columns
LEN_DEFAULT_COLS = len(DEFAULT_COLS)
LEN_LAYER_COLS = len(LAYER_COLS)
OPENERS = 2  # highest opener value in OBJECT_DELIMITERS
OBJECT_DELIMITERS = ("{", "[", "}", "]")


@dataclass
class WalkVal:
    depth: int
    key: str | None
    val: Any

    def get_prep(self, sheet_row_id: int, doc_row_id: int) -> Any:
        """Pull some logic from openpyxl.cell.cell and prep
          `self` for output to the spreadsheet.
        Build a prep list with enough spaces to position data correctly.
        TODO: have the opening/closing symbols build a list of extents
          and then group related rows.
        """
        t = type(self.val)
        if self.val is None:
            self.val = "null"
        dt = _TYPES.get(t, None)
        if dt == "b":
            self.val = str(self.val).lower()

        nuns = [None] * (LEN_LAYER_COLS * self.depth - LEN_DEFAULT_COLS)
        out = [sheet_row_id, doc_row_id, *nuns]
        if not self.key:  # list value
            out.extend((None, self.val))
        else:  # dict entry, or iterable open/close
            if self.key in OBJECT_DELIMITERS or self.val == NOB:
                out.extend((self.key, None))
            else:
                out.extend((self.key, self.val))
        return out


@dataclass
class DagNabit:
    """out_rows   output list of WalkVals in
    max_depth  how nested the doc is after ingesting
    headers    what this particular doc thinks the spreadsheet headers
                 should be
    doc_id  the offset within the sheet where this document begins
                 nominally 2, right after the header row
    """

    out_rows: list[WalkVal] = field(default_factory=list)
    max_depth: int = 0
    headers: list[str] = field(default_factory=list)
    doc_id: int = 1

    def __post_init__(self):
        self.headers = DEFAULT_COLS

    def nab_it(self, data: Any, doc_id: int):
        self.doc_id = doc_id
        for doc_row_id, walk_val in enumerate(self.walk_dag(data), start=1):
            self.out_rows.append(walk_val.get_prep(self.doc_id, doc_row_id))
            if walk_val.depth > self.max_depth:
                self.max_depth = walk_val.depth
                self.headers.extend([x % walk_val.depth for x in LAYER_COLS])

    def walk_dag(self, data: Any, depth: int = 1) -> Iterator[WalkVal]:
        def checked_object(v) -> str | None:
            """Check for dud objects and ensure we don't recurse if found."""
            if isinstance(v, dict):
                out = "{}" if len(v) == 0 else NOB
            elif isinstance(v, list):
                out = "[]" if len(v) == 0 else NOB
            else:
                out = v
            return out

        if isinstance(data, dict):
            yield WalkVal(depth, "{", "")
            for key, value in data.items():
                checked_key = checked_object(key)
                checked_value = checked_object(value)
                yield WalkVal(depth, checked_key, checked_value)
                if checked_value != "{}":
                    yield from self.walk_dag(value, depth + 1)
            yield WalkVal(depth, "}", "")

        elif isinstance(data, list):
            if data != []:
                yield WalkVal(depth, "[", "")
                for item in data:
                    checked_item = checked_object(item)
                    if checked_item != NOB:
                        yield WalkVal(depth, None, checked_item)
                    if checked_item != "[]":
                        yield from self.walk_dag(item, depth + 1)
                yield WalkVal(depth, "]", "")


def gen_kv_pair_from_sheet(sheet: Any) -> Any:
    max_depth = 0
    for sheet_row_id, row in enumerate(sheet.iter_rows(values_only=True)):
        if sheet_row_id == 0:
            max_depth = int((len(row) - LEN_DEFAULT_COLS) / 2)
        else:
            for i in range(max_depth):
                k = row[2 * i + LEN_DEFAULT_COLS]
                v = row[2 * i + LEN_DEFAULT_COLS + 1]
                if k is None and v is None:
                    continue
                else:
                    yield k, v


def to_json(i: int, kfirst: Any, vfirst: Any, ksec: Any) -> str:
    def get_key():
        """if the key value is not none or in object_delimiters,
        return it. json.dumps() quotes strings as required.
        """
        if kfirst in OBJECT_DELIMITERS:
            return kfirst
        else:
            return "" if kfirst is None else json.dumps(kfirst)

    def get_col():
        """whenever we're in a key/value pair, we need a colon."""
        if i == 0 or kfirst in OBJECT_DELIMITERS:
            return ""
        elif kfirst is None:
            return ""
        else:
            return ":"

    def get_val():
        """we have some fussy value situations to manage."""
        if isinstance(vfirst, str):
            if vfirst in ("true", "false", "null"):
                return vfirst
            elif vfirst in ("{}", "[]"):
                return vfirst[0:2]
            else:
                return json.dumps(vfirst)
        else:
            if kfirst in OBJECT_DELIMITERS:
                return "" if vfirst is None else vfirst
            elif kfirst is not None and ksec in OBJECT_DELIMITERS:
                return ""
            else:
                return '""' if vfirst is None else vfirst

    def get_com():
        """the comma situation is also more interesting than we'd prefer.
        we have one array of delimiters and are slicing it with a constant
        quite heavily here.
        """
        if kfirst not in OBJECT_DELIMITERS[:OPENERS] and ksec not in OBJECT_DELIMITERS:
            return ","
        elif kfirst is None and ksec in OBJECT_DELIMITERS[:OPENERS]:
            return ","
        elif (
            kfirst in OBJECT_DELIMITERS[OPENERS:]
            and ksec in OBJECT_DELIMITERS[:OPENERS]
        ):
            return ","
        else:
            return ""

    return f"{get_key()} {get_col()} {get_val()}{get_com()}"
