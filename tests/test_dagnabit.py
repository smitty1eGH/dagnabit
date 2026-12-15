import json
from itertools import pairwise
from pathlib import Path

from openpyxl import Workbook, load_workbook

from src.dagnabit.dagnabit import DagNabit, gen_kv_pair_from_sheet, to_json


def test_tson():
    """
    walk_dag outputs are (depth, key, value)

    """
    dn = DagNabit()

    input_docs = [Path("./tests/data/sample.json")]
    for sheet_row_id, doc in enumerate(input_docs, start=1):
        with open(doc) as f:
            j = json.loads(f.read())
            dn.nab_it(j, sheet_row_id)

    wb = Workbook()
    ws = wb.active
    ws.title = "sample_json"
    ws.append(dn.headers)
    for row in dn.out_rows:
        ws.append(row)
    ws.freeze_panes = "A2"
    wb.save(f"{input_docs[0]}.xlsx")


def test_rebuild():
    input_docs = [Path("./tests/data/sample.json.xlsx")]
    wb = load_workbook(input_docs[0], read_only=True, data_only=True)
    sheet = wb["sample_json"]

    out = []
    for i, ((kFirst, vFirst), (kSec, _)) in enumerate(
        pairwise(gen_kv_pair_from_sheet(sheet))
    ):
        use_val = to_json(i, kFirst, vFirst, kSec)
        print(f"{use_val=}")
        out.append(use_val)
    out.append("}")  # pairwise omits closing bracket
    j = "".join(out)
    wb.close()
    try:
        print(json.dumps(json.loads(j), indent=2))
    except json.decoder.JSONDecodeError as e:
        print(e)
        print(j)
