from dataclasses import dataclass
from pathlib import Path

from openpyxl import Workbook


@dataclass
class WorkBookHolder:
    """This class needs to be an engine that can
    1. List documents in a workbook
    2. Extract documents from a workbook
    """

    wb_path: Path

    @property
    def title(self):
        return self.ws.title

    @title.setter
    def title(self, new_title: str):
        self.ws.title = new_title

    def __post_init__(self):
        """We need to check wb_path and ensure that it is writable ahead of
        proceeding.
        """
        self.wb = Workbook()
        self.ws = self.wb.active


@dataclass
class SheetDoc:
    """This describes documents being read to/from the sheet."""

    doc_name: str
    doc_id: int = 0
