"""
*`@file`* `engines/pyxl/types`
"""
from pathlib import Path
from typing import (Any, Sequence, TypeAlias, TypeGuard)
from dataclasses import dataclass
from pyqi import export
from openpyxl.worksheet.table import (Table as PyxlTable)
from openpyxl.worksheet._read_only import (ReadOnlyWorksheet)
from openpyxl.worksheet._write_only import (WriteOnlyWorksheet)
from openpyxl.worksheet.worksheet import (Worksheet)
from openpyxl.workbook import (Workbook as PyxlWorkbook)
from noxl.models._workbook import WorkbookSource

from noxl.models.types import Row 
# temp import + export while remove 
# previous instances where Row is imported from this file


PyxlWorksheet: TypeAlias = Worksheet | ReadOnlyWorksheet

def is_pyxl_worksheet(value: Any, /) -> TypeGuard[PyxlWorksheet]:
    return isinstance(value, (Worksheet, ReadOnlyWorksheet))

PyxlWorkbookSource: TypeAlias = WorkbookSource[PyxlWorkbook]


def is_pyxl_workbook_source(value: Any,/) -> TypeGuard[PyxlWorkbookSource]:
    return isinstance(value, (str, Path, PyxlWorkbook))

@dataclass(frozen=True)
class PyxlSheetInfo: # TODO see if any other useful props...
    """ `(frozen=True)` """
    state: str
    index: int
    
    @property
    def is_hidden(self): 
        return "hidden" in self.state.lower()



__all__ = export(
    "Row", # temp
    "PyxlWorkbook",
    "PyxlTable",
    "WriteOnlyWorksheet",
    "PyxlWorksheet",
    "PyxlWorkbookSource",
    PyxlSheetInfo,
    is_pyxl_workbook_source,
    is_pyxl_worksheet,
)