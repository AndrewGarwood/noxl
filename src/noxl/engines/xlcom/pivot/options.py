"""
*`@file`* `engines/xlcom/pivot/options`
"""
from __future__ import annotations
from dataclasses import (dataclass, field as _field)
from pyqi.types import Arbitrary
from win32com.client import (CDispatch)
from lute import (LogMsg)
from .slicer import (SlicerOptions, resolve_slicer_options)
from .field import (Fields)
from ..types import (ComWorkbookSource)
from noxl.types import (SheetRange, CellAddressLike, CellAddress, ExcelSortOptions)
from pyqi import export

# TODO: maybe incorporate Json.Serial if eventually want to read from config files...

@dataclass
class TableSource:
    """
    ```
    sheetname: str | None = None
    tablename: str | None = None
    origin: CellAddressLike | None = None
    num_rows: int | None = None
    num_cols: int | None = None
    range_obj: CDispatch | None = None
    range_spec: SheetRange | None = None

    resolve(self, wb: CDispatch, /) -> str | CDispatch: # get SourceData for `PivotCaches().Create(SourceData=...)`
    ```
    """
    sheetname: str | None = None
    tablename: str | None = None
    origin: CellAddressLike | None = None
    num_rows: int | None = None
    num_cols: int | None = None
    range_obj: CDispatch | None = None
    range_spec: SheetRange | None = None
    
    def __post_init__(self) -> None:
        if self.range_spec is not None:
            self.sheetname = self.range_spec.sheetname
            self.origin = self.range_spec.origin
            self.num_cols = self.range_spec.num_cols
    
    def resolve(self, wb: CDispatch, /) -> str | CDispatch:
        """
        Returns the exact COM object or string required by `PivotCaches().Create(SourceData=...)`.
        """
        try:
            # Path 1: Direct COM Range object
            if self.range_obj is not None:
                return self.range_obj
            # Path 2: Structured Excel Table (ListObject)
            if self.tablename is not None:
                if self.sheetname is not None:
                    ws: CDispatch = wb.Worksheets(self.sheetname)
                    # Return the COM Range of the table to guarantee exact grid binding
                    return ws.ListObjects(self.tablename).Range
                return self.tablename
            # Path 3: Coordinate origin expansion
            if (self.sheetname is None or self.origin is None):
                raise ValueError(
                    f"PivotTableSource requires either range_obj, tablename, or (sheetname + origin)."
                )
            ws: CDispatch = wb.Worksheets(self.sheetname)
            addr = CellAddress.from_any(self.origin)
            start_cell: CDispatch = ws.Cells(addr.row, addr.col)
            # If dimensions are explicit, use the excel_range utility
            if (self.num_rows is not None and self.num_cols is not None):
                end = addr.offset(rows=self.num_rows-1, cols=self.num_cols-1)
                return ws.Range(
                    start_cell,
                    ws.Cells(end.row, end.col)
                )
            return start_cell.CurrentRegion
        except Exception as e:
            raise RuntimeError(LogMsg.err(
                e, 
                self=str(self), 
                wb_name=getattr(wb, "Name", None)
            )) from e


@dataclass
class TableDestination():
    """
    ```
    sheetname: str = "Pivot"
    address: CellAddressLike = "A3"
    tablename: str | None = None
    use_existing_sheet: bool = False
    ```
    """
    sheetname: str = "Pivot"
    addr: CellAddressLike = "A3"
    tablename: str | None = None
    use_existing_sheet: bool = False

@dataclass
class CreateOptions:
    """
    ```
    wb_source: ComWorkbookSource
    src: PivotTableSource
    dst: PivotTableDestination
    fields: TableFieldOptions
    slicers: list[SlicerOptions]
    sort: ExcelSortOptions | None = None
    save_on_close: bool = True
    row_grand: bool = True
    col_grand: bool = True
    ```
    """
    wb_source: ComWorkbookSource
    #TODO, see if ExcelSession can/should acquire external com objects and store in ExcelSession._workbooks
    src: TableSource
    dst: TableDestination
    fields: Fields
    slicers: list[SlicerOptions]
    sort: ExcelSortOptions | None = None
    # repeat_labels: bool = True
    save_on_close: bool = True
    row_grand: bool = True
    col_grand: bool = True


    def __init__(
        self,    
        wb_source: ComWorkbookSource,
        src: TableSource,
        dst: TableDestination | None = None,
        fields: Fields | None = None,
        slicers: Arbitrary[str | SlicerOptions] | None = None,
        sort: ExcelSortOptions | None = None,
        save_on_close: bool = True,
        row_grand: bool = True,
        col_grand: bool = True,
    ): 
        self.wb_source = wb_source
        self.src = src
        self.dst = dst or TableDestination()
        self.fields = fields or Fields()
        self.slicers = resolve_slicer_options(slicers) if slicers else []
        self.sort = sort
        self.save_on_close = save_on_close
        self.row_grand = row_grand
        self.col_grand = col_grand

__all__ = export(TableSource, TableDestination, CreateOptions)