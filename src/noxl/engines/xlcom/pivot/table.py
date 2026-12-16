"""
*`@file`* `engines/xlcom/pivot/table`
"""
from __future__ import annotations as _annotations
from enum import Enum
from pathlib import Path
from typing import (Final, Sequence, overload)
from lute import (LogMsg, get_logger, annotate)
from pyqi import Array, export, safe, Arbitrary
from noxl.types import ExcelAggregation, ExcelSortOptions
from .options import (CreateOptions, TableDestination, TableSource)
from win32com.client import CDispatch
from .field import (
    FieldType, 
    FilterFieldOptions, 
    AxisFieldOptions, 
    AxisFieldType,
    Fields
)
from .slicer import (SlicerType, SlicerOptions)
from noxl.constants.vba import (xlCompactRow, xlDatabase)
from noxl.models._cell import is_empty_cell_value, CellAddress
from noxl.engines.xlcom.types import (ComWorkbookSource, TableReference)
from .. import workbook
from ..session import (ExcelSession)

mlog = get_logger(Path(__file__).parent.parent.stem)


class _Omitted(Enum):
    ARGUMENT = 0
_OMITTED: Final = _Omitted.ARGUMENT


def refresh(pt: CDispatch | TableReference, *, save: bool = True) -> bool:
    if isinstance(pt, TableReference):
        with ExcelSession() as xl:
            wb = xl.resolve_wb_source(pt.wb_source)
            table = wb.Worksheets(pt.sheetname).PivotTables(pt.tablename)
            refreshed = bool(table.RefreshTable())
            if refreshed and save and not xl.is_readonly_workbook(wb):
                xl.save_workbook(wb)
            return refreshed
        return False
    else:
        return bool(pt.RefreshTable())


@overload
def create(options: CreateOptions, /) -> None: ...

@overload
def create(
    *,
    wb_source: ComWorkbookSource,
    src: TableSource,
    dst: TableDestination,
    fields: Fields,
    slicers: Arbitrary[str | SlicerOptions],
    sort: ExcelSortOptions | None = None,
    save_on_close: bool = True,
    row_grand: bool = True,
    col_grand: bool = True
) -> None: ...

def create(
    options: CreateOptions | _Omitted = _OMITTED,
    /,
    *,
    wb_source: ComWorkbookSource | _Omitted = _OMITTED,
    src: TableSource | _Omitted = _OMITTED,
    dst: TableDestination | _Omitted = _OMITTED,
    fields: Fields | _Omitted = _OMITTED,
    slicers: Arbitrary[str | SlicerOptions] | _Omitted = _OMITTED,
    sort: ExcelSortOptions | None | _Omitted = _OMITTED,
    save_on_close: bool | _Omitted = _OMITTED,
    row_grand: bool | _Omitted = _OMITTED,
    col_grand: bool | _Omitted = _OMITTED
) -> None:
    if options is _OMITTED:
        if (wb_source is _OMITTED 
            or src is _OMITTED 
        ):
            raise TypeError(LogMsg(
                "create() requires (wb_source: ComWorkbookSource) and (src: TableSource)"
                "when CreateOptions is not supplied"
            ))
        options = CreateOptions(
            wb_source=wb_source,
            src=src,
            dst=None if dst is _OMITTED else dst,
            fields=None if fields is _OMITTED else fields,
            slicers=None if slicers is _OMITTED else slicers,
            sort=None if sort is _OMITTED else sort,
            save_on_close=True if save_on_close is _OMITTED else save_on_close,
            row_grand=True if row_grand is _OMITTED else row_grand,
            col_grand=True if col_grand is _OMITTED else col_grand
        )
    elif any(arg is not _OMITTED for arg in (
        wb_source, src, dst, fields, slicers, sort, save_on_close, row_grand, col_grand
    )):
        raise TypeError("create() does not accept keywords with positional CreateOptions")

    try:
        with ExcelSession() as xl:
            wb = xl.resolve_wb_source(options.wb_source)
            src_data = options.src.resolve(wb)
            dst_ws = workbook.resolve_dst_sheet(
                wb, 
                options.dst.sheetname, 
                options.dst.use_existing_sheet
            )
            dst_addr = CellAddress.from_any(options.dst.addr)
            dst_cell: CDispatch = dst_ws.Cells(dst_addr.row, dst_addr.col)
            dst_cell_value = dst_cell.Value
            if (not is_empty_cell_value(dst_cell_value)):
                raise RuntimeError(LogMsg(
                    f"Destination cell is not empty or None",
                    f"@ sheet {options.dst.sheetname}",
                    f"@  cell {dst_addr.row=}, {dst_addr.col=}",
                    f"current value = {dst_cell_value}"
                ))
            dst_tablename: str=f"Table_R{dst_addr.row}C{dst_addr.col}"
            if options.dst.tablename is not None:
                existing_pivots: list[str] = [pt.Name for pt in dst_ws.PivotTables()]
                if options.dst.tablename in existing_pivots:
                    raise ValueError(
                        f"PivotTable '{options.dst.tablename}' already exists on sheet '{dst_ws.Name}'"
                    )
                dst_tablename = options.dst.tablename
            else:
                src_label: str
                if isinstance(src_data, str):
                    src_label = src_data
                else:
                    clean_addr: str = (
                        str(src_data.Address(False, False)) 
                        if not isinstance(src_data.Address, str) 
                        else src_data.Address
                        .replace(':', '_')
                        .replace(' ', '')
                    )
                    src_label = f"{src_data.Worksheet.Name}_{clean_addr}"
                dst_tablename = f"PivotTable_{src_label}_{dst_ws.PivotTables().Count + 1}"
            pivot_cache: CDispatch = wb.PivotCaches().Create(
                SourceType=xlDatabase, 
                SourceData=src_data,
                Version=8
            )
            pt: CDispatch = pivot_cache.CreatePivotTable(
                TableDestination=dst_cell,
                TableName=dst_tablename,
                DefaultVersion=8
            )
            pt.ColumnGrand = options.col_grand
            pt.RowGrand = options.row_grand
            pt.DisplayErrorString = False
            pt.DisplayNullString = True
            pt.NullString = ""
            pt.PageFieldOrder = 2
            pt.RowAxisLayout(xlCompactRow)
            xl.wait_for_idle()
            _handle_fields(pt, options.fields)
            xl.wait_for_idle()
            if (options.sort):
                pt.PivotFields(options.sort.on).AutoSort(
                    options.sort.order,
                    options.sort.by 
                    # TODO: for `sort.by`, maybe auto-handle when caller forgets 
                    # to prepend column name with aggregation fn name
                    # i.e. forgets to put "Sum of " for column "Stock Value"
                )
            if options.slicers:
                _handle_slicers(wb, dst_ws, pt, options.slicers)
            if options.save_on_close:
                xl.save_workbook(wb)
                xl.wait_for_idle()
            xl.close_workbook(wb, save_changes=False)
    except Exception as e:
        raise RuntimeError(LogMsg.err(
            e, 
            "Failed to create pivot table",
            notes=safe.readattr(e, "__notes__", missing_val=[]),
        )) from e

def _handle_fields(pt: CDispatch, fields: Fields, /) -> None:
    try:
        if (fields.rows): 
            _handle_axis_fields(pt, fields.rows, FieldType.ROW)
        if (fields.columns): 
            _handle_axis_fields(pt, fields.columns, FieldType.COLUMN)
        if (fields.filters):
            _handle_filter_fields(pt, fields.filters)
        if (fields.values): 
            Array.forEach(
                fields.values, 
                lambda f: pt.AddDataField(
                    pt.PivotFields(f.field),
                    f.display,
                    f.pivot_fn.code
                )
            )
    except Exception as e:
        e.add_note(f"Encountered error while setting pivot table fields")
        raise e

def _handle_axis_fields(
    pt: CDispatch, 
    fields: Sequence[AxisFieldOptions],
    /, 
    axis: AxisFieldType
) -> None:
    for i, f in enumerate(fields, start=1):
        pf = pt.PivotFields(f.field)
        pf.Orientation = axis
        pf.Position = i
        pf.LayoutForm = f.layout
        pf.RepeatLabels = f.repeat_labels
        if f.include_new_items_in_filter:
            pf.IncludeNewItemsInFilter = True
        pf.Subtotals = ExcelAggregation.to_subtotals_payload(*f.subtotals)
        if f.item_positions:
            pivot_items = set(Array.map(
                pf.PivotItems(), 
                lambda item: str(item.Value).casefold()
            ))
            for item, pos in f.item_positions.items():
                invalid_entry = (
                    not isinstance(pos, int) 
                    or str(item).casefold() not in pivot_items
                )
                if invalid_entry:
                    continue
                if pos < 1: pos = 1
                if pos > len(pivot_items): pos = len(pivot_items)
                pf.PivotItems(item).Position = pos
    for i in range(0, len(fields)-1, 1): 
        # exclude last element b/c will error if no subsequent fields ?
        f = fields[i]
        if f.show_detail is None: 
            continue
        pf = pt.PivotFields(f.field)
        pf.ShowDetail = f.show_detail

    return None

def _handle_filter_fields(
    pt: CDispatch, 
    fields: Sequence[FilterFieldOptions], 
    /
) -> None:
    for i, f in enumerate(fields, start=1):
        pf = pt.PivotFields(f.field)
        pf.Orientation = FieldType.FILTER
        pf.Position = i
        if f.enable_multiple_page_items is not None:
            pf.EnableMultiplePageItems = f.enable_multiple_page_items
        if f.selection:
            hidden_count: int = 0
            pf.EnableMultiplePageItems = True
            selection = set(Array.map(f.selection, lambda s: s.casefold()))
            pivot_items = list(pf.PivotItems())
            total_items = len(pivot_items)
            for item in pivot_items:
                if str(item.Value).casefold() in selection:
                    continue # default Visible=True
                if hidden_count >= total_items - 1:
                    mlog.debug(LogMsg(
                        "Reached limit for number of hidden PivotItems",
                        field=f.field,
                        selection=f"string[]<{len(f.selection)}> = {f.selection}",
                        num_pivot_items=total_items,
                        hidden_count=hidden_count
                    ))
                    break
                item.Visible = False
                hidden_count += 1
    return None

def _handle_slicers(
    wb: CDispatch,
    ws: CDispatch,
    pt: CDispatch,
    slicers: Sequence[SlicerOptions],
    /
) -> None:
    current_top: float = 20.0
    default_left: float = 500.0
    default_width: float = 180.0
    default_height: float = 200.0
    spacing: float = 15.0
    for i, slc in enumerate(slicers, start=1):
        try:
            slc_cache: CDispatch = wb.SlicerCaches.Add2(
                pt, 
                slc.field,
                SlicerCacheType=slc.type.value
            )
            pos = slc.position
            top = pos.top if pos else current_top
            left = pos.left if pos else default_left
            width = pos.width if pos else default_width
            height = pos.height if pos else (
                100.0 if slc.type == SlicerType.TIMELINE 
                else default_height
            )
            slc_cache.Slicers.Add(
                SlicerDestination=ws,
                Name=f"Slicer_{pt.Name}_{i}_{slc.field}",
                Caption=str(slc.caption or slc.field),
                Top=top,
                Left=left,
                Width=width,
                Height=height
            )
            if slc.selection:
                keys = {s.casefold() for s in slc.selection}
                for item in list(slc_cache.SlicerItems):
                    item.Selected = str(item.Name).casefold() in keys
            current_top += height + spacing
        except Exception as e:
            raise RuntimeError(LogMsg.err(e,
                f"Error handling SlicerOptions ({i} / {len(slicers)})",
                slicer_options=str(slc),
                wb=safe.readattr(wb, "FullName"),
                ws=safe.readattr(ws, "Name")
            )) from e



__all__ = export(refresh, create)