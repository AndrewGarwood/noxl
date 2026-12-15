"""
*`@file`* `services/writing/inplace`
- motivation: when have to conform to existing practice of using single excel file 
for a business process.
"""
from __future__ import annotations as _annotations
from pathlib import Path
import tempfile
from typing import (Any, Callable, Sequence, overload)
from openpyxl.worksheet.worksheet import Worksheet as PyxlWorksheet
from openpyxl.workbook import Workbook as PyxlWorkbook
from noxl.engines import pyxl, xlcom
from noxl.models import (SheetCopyEndpoint, SheetCopyRequest, SheetCopyResult)
from pyqi import (RetryOptions, Array, fs, require, Function)
from lute import (LogMsg, get_logger, annotate)

from .types import EndpointMetaDict, SkipRowReplacementPredicate
from .retry_save import save_with_retry

@overload
def replace_rows(
    options: SheetCopyRequest, 
    /,
    *,
    retry: RetryOptions | None = None,
    values_only: bool=True,
) -> Any: ...

@overload
def replace_rows(
    *,
    src: SheetCopyEndpoint,
    dst: SheetCopyEndpoint,
    retry: RetryOptions | None = None,
    values_only: bool=True,

) -> Any: ...


def replace_rows(
    options: SheetCopyRequest | None = None,
    /,
    src: SheetCopyEndpoint | None = None,
    dst: SheetCopyEndpoint | None = None,
    retry: RetryOptions | None = None,
    values_only: bool=True,
    cache: dict[str, dict[str, EndpointMetaDict]] | None = None,
    skip_condition: SkipRowReplacementPredicate | None = None,
):
    if Array.every((options, src, dst)):
        raise RuntimeError(LogMsg(
            f"Invalid arguments:",
            "providing values for each of `options`, `src`, and `dst` is not supported",
            "positional arg `options` is mutually exclusive with kwawrgs `src` and `dst`"
        ))
    src = options.src if options else src
    dst = options.dst if options else dst
    if (not src or not dst):
        raise ValueError(LogMsg(
            f"Invalid arguments",
            "Unable to resolve (src: SheetCopyEndpoint) and (dst: SheetCopyEndpoint)"
        ))
    retry = retry or RetryOptions(timeout=120, max_attempts=3)
    raise NotImplementedError()
    try:
        src_rows = pyxl.read_rows(
            src.path, 
            sheetname=src.sheetname, 
            origin=src.origin, 
            max_cols=src.num_cols, 
            values_only=values_only
        )
        if not src_rows:
            raise RuntimeError(LogMsg(
                f"list[Row] from src endpoint is empty"
            ))
        src_num_cols = max((len(r) for r in src_rows), default=0)
        num_cols_to_clear = (dst.num_cols if dst.num_cols is not None else src_num_cols)
        require.positive_integer(
            num_cols_to_clear, 
            f"num_cols_to_clear = dst.num_cols or max(len(r) for r in src_rows)"
        )
        if not cache: 
            cache = dict()
        key = fs.normalized(dst.path)
        if not key in cache:
            cache[key] = dict()
        sheet_in_cache = dst.sheetname in cache[key]
        if (not sheet_in_cache):
            cache[key][dst.sheetname] = EndpointMetaDict(
                row_count=_get_row_count_from_snapshot(
                    dst, 
                    num_cols_to_clear=num_cols_to_clear
                )
            )
        existing_dst_row_count = cache[key][dst.sheetname]['row_count']
        if (skip_condition is not None 
            and skip_condition(
                src, 
                dst, 
                src_rows=src_rows, 
                dst_row_count=existing_dst_row_count
            )
        ):
            return SheetCopyResult(
                src_path=src.path, 
                src_sheetname=src.sheetname, 
                dst_path=dst.path, 
                dst_sheetname=dst.sheetname, 
                curr_rows=src_rows, 
                prev_row_count=existing_dst_row_count, 
                skipped=True, 
                skip_reason=LogMsg(f"SkipRowReplacementPredicate returned True")
            )
        rows_to_clear = max(existing_dst_row_count, len(src_rows))
        save_with_retry(
            Function.Deferred(
                _replace_dst_rows,
                dst=dst, 
                src_rows=src_rows,
                rows_to_clear=rows_to_clear,
                cols_to_clear=num_cols_to_clear,
                timeout=retry.timeout
            ),
            retry,
            is_success=None
        )
        
    except Exception as e:
        raise e


def _replace_dst_rows(
    src_rows: Sequence[Sequence[Any]],
    dst: SheetCopyEndpoint,
    rows_to_clear: int,
    cols_to_clear: int,
    timeout: float
) -> None:
    try:
        fs.wait_for_file_unlock(dst.path)
        with xlcom.ExcelSession() as xl:
            wb = xl.open_workbook(
                dst.path, 
                update_links=0, 
                read_only=False, 
                activate=True
            )
            if xl.is_readonly_workbook(wb):
                raise RuntimeError(LogMsg(
                    f"Destination workbook opened read-only"
                    "It may be locked by another user or sync conflict.",
                    path=str(dst.path)
                ))
            ws = wb.Worksheets(dst.sheetname)
            xlcom.worksheet.clear_range(
                ws, 
                origin=dst.origin, 
                num_rows=rows_to_clear, 
                num_cols=cols_to_clear
            )
            xl.wait_for_idle()
            xlcom.worksheet.write_rows(ws, src_rows, dst.origin)
            xl.wait_for_idle()
            xl.save_workbook(wb, timeout=timeout)
            xl.wait_for_idle()
    except Exception:
        raise
    

def _get_row_count_from_snapshot(
    dst: SheetCopyEndpoint, 
    /,
    num_cols_to_clear: int
) -> int:
    with tempfile.TemporaryDirectory() as tmp:
        fs.wait_for_file_unlock(dst.path)
        snapshot_path = fs.make_temp_file(src=dst.path, dst=tmp)
        _row_count = pyxl.get_row_count(
            snapshot_path, 
            sheetname=dst.sheetname, 
            origin=dst.origin,
            num_cols=min(5, num_cols_to_clear)
        )
        return _row_count