"""
*`@file`* `services/write/inplace`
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
from noxl.models import (SheetCopyEndpoint, SheetCopyRequest, SheetCopyDetails, Row)
from pyqi import (RetryOptions, Array, fs, require, Function, Result)
from lute import (LogMsg, get_logger, annotate)

from .types import EndpointMetaDict, SkipRowReplacementPredicate, EndpointCache
from .retry_save import save_with_retry

_WRITE_TIMEOUT_SECONDS = 300

@overload
def replace_rows(
    options: SheetCopyRequest, 
    /,
    *,
    retry: RetryOptions | None = None,
    values_only: bool | None=True,
    cache: EndpointCache,
    skip_condition: SkipRowReplacementPredicate | None = None,
    src_key: str | None = None
) -> Result[SheetCopyDetails]: ...

@overload
def replace_rows(
    *,
    src: SheetCopyEndpoint
        | Sequence[Row] 
        | Callable[..., Sequence[Row]] 
        | None = None,
    dst: SheetCopyEndpoint,
    retry: RetryOptions | None = None,
    values_only: bool | None=True,
    cache: EndpointCache,
    skip_condition: SkipRowReplacementPredicate | None = None,
    src_key: str | None = None
) -> Result[SheetCopyDetails]: ...

def replace_rows(
    options: SheetCopyRequest | None = None,
    /,
    *,
    src: SheetCopyEndpoint 
        | Sequence[Row] 
        | Callable[..., Sequence[Row]] 
        | None = None,
    dst: SheetCopyEndpoint | None = None,
    retry: RetryOptions | None = None,
    values_only: bool | None=True,
    cache: EndpointCache,
    skip_condition: SkipRowReplacementPredicate | None = None,
    src_key: str | None = None
) -> Result[SheetCopyDetails]:
    """
    - *`@note`* positional arg `options` is mutually exclusive with kwargs `src` and `dst`
    - *`@param`* `cache` `EndpointCache := dict[str, dict[str, EndpointMetaDict]]`
        - `EndpointMetaDict := { row_count: int, ... }`
    - *`@param`* `skip_condition` `SkipRowReplacementPredicate :=`
        `(src: SheetCopyEndpoint | None, dst: SheetCopyEndpoint, src_rows: Sequence[Row], dst_row_count: int | None) -> bool`
    - *`@returns`* `Result[SheetCopyDetails]`
        - `result.data := SheetCopyDetails | None`
        - `result.kwargs['curr_rows'] := list[Row]` from `src`
    """
    if Array.every((options, src, dst)):
        raise ValueError(LogMsg(
            f"Invalid arguments:",
            "providing values for each of `options`, `src`, and `dst` is not supported",
            "positional arg `options` is mutually exclusive with kwargs `src` and `dst`"
        ))
    _src = options.src if options else src
    src_rows: list[Row] = []
    dst = options.dst if options else dst
    if (not _src or not dst):
        raise ValueError(LogMsg(
            f"Invalid arguments",
            "Unable to resolve (src: SheetCopyEndpoint) and (dst: SheetCopyEndpoint)"
        ))
    retry = retry or RetryOptions(timeout=120, max_attempts=3)

    try:
        if (isinstance(_src, Sequence)):
            src_rows = list(_src)
            _src = SheetCopyEndpoint(
                sheetname=src_key or "<row_sequence>",
                path=Path(src_key or "<row_sequence>"),
                origin="A2"
            )
        elif isinstance(_src, SheetCopyEndpoint):
            src_rows = pyxl.read_rows(
                _src.path, 
                sheetname=_src.sheetname, 
                origin=_src.origin, 
                max_cols=_src.num_cols, 
                values_only=(values_only if values_only is not None else True)
            ) 
        elif callable(_src):
            src_rows = list(_src())
            _src = SheetCopyEndpoint(
                sheetname=src_key or "<callable>",
                path=Path(src_key or "<callable>"),
                origin="A2"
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
                _src, #  if isinstance(_src, SheetCopyEndpoint) else SheetCopyEndpoint(sheetname="src-sheetname", path=Path("src-path"))
                dst, 
                src_rows=src_rows, 
                dst_row_count=existing_dst_row_count
            )
        ):
            details = SheetCopyDetails(
                src_path=_src.path, 
                src_sheetname=_src.sheetname, 
                dst_path=dst.path, 
                dst_sheetname=dst.sheetname, 
                curr_row_count=len(src_rows), 
                prev_row_count=existing_dst_row_count, 
                skipped=True, 
                skip_reason=f"SkipRowReplacementPredicate returned True"
            )
            return Result.ok(
                replace_rows, 
                data=details,
                message=LogMsg(f"row replacement operation skipped"),
                curr_rows=src_rows
            )
        rows_to_clear = max(existing_dst_row_count, len(src_rows))
        write_successful, last_result, last_error = save_with_retry(
            Function.Deferred(
                _replace_dst_rows,
                dst=dst, 
                src_rows=src_rows,
                rows_to_clear=rows_to_clear,
                cols_to_clear=num_cols_to_clear,
                timeout=_WRITE_TIMEOUT_SECONDS
            ),
            retry,
            is_success=lambda x: isinstance(x, bool) and x == True
        )
        return (
            Result.ok(
                replace_rows,
                data=SheetCopyDetails(
                    src_path=_src.path, 
                    src_sheetname=_src.sheetname, 
                    dst_path=dst.path, 
                    dst_sheetname=dst.sheetname, 
                    curr_row_count=len(src_rows), 
                    prev_row_count=existing_dst_row_count, 
                    skipped=False, 
                ),
                message=LogMsg(
                    f"Successfully replaced {existing_dst_row_count} row(s) in"
                    f"dst '{dst.path.name}' with {len(src_rows)} row(s) from src"
                ),
                curr_rows=src_rows
            )
            if write_successful 
            else Result.fail(
                replace_rows,
                data=None,
                message=LogMsg(
                    f"Failed to write src row data to destination",
                    "write_successful=save_with_retry().0 is False",
                    retry=str(retry)
                ),
                error=last_error,
                last_result=str(last_result)
            )
        )
    except Exception as e:
        return Result.fail(
            replace_rows, 
            message=LogMsg(
                f"Encountered unexpected error during row replacement"
                ),
            error=e,
            src=annotate(src),
            dst=annotate(dst)
        )


def _replace_dst_rows(
    src_rows: Sequence[Sequence[Any]],
    dst: SheetCopyEndpoint,
    rows_to_clear: int,
    cols_to_clear: int,
    timeout: float = _WRITE_TIMEOUT_SECONDS
) -> bool:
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
        return True
    except Exception:
        return False
    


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


__all__ = ["replace_rows"]