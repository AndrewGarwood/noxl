"""
*`@file`* `services/writing/inplace`
"""
from __future__ import annotations as _annotations
from pathlib import Path
from typing import (Any, Callable, overload)
from openpyxl.worksheet.worksheet import Worksheet as PyxlWorksheet
from openpyxl.workbook import Workbook as PyxlWorkbook
from noxl.engines import pyxl
from noxl.models import (SheetCopyEndpoint, SheetCopyRequest)
from pyqi import (RetryOptions, Array, fs)
from lute import (LogMsg, get_logger, annotate)

from .types import EndpointMetaDict, CacheKey

@overload
def write(
    options: SheetCopyRequest, 
    /,
    *,
    retry: RetryOptions | None = None,
    values_only: bool=True,
) -> Any: ...

@overload
def write(
    *,
    src: SheetCopyEndpoint,
    dst: SheetCopyEndpoint,
    retry: RetryOptions | None = None,
    values_only: bool=True,

) -> Any: ...


def write(
    options: SheetCopyRequest | None = None,
    /,
    *,
    src: SheetCopyEndpoint | None = None,
    dst: SheetCopyEndpoint | None = None,
    retry: RetryOptions | None = None,
    values_only: bool=True,
    cache: dict[tuple[Path, str], EndpointMetaDict] | None = None,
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
        
    except Exception as e:
        raise e