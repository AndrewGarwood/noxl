"""
*`@file`* `engines/pyxl/read_data`
"""
from __future__ import annotations as _annotations
from contextlib import closing
from typing import Any, Callable, Iterable, Literal, OrderedDict
from noxl.models import (MappedData, MappedDataSearchOptions, normalize_cell_value, HeaderIndex)
from noxl.models._cell import is_empty_cell_value
from pyqi import (Array, Function, export)
from lute import (LogMsg, annotate)
from .session import _workbook_context
from .utils import find_header
from .constants import ROW_INDEX_COLUMN


def default_stop_reading_on(row: Iterable[Any], header: HeaderIndex, /) -> bool:
    """
    - *`@param`* `row` where `row[i]` is a python literal, not `Cell`
    - *`@returns`* `Array.every(row, is_empty_cell_value)`
    """
    return Array.every(row, is_empty_cell_value)

def read_mapped_data(
    options: MappedDataSearchOptions,
    /,
    data_only: bool = True, 
    scan_rows: int = 10,
    scan_cols: int = 50,
    key_normalizer: Callable[[Any], str] = lambda x: str(x).strip(),
    skip_incomplete_keys: bool = True,
    stop_reading_on: Callable[[Iterable[Any], HeaderIndex], bool] | None = default_stop_reading_on,
    on_duplicate_key: (
        Literal['raise', 'skip', 'overwrite'] 
        | Callable[[tuple[str,...]], tuple[str,...]]
        ) = 'raise'
) -> MappedData:
    """
    - *`@param`* `stop_reading_on (Callable[[Iterable[Any]], bool] | None)`
        - `if None` read data up to `worksheet.max_row`
        - `if stop_reading_on(row, header) returns True` then does not append `row` to output and breaks loop
    - *`@param`* `on_duplicate_key (Literal['raise', 'skip', 'overwrite'] | (tuple[str, ...]) -> tuple[str, ...])`
        - `(tuple[str, ...]) -> tuple[str, ...])` → `function` that returns a new/different `key` value
            - `raise ValueError` if return value is equal to the duplicate key (i.e. unchanged)
        - `'skip'` → keep existing entry for `key` and continue to next row (i.e. keep first seen)
        - `'overwrite'` → last value/row for `key` is kept
        - `'raise'` → raise `RuntimeError` // TODO: should make a `DuplicateKeyError`
    - *`@returns`* `MappedData` `{ rows: list[list[Any]]; columns: list[str]; header: HeaderIndex }`
        - where `rows[i]` = `{ *RowKey, *(values from val_cols), original_row_index }`
        - `→ len(rows[i])` = `len(options.key_cols) + len(options.val_cols + selector cols) + 1`
    """
    
    resolved_sheetname: str | None = None
    try:
        with _workbook_context(options.path, read_only=True, data_only=data_only) as wb:
            _sheetnames = wb.sheetnames
            if options.sheetname:
                resolved_sheetname = options.sheetname
            elif options.has_sheetname_selector:
                resolved_sheetname = Array.find(_sheetnames, options.sheetname_selector, strict=True)
            elif len(wb.sheetnames) == 1:
                resolved_sheetname = _sheetnames[0]
            if not resolved_sheetname:
                raise RuntimeError(LogMsg(
                    f"Unable to resolve sheetname for workbook",
                    candidates=_sheetnames,
                    sheetname=options.sheetname,
                    sheetname_selector_options=annotate(options.sheetname_selector_options)
                ))
            ws = wb[resolved_sheetname]
            norm_header = Function.Partial(
                normalize_cell_value,
                case_sensitive=options.case_sensitive,
            )
            header = find_header(
                ws,
                required_headers=options.columns,
                scan_rows=scan_rows,
                scan_cols=scan_cols,
                normalize_header_value=norm_header,
                col_offset=options.col_offset
            )
            header_lookup = {
                norm_header(h): col_idx
                for h, col_idx in header.columns.items()
            }
            key_indices = OrderedDict({
                key: header_lookup[norm_header(key)]
                for key in options.key_cols
            })
            _val_cols = [*options.val_cols]
            if options.has_column_selector is not None:
                _val_cols.extend(Array.filter(header.headers, options.column_selector))
            val_indices = OrderedDict({
                key: header_lookup[norm_header(key)]
                for key in _val_cols
            })
            columns = [
                *options.key_cols,
                *_val_cols,
                ROW_INDEX_COLUMN
            ]
            rowdict: OrderedDict[tuple[str,...], list[Any]] = OrderedDict()
            keys_seen: dict[tuple[str,...], int] = dict()
            data_start_row = header.row + 1
            with closing(ws.iter_rows(
                min_row=data_start_row,
                max_row=ws.max_row,
                values_only=True,
            )) as data_rows:
                for row_idx, r in enumerate(data_rows, start=data_start_row):
                    row_len = len(r)
                    key = tuple(
                        key_normalizer(r[col_idx - 1] if col_idx - 1 < row_len else None)
                        for col_idx in key_indices.values()
                    )
                    if _key_invalid(key, skip_incomplete_keys):
                        continue
                    values = tuple(
                        r[col_idx - 1] if col_idx - 1 < row_len else None
                        for col_idx in val_indices.values()
                    )
                    _row: list[Any] = [*key, *values, row_idx]
                    if (stop_reading_on is not None 
                        and stop_reading_on(_row, header)
                    ):
                        break
                    if key in keys_seen:
                        if on_duplicate_key == 'raise':
                            raise RuntimeError(LogMsg( # DuplicateKeyError
                                f"Encountered duplicate key={key} @ {row_idx=}",
                                previous_row_index=keys_seen[key],
                                previous_row=rowdict[key],
                                current_row=_row
                            ))
                        elif on_duplicate_key == 'skip':
                            continue
                        elif callable(on_duplicate_key):
                            new_key = on_duplicate_key(key)
                            if new_key == key:
                                raise ValueError(LogMsg(
                                    f"Callable on_duplicate_key(key) did not return a different key",
                                    on_duplicate_key=annotate(on_duplicate_key),
                                    key=key
                                ))
                            rowdict[new_key] = _row
                            keys_seen[new_key] = row_idx
                            continue
                        # else on_duplicate_key == 'overwrite'
                    keys_seen[key] = row_idx
                    rowdict[key] = _row
            return MappedData(list(rowdict.values()), columns, header)
    except Exception as e:
        raise RuntimeError(LogMsg.err(
            e, 
            f"Failed to read data from worksheet",
            options=str(options),
            resolved_sheetname=resolved_sheetname,
        )) from e

def _key_invalid(
    key: tuple[str, ...],
    /,
    blank_is_invalid: bool=True
):
    return (
        not all(key) 
        or (
            blank_is_invalid 
            and any(part == "None" for part in key) # part == "" or 
        )
    )

__all__ = export(read_mapped_data, default_stop_reading_on)