"""
*`@file`* `engines/xlcom/payload`
"""

from datetime import datetime as dt_datetime, time as dt_time
from decimal import Decimal
from enum import Enum
import os
from typing import (Sequence, Any)
from pyqi import Array


def to_com_payload(rows: Sequence[Sequence[Any]], /) -> tuple[tuple[Any, ...], ...]:
    """Sanitize a 2D row sequence into nested tuples safe for Excel COM `Range.Value`."""
    return tuple(
        tuple(Array.map(r, _to_com_safe))
        for r in rows
    )

def _to_com_safe(value: Any, /) -> Any:
    if value is None:
        return None
    if isinstance(value, Enum):
        return _to_com_safe(value.value)
    if isinstance(value, Decimal):
        return float(value)
    if isinstance(value, os.PathLike):
        fspath = os.fspath(value)
        return fspath.decode("utf-8", errors="replace") if isinstance(fspath, bytes) else fspath
    if isinstance(value, dt_datetime):
        return value.replace(tzinfo=None) if value.tzinfo is not None else value
    if isinstance(value, dt_time):
        return value.strftime("%I:%M:%S %p")
    return value

def is_empty_cell_value(
    value: Any, 
    /, 
    empty_values: Sequence[Any] = (None, "")
) -> bool:
    """ *`@returns`* `Array.some(empty_values, lambda v: v == value)` """
    return Array.some(empty_values, lambda v: v == value)
