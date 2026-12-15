"""
*`@file`* `models/types`
"""
from typing import (Any, Sequence, TypeAlias)

Row: TypeAlias = Sequence[Any]
RowKey: TypeAlias = tuple[str, ...]

__all__ = ["Row", "RowKey"]