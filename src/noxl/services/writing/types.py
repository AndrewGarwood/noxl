"""
*`@file`* `services/writing/types`
"""

from pathlib import Path
from typing import TypeAlias, TypedDict, Sequence, Any, Protocol, ParamSpec
# from pyqi import export
from noxl.models import (SheetCopyEndpoint, SheetCopyRequest, )

class EndpointMetaDict(TypedDict):
    row_count: int

class SkipRowReplacementPredicate(Protocol):
    """
    *`@protocol`*
    ```
    def __call__(
        self,
        src: SheetCopyEndpoint,
        dst: SheetCopyEndpoint,
        src_rows: Sequence[Sequence[Any]],
        dst_row_count: int, # existing_dst_row_count
    ) -> bool
    ```
    """
    def __call__(
        self,
        src: SheetCopyEndpoint,
        dst: SheetCopyEndpoint,
        src_rows: Sequence[Sequence[Any]],
        dst_row_count: int,
    ) -> bool: ...

