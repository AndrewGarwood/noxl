"""
*`@file`* `services/write/types`
"""

from typing import TypedDict, Sequence, Any, Protocol, TypeAlias
from noxl.models import (SheetCopyEndpoint, Row)

class EndpointMetaDict(TypedDict):
    row_count: int
# dict[str, dict[str, EndpointMetaDict]]
EndpointCache: TypeAlias = dict[str, dict[str, EndpointMetaDict]]
"""
```
{ 
    [normalizedPath: string]: { 
        [sheetname: string]: EndpointMetaDict 
        # for now EndpointMetaDict just stores `row_count: int` for dst endpoint 
        # b/c used to determine number of rows to clear in dst.path[dst.sheetname] 
        # before writing rows from src
        # @consideration: have EndpointMetaDict store actual Sequence[Row] for both src and dst
        # - and let caller manage entries when src is not SheetCopyEndpoint 
    } 
}
```


"""
class SkipRowReplacementPredicate(Protocol):
    """
    *`@protocol`*
    ```
    def __call__(
        self,
        src: SheetCopyEndpoint | None,
        dst: SheetCopyEndpoint,
        src_rows: Sequence[Row],
        dst_row_count: int | None, # i.e. existing_dst_row_count
    ) -> bool
    ```
    """
    def __call__(
        self,
        src: SheetCopyEndpoint | None,
        dst: SheetCopyEndpoint,
        src_rows: Sequence[Row],
        dst_row_count: int | None,
    ) -> bool: ...

