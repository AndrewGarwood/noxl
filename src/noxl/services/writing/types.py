"""
*`@file`* `services/writing/types`
"""

from pathlib import Path
from typing import TypeAlias, TypedDict, Sequence, Any
# from pyqi import export


class EndpointMetaDict(TypedDict):
    row_count: int
CacheKey: TypeAlias = tuple[Path, str]
"""
```
tuple[
    Path, # absolute path to workbook
    str # sheetname
]
```
"""

# __all__ = export(
#     EndpointMetaDict,
#     "CacheKey"
# )