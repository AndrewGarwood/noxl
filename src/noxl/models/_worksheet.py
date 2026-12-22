"""
*`@file`* `models/_worksheet`
"""
from __future__ import annotations
from pathlib import Path
from dataclasses import dataclass, field
from typing import (
    Any, Callable, Mapping,
    TypeVar, Generic,TypeAlias, 
    NotRequired, Self, Iterable, Sequence
)
from typing_extensions import (TypedDict)
from pyqi import (Json, String, fs, Array, resolve_arbitrary, Arbitrary, export)
from lute import LogMsg
from noxl.models._cell import (
    CellAddress, CellAddressLike, HeaderIndex, CellValue
)
from noxl.models.types import (RowKey)

T = TypeVar('T')
KT = TypeVar('KT', bound=str | RowKey)
VT = TypeVar('VT')


class SheetRangeDict(TypedDict):
    sheetname: str
    origin: CellAddressLike
    num_cols: NotRequired[int]

@dataclass(repr=False)
class SheetRange(Json.Serial[SheetRangeDict]):
    """
    `@dataclass(repr=False)`
    - *`@extends`* `Json.Serial[SheetRangeDict]`
    
    - *`@property`* `sheetname` `(str)`
    - *`@property`* `origin` `(CellAddressLike) default = 'A2'`
    - *`@property`* `num_cols` `(int | None) default = None`
    """
    sheetname: str = "Sheet1"
    origin: CellAddressLike = "A2"
    num_cols: int | None = None
    @classmethod
    def from_dict(cls, data: Json.JsonDict[SheetRangeDict], /) -> SheetRange:
        try:
            _origin = data.get("origin", "A2")
            if isinstance(_origin, list):
                _origin = (_origin[0], _origin[1])
            return cls(
                sheetname=data["sheetname"],
                origin=_origin,
                num_cols=data.get("num_cols", None)
            )
        except (KeyError, ValueError): raise
        except Exception as e:
            raise RuntimeError(LogMsg.err(error=e, data=data)) from e

#     @classmethod
#     def range_dict(cls, data: dict[str, SheetRangeDict]) -> SheetRangeDictionary:
#         result: SheetRangeDictionary = {}
#         for key, val in data.items():
#             result[key] = cls.from_dict(val)
#         return result

# SheetRangeDictionary: TypeAlias = dict[str, SheetRange]
# """ e.g. `{ [txnId: string]: SheetRangeSpec }` """


class SheetCopyEndpointDict(SheetRangeDict):
    """ *`@extends`* `SheetRangeDict` """
    path: str
    sheetname: str
    origin: CellAddressLike
    num_cols: NotRequired[int]

# TODO: maybe add sheetname_selector_options and sheetname_selector 
# like in MappedDataSearchOptions 
class SheetCopyEndpoint(Json.Serial[SheetCopyEndpointDict]):
    """
    *`@extends`* `Json.Serial[SheetCopyEndpointDict]`
    ```
    path: Path # defaults to Path()
    sheetname: str # defaults to 'Sheet 1'
    origin: CellAddressLike # defaults to 'A2'
    num_cols: int | None = None # defaults to None
    ```
    """
    path: Path
    sheetname: str
    origin: CellAddressLike
    num_cols: int | None = None

    def __init__(self,
        path: Path | None = None,
        sheetname: str="Sheet 1",
        origin: CellAddressLike = "A2",
        num_cols: int | None = None
    ):
        self.path = path or Path()
        self.sheetname = sheetname
        self.origin = origin
        self.num_cols = num_cols

    @classmethod
    def from_sheet_range(
        cls, 
        path: fs.StrPath, 
        sheet_range: SheetRange, 
    ) -> SheetCopyEndpoint:
        return cls(
            path=fs.to_path(path),
            sheetname=sheet_range.sheetname,
            origin=sheet_range.origin,
            num_cols=sheet_range.num_cols
        )
    @classmethod
    def from_dict(cls, data: SheetCopyEndpointDict | Mapping[str, Any], /):
        try: # could use SheetRangeSpec.from_dict, then cls.from_range_spec...
            return cls(
                path=fs.to_path(data['path']),
                sheetname=data['sheetname'],
                origin=data.get('origin', "A2"),
                num_cols=data.get('num_cols', None)
            )
        except (KeyError, ValueError): raise
        except Exception as e:
            raise RuntimeError(LogMsg.err(e,
                f"Failed to construct {cls.__name__}", 
                received=Json.serialize(data)
            )) from e


class SheetCopyRequestDict(TypedDict):
    src: SheetCopyEndpointDict
    dst: SheetCopyEndpointDict

@dataclass(repr=False)
class SheetCopyRequest(Json.Serial[SheetCopyRequestDict]):
    """
    *`@extends`* `Json.Serial[SheetCopyRequestDict]`
    """
    src: SheetCopyEndpoint
    dst: SheetCopyEndpoint

    @classmethod
    def from_dict(cls, data: SheetCopyRequestDict | dict[str, Any]) -> Self:
        return cls(
            src=SheetCopyEndpoint.from_dict(data['src']),
            dst=SheetCopyEndpoint.from_dict(data['dst'])
        )


@dataclass
class SheetCopyDetails:
    """
    ```
    src_path: Path
    src_sheetname: str
    dst_path: Path
    dst_sheetname: str
    curr_rows: Sequence[Sequence[Any]]
    prev_row_count: int
    skipped: bool = False
    skip_reason: str | LogMsg | None = None
    - property def curr_row_count(self) -> int := len(self.curr_rows)
    - property def num_cols(self) -> int := len(self.curr_rows[0]) if self.curr_rows else 0
    - property def num_rows_cleared(self) -> int := max(self.prev_num_rows, self.curr_num_rows)
    ```
    """
    src_path: Path
    src_sheetname: str
    dst_path: Path
    dst_sheetname: str
    curr_row_count: int
    prev_row_count: int
    skipped: bool = False
    skip_reason: str | LogMsg | None = None

    # @property
    # def curr_row_count(self) -> int:
    #     """ number of rows after write src rows to dst sheet """
    #     return len(self.curr_rows)

    # @property
    # def num_cols(self) -> int:
    #     curr_ncols = len(self.curr_rows[0]) if self.curr_rows else 0
    #     return curr_ncols

    @property
    def num_rows_cleared(self) -> int:
        return max(self.prev_row_count, self.curr_row_count)

    def to_dict(self) -> dict[str, Any]:
        return {
            "src_path": str(self.src_path),
            "src_sheetname": self.src_sheetname,
            "dst_path": str(self.dst_path),
            "dst_sheetname": self.dst_sheetname,
            "curr_row_count": self.curr_row_count,
            "prev_row_count": self.prev_row_count,
            "num_rows_cleared": self.num_rows_cleared,
            "skipped": self.skipped,
            "skip_reason": (
                self.skip_reason if not self.skip_reason 
                else str(self.skip_reason)
            )
        }

@dataclass
class SheetOptions:
    """
    ```
    path: Path
    sheetname: str
    ```
    """
    path: Path # could make this generic for PyxlWorkbookSource or ComWorkbookSource
    sheetname: str

class SheetLookupOptionsDict(TypedDict):
    """ ***deprecated*** """
    path: str
    sheetname: str
    key_map: Mapping[str, Any]
    """ `{ [col: string]: value }` """
    val_cols: list[str]

@dataclass(repr=False)
class SheetLookupOptions(SheetOptions, Json.Serial[SheetLookupOptionsDict]):
    """
    ***deprecated***
    
    *`@extends`* `(SheetOptions, Json.Serial[SheetLookupOptionsDict])`
    - lookup values for single key constructed from key_map.keys()
    ```
    path: Path
    sheetname: str
    key_map: Mapping[str, Any]
    val_cols: list[str]
    ```
    """
    key_map: Mapping[str, Any]
    val_cols: list[str]
    @classmethod
    def from_dict(cls, data: Json.JsonDict[SheetLookupOptionsDict], /):
        try:
            key_map = data["key_map"]
            if not isinstance(key_map, Mapping):
                raise ValueError(LogMsg(
                    f"Invalid value for key 'key_map'",
                    f"expected: Mapping[str, Any]",
                    f"received: {type(key_map)=} = {key_map}"
                ))
            val_cols=data["val_cols"]
            if not isinstance(val_cols, (list, tuple)):
                raise ValueError(LogMsg(
                    f"Invalid value for key 'val_cols'",
                    f"expected: Sequence[str]",
                    f"received: {type(val_cols)=} = {val_cols}"
                ))
            return cls(
                path=fs.to_path(data["path"]),
                sheetname=data["sheetname"],
                key_map=key_map,
                val_cols=list(dict.fromkeys(val_cols))
            )
        except (KeyError, ValueError): raise
        except Exception as e:
            raise RuntimeError(LogMsg.err(
                e,
                received=str(data)
            )) from e

    def key_str(self, sep: str="|"):
        """ *`@returns`* `sep.join(self.key_map.keys())` """
        return sep.join(self.key_map.keys())

    def key_tup(self):
        """ *`@returns`* `stuple(self.key_map.keys())` """
        return tuple(self.key_map.keys())


@dataclass
class SheetLookupResult(Generic[KT, VT]):
    header: HeaderIndex
    key: KT
    values: Mapping[str, CellValue[KT, VT]]


class MappedDataSearchOptionsDict(TypedDict):
    path: str
    sheetname: NotRequired[str]
    key_cols: list[str]
    val_cols: NotRequired[list[str]]
    case_sensitive: NotRequired[bool]
    col_offset: NotRequired[int]
    sheetname_selector_options: NotRequired[String.StringConditionOptionsDict]
    column_selector_options: NotRequired[String.StringConditionOptionsDict]

@dataclass(repr=False)
class MappedDataSearchOptions(SheetOptions, Json.Serial[MappedDataSearchOptionsDict]):
    """
    *`@extends`* `SheetOptions, Json.Serial[MappedDataSearchOptionsDict]`
    ```
    path: Path
    sheetname: str
    key_cols: list[str]
    val_cols: list[str]
    case_sensitive: bool=False
    col_offset: int = 0
    sheetname_selector: Callable[[str], bool] | None = None
    column_selector: Callable[[str], bool] | None = None
    - property def columns(self) -> list[str]
    ```
    """
    path: Path
    sheetname: str
    key_cols: list[str]
    val_cols: list[str]
    case_sensitive: bool=False
    col_offset: int = 0
    sheetname_selector_options: String.StringConditionOptions | None = None
    """the compiled function is not assigned to `self._sheetname_selector`"""
    column_selector_options: String.StringConditionOptions | None = None
    """the compiled function is not assigned to `self._column_selector`"""
    _sheetname_selector: Callable[[str], bool] | None = None
    """
    when defined, takes precedence over `sheetname_selector_options`
    """
    _column_selector: Callable[[str], bool] | None = None
    """
    when defined, takes precedence over `column_selector_options`
    """

    
    @property
    def sheetname_selector(self) -> Callable[[str], bool]:
        """
        *`@returns`* `self._sheetname_selector` if it is defined, 
        `else` will try to return `String.compile_condition_options(self.sheetname_selector_options)`
        - the compiled function is not assigned to `self._sheetname_selector`
        """
        if (self._sheetname_selector):
            return self._sheetname_selector
        if (not self.sheetname_selector_options):
            raise RuntimeError(LogMsg(
                f"self.sheetname_selector_options is undefined", 
                "and self._sheentame_selector is undefined"
            ))
        return String.compile_condition_options(self.sheetname_selector_options)
    @sheetname_selector.setter
    def sheetname_selector(self, fn: Callable[[str], bool] | None, /):
        self._sheetname_selector = fn
    
    @property
    def has_sheetname_selector(self) -> bool:
        """ whether invoking `self.sheetname_selector` will raise an error """
        return (
            self._sheetname_selector is not None 
            or self.sheetname_selector_options is not None
        )

    @property
    def column_selector(self) -> Callable[[str], bool]:
        if (self._column_selector is not None):
            return self._column_selector
        if (not self.column_selector_options):
            raise RuntimeError(LogMsg(f"self.column_selector_options is undefined"))
        return String.compile_condition_options(self.column_selector_options)
    @column_selector.setter
    def column_selector(self, fn: Callable[[str], bool] | None, /):
        self._column_selector = fn
    
    @property
    def has_column_selector(self) -> bool:
        """ whether invoking `self.column_selector` will raise an error """
        return (
            self._column_selector is not None
            or self.column_selector_options is not None
        )

    
    def __init__(
        self, 
        path: fs.StrPath, 
        sheetname: str, 
        key_cols: Arbitrary[str], 
        val_cols: Arbitrary[str] | None = None,
        *,
        case_sensitive: bool=False,
        col_offset: int = 0,
        sheetname_selector_options: String.StringConditionOptions | None = None,
        column_selector_options: String.StringConditionOptions | None = None,
        sheetname_selector: Callable[[str], bool] | None = None,
        column_selector: Callable[[str], bool] | None = None
    ):
        self.path = fs.to_path(path)
        self.sheetname = sheetname
        self.key_cols = list(resolve_arbitrary(key_cols))
        self.val_cols = list(resolve_arbitrary(val_cols)) if val_cols else []
        self.case_sensitive = case_sensitive
        self.col_offset = col_offset
        self.sheetname_selector_options = sheetname_selector_options
        self.column_selector_options = column_selector_options
        self._sheetname_selector = sheetname_selector
        self._column_selector = column_selector

    @classmethod
    def from_dict(cls, data: Json.JsonDict[MappedDataSearchOptionsDict], /):
        try:
            _sheetname_options = (
                data.get('sheetname_selector_options')
                if 'sheetname_selector_options' in data
                else data.get('sheetname_selector')
            )
            _column_options = (
                data.get('column_selector_options')
                if 'column_selector_options' in data
                else data.get('column_selector')
            )
            return cls(
                path=fs.to_path(data['path']),
                sheetname=data.get('sheetname', ''), # 'Sheet1'
                key_cols=data['key_cols'],
                val_cols=data.get('val_cols', []),
                case_sensitive=data.get('case_sensitive', False),
                col_offset=data.get('col_offset', 0),
                sheetname_selector_options = (
                    String.StringConditionOptions.from_dict(_sheetname_options) 
                    if _sheetname_options is not None 
                    else None
                ),
                column_selector_options = (
                    String.StringConditionOptions.from_dict(_column_options) 
                    if _column_options is not None
                    else None
                ),
            )
        except (KeyError, ValueError): raise
        except Exception as e:
            raise RuntimeError(LogMsg.err(
                e, 
                f"Failed to construct MappedDataSearchOptions from object",
                received=str(data)
            )) from e
        
    @property
    def columns(self):
        """ *`@returns`* `[*self.key_cols, *self.val_cols]` """
        return [*self.key_cols, *self.val_cols]

    def get_column_selection(self, candidates: Iterable[str], /) -> list[str]:
        """ 
        - does not modify `self.val_cols` 
        - *`@raises`* `RuntimeError` if selector is undefined
        """
        if (not self.column_selector_options):
            raise RuntimeError(LogMsg(f"self.column_selector_options is undefined"))
        return Array.filter(candidates, self.column_selector)

    def get_sheetname_selection(self, candidates: Iterable[str]) -> list[str]:
        """ 
        - does not modify `self.sheetname` 
        - *`@raises`* `RuntimeError` if selector is undefined
        """
        if (not self.sheetname_selector_options):
            raise RuntimeError(LogMsg(f"self.sheetname_selector_options is undefined"))
        return Array.filter(candidates, self.sheetname_selector)

@dataclass
class MappedData(): # i.e. MappedDataSearchResult
    """
    ```
    rows: list[list[Any]]
    columns: list[str] # = [*MappedDataSearchOptions.columns, '__row_index__']
    header: HeaderIndex # Header detected in MappedDataSearchOptions path[sheetname]
    ```
    """
    rows: list[list[Any]]
    columns: list[str] # TODO: rename (HeaderIndex.columns dict[str, int]) to something else
    header: HeaderIndex # from the sheet
    """ 
    use `header.columns[self.columns[i]]` and `rows[i][indexOf('__row_index__')]` 
    to reconstruct `CellAddress` in original sheet
    - where `columns[i] != '__row_index__'` and `columns[i]` in `MappedDataSearchOptions.columns`
    """



__all__ = export(
    SheetRange, SheetRangeDict, 
    SheetCopyEndpointDict, SheetCopyEndpoint, SheetCopyRequest, SheetCopyRequestDict, SheetCopyDetails, 
    SheetOptions,
    SheetLookupOptionsDict, SheetLookupOptions,
    MappedDataSearchOptionsDict, MappedDataSearchOptions, MappedData
)