# Models, Types, Constants, and Utilities

This guide covers the engine-agnostic layer of `noxl`:

- [`noxl.types`](../src/noxl/types.py) — Excel enums, aggregation metadata, sort options, exceptions, and COM error checks
- [`noxl.models`](../src/noxl/models/__init__.py) — cell addresses, cell values, header indices, sheet ranges, copy requests, and mapped-data search specs
- [`noxl.constants`](../src/noxl/constants/__init__.py) — Excel epoch/executable defaults, number/header formats, and VBA integer constants
- [`noxl.utils`](../src/noxl/utils/__init__.py) — collision-safe sheet name resolution

All symbols documented here are re-exported at the top-level `noxl` package (`from noxl import ...`) as well as from their respective submodules.

---

## `noxl.types`

Source: [`src/noxl/types.py`](../src/noxl/types.py) (also wildcard-imports everything from `noxl.models`).

### Enums and sort options

| Symbol | Base | Members / Fields |
| --- | --- | --- |
| `CalculationState` | `pyqi.BaseIntEnum` | `DONE = 0`, `CALCULATING = 1`, `PENDING = 2` |
| `LayoutForm` | `pyqi.BaseIntEnum` | `TABULAR = 0`, `OUTLINE = 1` |
| `ExcelSortOrder` | `pyqi.BaseIntEnum` | `ASC = 1` (`xlAscending`), `DSC = 2` (`xlDescending`) |
| `ExcelSortOptions` | `pyqi.SortOptions[ExcelSortOrder]` | Dataclass fields: `on: str` (dimension field), `by: str` (aggregated data field name), `order: ExcelSortOrder`; inherits `from_dict()` and `to_dict()` |

### `FunctionMeta` and `ExcelAggregation`

`FunctionMeta(display_name: str, subtotals_payload_index: int = 0)` is a frozen dataclass attached as `.meta` on each `ExcelAggregation` (`pyqi.MetaEnum`) member.

| Member | `.code` (VBA) | `.meta.display_name` | `.subtotals_index` |
| --- | ---: | --- | ---: |
| `SUM` | `-4157` | `"Sum"` | `1` |
| `COUNT` | `-4112` | `"Count"` | `2` |
| `AVERAGE` | `-4106` | `"Average"` | `3` |
| `MAX` | `-4136` | `"Max"` | `4` |
| `MIN` | `-4139` | `"Min"` | `5` |
| `PRODUCT` | `-4149` | `"Product"` | `6` |
| `COUNT_NUMS` | `-4113` | `"Count Numbers"` | `7` |
| `STDEV` | `-4155` | `"StdDev"` | `8` |
| `STDEVP` | `-4156` | `"StdDevP"` | `9` |
| `VAR` | `-4164` | `"Var"` | `10` |
| `VARP` | `-4165` | `"VarP"` | `11` |

Methods and properties on `ExcelAggregation`:

- `agg.code -> int` — underlying VBA constant.
- `agg.subtotals_index -> int` — 1-based slot in Excel's 12-element `PivotField.Subtotals` boolean array (slot `0` is Excel's `Automatic` flag).
- `agg.field_text(field: str, /) -> str` — returns `f"{agg.meta.display_name} of {field}"` (e.g., `"Sum of Revenue"`).
- `ExcelAggregation.from_code(code: int, /) -> ExcelAggregation` — lookup by VBA integer constant.
- `ExcelAggregation.to_subtotals_payload(*fn: ExcelAggregation) -> list[bool]` — returns a 12-element `list[bool]` with `True` at each given aggregation's `subtotals_index`.

```python
from noxl import ExcelAggregation, ExcelSortOptions, ExcelSortOrder

agg = ExcelAggregation.SUM
assert agg.field_text("Amount") == "Sum of Amount"
payload = ExcelAggregation.to_subtotals_payload(ExcelAggregation.SUM, ExcelAggregation.COUNT)
# [False, True, True, False, False, False, False, False, False, False, False, False]

sort = ExcelSortOptions(on="Region", by="Sum of Amount", order=ExcelSortOrder.DSC)
```

### Exceptions and Excel COM error values

- `ExcelSaveTimeoutError(TimeoutError)` — raised by [`ExcelSession.save_workbook`](xlcom.md#saving-and-watchdog-behavior) when `wb.Save()` exceeds its timeout.
- `ExcelAutomationError(RuntimeError)` — base runtime error type for Excel automation failures.
- `EXCEL_CVERR_VALUES: set[int]` — the 7 signed 32-bit COM `CVErr` integer codes:
  - `-2146826281` (`#DIV/0!`), `-2146826246` (`#N/A`), `-2146826259` (`#NAME?`), `-2146826288` (`#NULL!`), `-2146826252` (`#NUM!`), `-2146826265` (`#REF!`), `-2146826273` (`#VALUE!`).
- `is_excel_error_value(value: Any, /) -> bool` — returns `True` for non-`bool` integers in `EXCEL_CVERR_VALUES` or in the open range `(-2146827000, -2146826000)`.

---

## `noxl.models`

Source: [`src/noxl/models/__init__.py`](../src/noxl/models/__init__.py).

In addition to wildcard-exporting all classes and helpers below, `noxl.models` exposes submodule aliases:

- `CellModel` (`noxl.models._cell`)
- `WorksheetModel` (`noxl.models._worksheet`)
- `WorkbookModel` (`noxl.models._workbook`)

### Core aliases (`models/types.py`, `models/_workbook.py`)

- `RowKey: TypeAlias = tuple[str, ...]` — composite normalized row key.
- `WorkbookSource: TypeAlias = T | StrPath` — generic alias (`T | str | Path`) specialized as `PyxlWorkbookSource` and `ComWorkbookSource`.

### Cell addresses (`models/_cell/address.py`)

- `EXCEL_RC_PAT`: compiled regex `^R(?P<row>\d+)C(?P<col>\d+)$` (`re.IGNORECASE`).
- `CellAddressDict`: `TypedDict` with `row: str | int`, `col: str | int`.
- `CellAddressLike`: `CellAddress | CellAddressDict | str | Sequence[str | int]`.
- `RowIndex: TypeAlias = str | int`, `ColumnIndex: TypeAlias = str | int`.
- `is_valid_row_index(value: Any, /) -> TypeGuard[RowIndex]`
- `is_valid_col_index(value: Any, /) -> TypeGuard[ColumnIndex]`

#### `CellAddress(Json.Serial[CellAddressDict])`

1-based `(row, col)` coordinate dataclass. `__post_init__` enforces positive integers via `pyqi.require.positive_integer` (raises `ValueError` for `<= 0`, non-ints, or `bool`).

| Method / Property | Signature | Behavior |
| --- | --- | --- |
| `from_str` | `(addr: str, /) -> CellAddress` | Parses `"R<row>C<col>"` (case-insensitive) or A1-style `"<col><row>"` including multi-letter columns (e.g., `"B2"`, `"AA10"`, `"XFD1048576"`). Raises `ValueError` if invalid. |
| `from_dict` | `(addr: JsonDict[CellAddressDict], /) -> CellAddress` | Accepts `{"row": int \| digit-str, "col": int \| digit-str \| letters}` (letters may be multi-letter, e.g., `"AA"`). |
| `from_seq` | `(addr: Sequence[str \| int], /) -> CellAddress` | Interprets first two elements (see table below). |
| `from_any` | `(addr: CellAddressLike, /) -> CellAddress` | Dispatches `CellAddress`, `str`, `dict`, or length-2 `tuple`/`list`. Raises `ValueError` otherwise. |
| `excel_address` | `@property -> str` | Returns `"{column_letter}{row}"` (supports multi-letter columns via `openpyxl.utils.get_column_letter`). |
| `to_dict` | `() -> CellAddressDict` | Returns `{"row": self.row, "col": self.col}`. |
| `offset` | `(rows: int = 0, cols: int = 0) -> CellAddress` | Returns shifted `CellAddress`; raises `ValueError` if resulting row or col `< 1`. |

Sequence interpretation rules in `CellAddress.from_seq`:

| Input shape | Interpretation | Example | Result |
| --- | --- | --- | --- |
| `(int, int)` | `(row, col)` | `(2, 3)` | `row=2, col=3` (`C2`) |
| `(int, digit_str)` | `(row, col)` | `(2, "3")` | `row=2, col=3` (`C2`) |
| `(int, letter_str)` | `(row, col)` | `(2, "AA")` | `row=2, col=27` (`AA2`) |
| `(letter_str, int)` | `(col, row)` | `("AA", 2)` | `row=2, col=27` (`AA2`) |
| `(letter_str, digit_str)` | `(col, row)` | `("AA", "2")` | `row=2, col=27` (`AA2`) |
| `(digit_str, digit_str)` | `(row, col)` | `("2", "3")` | `row=2, col=3` (`C2`) |

```python
from noxl import CellAddress

origin = CellAddress.from_any("B2")
assert (origin.row, origin.col) == (2, 2)
assert origin.offset(rows=1, cols=25).excel_address == "AA3"

aa1 = CellAddress.from_any("AA1")
assert (aa1.row, aa1.col) == (1, 27)
```

`is_valid_row_index` and `is_valid_col_index` enforce positive 1-based integers (rejecting `bool`, `0`, and negatives), digit strings `>= 1`, and (for columns) alphabetic strings.

### Cell values and normalization (`models/_cell/value.py`)

- `DEFAULT_NULL_VALUES = (None, "", "null", "none")`
- `normalize_cell_value(value: Any, /, case_sensitive: bool = False, null_to_empty: bool = True, null_values: Iterable[Any] = DEFAULT_NULL_VALUES) -> str`:
  - Returns `""` if `value is None`.
  - Strips `str(value)`. If `null_to_empty=True` and `str(value).strip().casefold()` is in `null_values`, returns `""`.
  - Returns casefolded string when `case_sensitive=False`, otherwise the stripped string.
- `is_empty_cell_value(value: Any, /, empty_values: Iterable[Any] = DEFAULT_NULL_VALUES) -> bool`:
  - Returns `normalize_cell_value(value) in empty_values`. Note this treats `"null"` and `"none"` (any case, with surrounding whitespace) as empty by default. (Contrast with [`xlcom.is_empty_cell_value`](xlcom.md#payload-sanitization-and-empty-checks-xlcompayloadpy), which checks `value in [None, ""]` directly.)

#### `CellValue(Json.Serial[CellValueDict], Generic[KT, VT])`

```python
CellValue(key: Optional[KT], value: Optional[VT] = None, addr: Optional[CellAddressLike] = None)
```

- Stores `self.key = key or ""`, `self.value = value`, and `self.addr = CellAddress.from_any(addr) if addr else None`.
- `CellValue.from_dict(data: JsonDict[CellValueDict], /) -> CellValue` deserializes `addr` via `CellAddress.from_dict` and converts a `list` `key` back to a `tuple`. Wraps exceptions in `RuntimeError`.
- `to_dict() -> dict`: serializes `key`, `value`, and `addr`.


### Header indices and mapped cell data (`models/_cell/cell_data.py`)

#### `HeaderIndex`

```python
@dataclass
class HeaderIndex:
    row: int
    sheetname: str
    columns: OrderedDict[str, int] = field(default_factory=OrderedDict)
```

1-based header row index, worksheet name, and `OrderedDict` mapping raw stripped header text to 1-based column index.

- `headers -> tuple[str, ...]` — `tuple(self.columns.keys())`.
- `header_cells -> tuple[CellValue[str, str], ...]` — `CellValue(key=h, value=h, addr=CellAddress(row=self.row, col=self.columns[h]))` for each header.
- `origin -> CellAddress` — address of the first header column; raises `RuntimeError` if `self.columns` is empty.
- `get_offset_origin(row_offset: int = 1, col_offset: int = 0) -> CellAddress` — returns `self.origin.offset(rows=row_offset, cols=col_offset)` (default: first data cell directly beneath the leftmost header).

#### `MappedCellData(Json.Serial[MappedCellDataDict], Generic[KT, VT])`

Dataclass with fields `sheetname: str`, `header: HeaderIndex`, `data: Mapping[RowKey, CellValue[KT, VT]]`. Corresponding `TypedDict`s: `HeaderIndexDict` (`row`, `columns`) and `MappedCellDataDict` (`sheetname`, `header`, `data`).

### Worksheet specs and search models (`models/_worksheet.py`)

| Class | Fields & Defaults | Key Methods / Properties |
| --- | --- | --- |
| `SheetRange` | `sheetname: str = "Sheet1"`, `origin: CellAddressLike = "A2"`, `num_cols: int \| None = None` | `from_dict(data, /)` (converts list `origin` to 2-tuple), `range_dict(data) -> SheetRangeDictionary` |
| `SheetRangeDictionary` | `TypeAlias = dict[str, SheetRange]` | — |
| `SheetCopyEndpoint` | `sheetname: str`, `origin: CellAddressLike`, `path: Path = Path()`, `num_cols: int \| None = None` | `from_range_spec(path, spec: SheetRange, require_absolute: bool = True)`, `from_dict(data, /)` |
| `SheetCopyRequest` | `src: SheetCopyEndpoint`, `dst: SheetCopyEndpoint` | `from_dict(data)` |
| `SheetCopyResult` | `src_path: Path`, `src_sheetname: str`, `dst_path: Path`, `dst_sheetname: str`, `curr_rows: list[list[Any]]`, `prev_row_count: int` | Properties: `curr_row_count`, `num_cols`, `num_rows_cleared` (`max(prev_row_count, curr_row_count)`) |
| `SheetOptions` | `path: Path`, `sheetname: str` | Base dataclass for path + sheetname options |
| `SheetLookupOptions` | *(deprecated)* Extends `SheetOptions`; adds `key_map: Mapping[str, Any]`, `val_cols: list[str]` | `from_dict(data, /)` (deduplicates `val_cols` in order via `dict.fromkeys`), `key_str(sep="\|")`, `key_tup()` |
| `SheetLookupResult[KT, VT]` | `header: HeaderIndex`, `key: KT`, `values: Mapping[str, CellValue[KT, VT]]` | — |
| `MappedDataSearchOptions` | Extends `SheetOptions`; see below | Used by [`pyxl.read_mapped_data`](pyxl.md#mapped-data-extraction) |
| `MappedData` | `rows: list[list[Any]]`, `columns: list[str]`, `header: HeaderIndex` | Output of [`pyxl.read_mapped_data`](pyxl.md#mapped-data-extraction) |

Corresponding `TypedDict`s exported from `_worksheet.py`: `SheetRangeDict`, `SheetCopyEndpointDict`, `SheetCopyRequestDict`, `SheetLookupOptionsDict`, `MappedDataSearchOptionsDict`.

#### `MappedDataSearchOptions`

```python
MappedDataSearchOptions(
    path: fs.StrPath,
    sheetname: str,
    key_cols: String.StrInput,
    val_cols: String.StrInput | None = None,
    *,
    case_sensitive: bool = False,
    col_offset: int = 0,
    sheetname_selector_options: String.StringConditionOptions | None = None,
    column_selector_options: String.StringConditionOptions | None = None,
)
```

- Coerces `path` via `pyqi.fs.to_path`, and `key_cols` / `val_cols` via `pyqi.String.resolve_str_input` (accepts a single `str` or an iterable of strings).
- `columns -> list[str]` property: `[*self.key_cols, *self.val_cols]`.
- `sheetname_selector` / `column_selector` properties: compile `*_selector_options` with `pyqi.String.compile_condition_options(...)`; raise `RuntimeError` if the corresponding options field is `None`.
- `get_column_selection(candidates: Iterable[str], /) -> list[str]` and `get_sheetname_selection(candidates: Iterable[str]) -> list[str]`: filter `candidates` without mutating `val_cols`/`sheetname`; raise `RuntimeError` if the corresponding selector options are unset.
- `from_dict(data, /)` deserializes `path`, `sheetname` (default `""`), `key_cols`, `val_cols` (default `[]`), `case_sensitive` (default `False`), `col_offset` (default `0`), `sheetname_selector_options` (also accepting legacy alias `sheetname_selector`), and `column_selector_options` (also accepting legacy alias `column_selector`).

---

## `noxl.constants`

Source: [`src/noxl/constants/__init__.py`](../src/noxl/constants/__init__.py), [`formatting.py`](../src/noxl/constants/formatting.py), [`vba.py`](../src/noxl/constants/vba.py).

### Package-level constants (`constants/__init__.py`)

- `EXCEL_EPOCH = datetime(1899, 12, 30)` — Excel Windows serial date epoch (accounting for the Lotus 1-2-3 1900 leap-year bug).
- `DEFAULT_EXE = r"C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE"`

### Formatting constants (`constants/formatting.py`)

`CellFormat(pyqi.String.BaseEnum)`:

| Member | Value |
| --- | --- |
| `ACCOUNTING` | `'_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'` |
| `GENERAL` | `"General"` |
| `INTEGER` | `"0"` |
| `TWO_DECIMALS` | `"0.00"` |
| `COMMA_SEP_TWO_DECIMALS` | `"#,##0.00"` |
| `COMMA_SEP_INTEGER` | `"#,##0"` |
| `FLOAT` | `"0.###############"` (up to 15 decimal places) |
| `MDY` | `"m/d/yyyy"` |

Dictionary presets:

- `ACCOUNTING_FORMAT_PROPERTIES = {"num_format": CellFormat.ACCOUNTING.value}`
- `DEFAULT_HEADER_FORMAT = {"bold": True, "align": "center", "bottom": 1, "text_wrap": True}`

### VBA integer constants (`constants/vba.py`)

All values are typed `Final[int]` and re-exported on `noxl.constants` and `noxl`.

| Category | Constants |
| --- | --- |
| File / Import / Source | `xlUTF8 = 65001`, `xlInsertDeleteCells = 1`, `xlDelimited = 1`, `xlTextQualifierNone = -4142`, `xlGeneralFormat = 1`, `xlOpenXMLWorkbook = 51` (`.xlsx`), `xlDatabase = 1` |
| Pivot field orientation | `xlRowField = 1`, `xlColumnField = 2`, `xlPageField = 3` (filter), `xlDataField = 4` |
| Pivot aggregation | `xlSum = -4157`, `xlCount = -4112`, `xlCountNums = -4113`, `xlAverage = -4106`, `xlMax = -4136`, `xlMin = -4139`, `xlProduct = -4149`, `xlStDev = -4155`, `xlStDevP = -4156`, `xlVar = -4164`, `xlVarP = -4165`, `xlUnknown = 1000` |
| Sort order | `xlAscending = 1`, `xlDescending = 2` |
| Calculation state | `xlDone = 0`, `xlCalculating = 1`, `xlPending = 2` |
| Pivot layout & cache | `xlRepeatLabels = 2`, `xlCompactRow = 0`, `xlMissingItemsDefault = -1`, `xlTabular = 0`, `xlOutline = 1` |
| Slicers | `xlSlicer = 1`, `xlTimeline = 2` |

---

## `noxl.utils`

Source: [`src/noxl/utils/sheetname.py`](../src/noxl/utils/sheetname.py) (re-exported from `noxl.utils` and `noxl`).

```python
def get_resolved_sheetname(
    base_sheetname: str,
    existing_sheetnames: Iterable[str],
    /,
    copy_suffix_fmt: str = "({})",
    start_index: int = 1,
) -> str
```

- Returns `base_sheetname` unchanged if it does not match any entry in `existing_sheetnames` (case-insensitive check matching Excel's worksheet uniqueness rule).
- Otherwise appends `copy_suffix_fmt.format(index, i=index)` starting at `start_index`, incrementing until an unused name is found.
- Raises `ValueError` if `copy_suffix_fmt` is empty or does not contain `"{}"` or `"{i}"`.
- Raises `RuntimeError` if still colliding after `_MAX_ITER = 500` iterations (`index > 500 + start_index`).
- **Note:** Does not enforce Excel's 31-character worksheet name limit or forbidden characters (`: \ / ? * [ ]`).

```python
from noxl import get_resolved_sheetname

name = get_resolved_sheetname("Summary", ["Summary", "Summary(1)"])
# "Summary(2)"
```
