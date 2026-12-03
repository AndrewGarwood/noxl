# `noxl.engines.pyxl` (openpyxl Engine)

`noxl.engines.pyxl` (also accessible as `noxl.pyxl`) provides pure-Python Excel workbook reading, header detection, row counting, mapped-data extraction, and basic worksheet mutation on top of `openpyxl`. It does not require Microsoft Excel or Windows COM.

For the architectural rationale and complete ownership specification, see [ADR 0001: Explicit ownership and scoped cleanup of pyxl workbooks](adr/0001-pyxl-workbook-ownership.md).

---

## Import surface

Source: [`src/noxl/engines/pyxl/__init__.py`](../src/noxl/engines/pyxl/__init__.py)

| Import path | Exports |
| --- | --- |
| `noxl.engines.pyxl` (or `noxl.pyxl`) | `PyxlSession`, `load_workbook` (from `openpyxl`), `ROW_INDEX_COLUMN`, `Row`, `PyxlWorkbook`, `PyxlTable`, `WriteOnlyWorksheet`, `PyxlWorksheet`, `PyxlWorkbookSource`, `PyxlSheetInfo`, `is_pyxl_worksheet`, `is_pyxl_workbook_source`, `resolve_pyxl_wb`, `is_hidden_worksheet`, `get_sheetnames`, `get_visible_sheetnames`, `get_sheetinfo`, `find_sheetname`, `find_header`, `read_mapped_data`, `read_rows` (`worksheet.rows`), `read_cell_value` (`worksheet.cell_value`), `get_row_count` (`worksheet.row_count`), and submodules `workbook`, `worksheet` |
| `noxl.engines.pyxl.workbook` | `resolve`, `sheetinfo` (delegating to `resolve_pyxl_wb` and `get_sheetinfo`) |
| `noxl.engines.pyxl.worksheet` | `rows`, `cell_value`, `get_all_rows`, `row_count` |
| `noxl.engines.pyxl.worksheet.write` *(must import explicitly)* | `delete_rows`, `clear_range`, `write_rows` — **not** re-exported by `pyxl.worksheet` or `pyxl` |

---

## Workbook ownership and `PyxlSession`

Source: [`src/noxl/engines/pyxl/session.py`](../src/noxl/engines/pyxl/session.py)

**Core rule (ADR 0001):** The scope that opens a workbook owns its cleanup. Any helper receiving an existing `Workbook` or `Worksheet` only **borrows** it and never closes it.

| Input passed to helper | Owner | Cleanup boundary |
| --- | --- | --- |
| `session.open_workbook(path, ...)` | That `PyxlSession` | Session `__exit__` (success or exception) |
| `str \| Path` passed to a convenience helper | Short-lived internal `PyxlSession` | Before the helper returns or raises |
| Existing `PyxlWorkbook` passed to a helper | Caller / outer owner | Never closed by helper; load modes preserved |
| Existing `PyxlWorksheet` passed to a helper | Owner of its parent workbook | Never closed by helper |
| `str \| Path` passed to `resolve_pyxl_wb` / `workbook.resolve` | Caller | Caller must explicitly call `wb.close()` |

### `PyxlSession`

```python
class PyxlSession:
    def __enter__(self) -> PyxlSession: ...
    def open_workbook(
        self,
        path: fs.StrPath,
        /,
        read_only: bool = False,
        data_only: bool = True,
    ) -> PyxlWorkbook: ...
    def __exit__(self, _exc_type, exc, _tb) -> Literal[False]: ...
```

Key invariants:

- **Single-use state machine** (`"new"` -> `"active"` -> `"closed"`): calling `open_workbook()` outside `with`, re-entering an active session, or reusing a closed session raises `RuntimeError`. Distinct sessions may be nested.
- **Paths only:** `open_workbook()` rejects existing `Workbook` objects with `TypeError`. It never adopts external workbooks.
- **No caching or deduplication:** opening the same path twice produces two independent `Workbook` objects (possibly with different `read_only`/`data_only` flags); both are registered in an internal `ExitStack` and closed separately in reverse acquisition order.
- **Never saves:** closing only calls `wb.close()`. For edits, call `wb.save(destination)` explicitly before exiting the session.
- **Failed load safety:** if `load_workbook()` raises, nothing is registered for that call; earlier successful opens still close cleanly on unwind.
- **Cleanup error policy:** every registered workbook's `close()` is attempted even if one fails.
  - If the `with` body succeeded and close error(s) occurred: raises `ExceptionGroup` containing all close errors (each annotated via `error.add_note(...)`).
  - If the `with` body raised an exception: preserves the body exception as primary, attaches each close failure via `exc.add_note(...)`, and logs a warning via `lute`.

```python
from pathlib import Path
from noxl.engines import pyxl

path = Path(r"C:\reports\input.xlsx")

# One-shot path input: internal session opens and closes automatically.
info = pyxl.get_sheetinfo(path)

# Multi-step workflow: PyxlSession owns lifetime; helpers borrow.
with pyxl.PyxlSession() as session:
    wb = session.open_workbook(path, read_only=True, data_only=True)
    visible = pyxl.get_visible_sheetnames(wb)
    header = pyxl.find_header(wb["Data"], required_headers=["key", "value"])
    rows = pyxl.read_rows(wb["Data"], origin=header.get_offset_origin(), values_only=True)
```

---

## Types and constants

Sources: [`src/noxl/engines/pyxl/types.py`](../src/noxl/engines/pyxl/types.py), [`src/noxl/engines/pyxl/constants.py`](../src/noxl/engines/pyxl/constants.py).

- `PyxlWorksheet: TypeAlias = Worksheet | ReadOnlyWorksheet`
- `PyxlWorkbookSource: TypeAlias = WorkbookSource[PyxlWorkbook]` (`PyxlWorkbook | str | Path`)
- `Row: TypeAlias = Sequence[Any]`
- `is_pyxl_worksheet(value: Any, /) -> TypeGuard[PyxlWorksheet]`
- `is_pyxl_workbook_source(value: Any, /) -> TypeGuard[PyxlWorkbookSource]`
- `PyxlSheetInfo(state: str, index: int)` — frozen dataclass; property `is_hidden -> bool` (`"hidden" in self.state.lower()`).
- `ROW_INDEX_COLUMN = "__row_index__"` — column name appended to `MappedData.columns` by `read_mapped_data`.

---

## Workbook inspection and header detection

Sources: [`src/noxl/engines/pyxl/utils.py`](../src/noxl/engines/pyxl/utils.py), [`src/noxl/engines/pyxl/workbook/read.py`](../src/noxl/engines/pyxl/workbook/read.py).

| Function | Signature | Path load flags | Notes |
| --- | --- | --- | --- |
| `resolve_pyxl_wb` | `(src: PyxlWorkbookSource, /, read_only: bool = False, data_only: bool = True) -> PyxlWorkbook` | Caller-specified | Low-level resolver. Borrows `Workbook`; loads path as **caller-owned** (caller must close). |
| `workbook.resolve` | `(wb_source: PyxlWorkbookSource, /, read_only: bool = False, data_only: bool = True) -> PyxlWorkbook` | Caller-specified | Thin wrapper around `resolve_pyxl_wb`. |
| `is_hidden_worksheet` | `(ws: PyxlWorksheet, /) -> bool` | N/A | `"hidden" in ws.sheet_state.lower()` (matches `"hidden"` and `"veryHidden"`). |
| `get_sheetnames` | `(wb_source: PyxlWorkbookSource, /) -> list[str]` | `read_only=False, data_only=True` | Returns all sheet names regardless of visibility. |
| `get_visible_sheetnames` | `(wb_source: PyxlWorkbookSource, /) -> list[str]` | `read_only=False, data_only=True` | Returns sheet names where `not is_hidden_worksheet(wb[name])`. |
| `get_sheetinfo` | `(wb_source: PyxlWorkbookSource, /) -> dict[str, PyxlSheetInfo]` | `read_only=True, data_only=True` | Maps each sheet name to `PyxlSheetInfo(sheet_state, 0-based index)`. |
| `workbook.sheetinfo` | `(wb_source: PyxlWorkbookSource, /) -> dict[str, PyxlSheetInfo]` | `read_only=True, data_only=True` | Thin wrapper around `get_sheetinfo`. |
| `find_sheetname` | `(wb_source: PyxlWorkbookSource, filter_fn: Callable[[str], bool], /) -> str` | `read_only=False, data_only=True` | Finds first matching sheet via `pyqi.Array.find(..., strict=True)`. Wraps errors in `ValueError`. |

### `find_header`

```python
def find_header(
    src: PyxlWorkbookSource | PyxlWorksheet,
    *,
    sheetname: str | Callable[[str], bool] | None = None,
    required_headers: Sequence[str] | None = None,
    min_header_len: int = 2,
    scan_rows: int = 25,
    scan_cols: int = 50,
    unique_sheetname: bool = False,
    normalize_header_value: Callable[..., str] | None = None,
    col_offset: int | None = None,
) -> HeaderIndex
```

- When `src` is a `PyxlWorksheet`, `sheetname` is ignored and the worksheet is borrowed directly.
- When `src` is a `PyxlWorkbookSource`, `sheetname` is required (raises `RuntimeError` if `None`):
  - `str`: exact sheet name match.
  - `Callable[[str], bool]`: selects sheet via `Array.find(wb.sheetnames, sheetname, unique=unique_sheetname, strict=True)`.
  - Paths are opened with `read_only=False, data_only=True`.
- Validation: `scan_rows` and `scan_cols` must be positive ints; `col_offset` (0-based slice offset, default `0`) must be a nonnegative int; when `required_headers` is falsy, `min_header_len` must be `>= 1`.
- Matching:
  - Streams rows via `closing(ws.iter_rows(min_row=1, max_row=max_scan_row, min_col=1 + col_offset, max_col=max_scan_col, values_only=True))` (without materializing the entire worksheet) and works on read-only sheets whose `max_row`/`max_column` is `None`.
  - Default `normalize_header_value` is `normalize_cell_value(..., case_sensitive=False)`.
  - If `required_headers` is provided, every normalized required header must appear in the row; otherwise, at least `min_header_len` distinct normalized non-empty headers must appear.
  - Returns `HeaderIndex(row=row_idx, sheetname=ws.title, columns=OrderedDict(...))` with raw stripped header text mapped to 1-based column indices.
- Wraps all exceptions (including missing sheet `KeyError` and not-found `ValueError`) in `RuntimeError`.

---

## Worksheet reading

Source: [`src/noxl/engines/pyxl/worksheet/read.py`](../src/noxl/engines/pyxl/worksheet/read.py).

| Export (`pyxl` / `pyxl.worksheet`) | Signature | Notes |
| --- | --- | --- |
| `read_cell_value` / `cell_value` | `(ws: PyxlWorksheet, /, row: int, column: int) -> Any` | Returns `ws.cell(row, column).value` (1-based). |
| *(worksheet only)* `get_all_rows` | `(ws: PyxlWorksheet, /, values_only: bool = True) -> list[Row]` | Returns `list(ws.iter_rows(values_only=values_only))`. |
| `read_rows` / `rows` | `(src, sheetname=None, origin=None, max_cols=None, values_only=True) -> list[Row]` | Eager row read from `origin` (default `"A1"`). |
| `get_row_count` / `row_count` | `(src, /, sheetname=None, *, origin="A1", num_cols=None, is_empty_row=_is_empty_row, use_max_row=False) -> int` | Counts contiguous non-empty rows or `max_row` span. |

### `read_rows` (`worksheet.rows`)

```python
def rows(
    src: PyxlWorksheet | PyxlWorkbookSource,
    sheetname: str | None = None,
    origin: CellAddressLike | None = None,
    max_cols: int | None = None,
    values_only: bool = True,
) -> list[Row]
```

- **Live-cell restriction (ADR 0001):** passing a `str | Path` with `values_only=False` raises `ValueError` **before** opening the file, because openpyxl `Cell` objects remain bound to their parent worksheet/workbook. Open a `PyxlSession` and pass `wb` or `wb[sheetname]` instead.
- `sheetname` is required when `src` is a workbook or path (raises `ValueError` wrapped in `RuntimeError` if omitted or falsy).
- Paths are opened with `read_only=False, data_only=True`.
- Computes `row_start = max(origin.row, ws.min_row)`, `col_start = max(origin.col, ws.min_column)`, and `col_end = origin.col + max_cols - 1 if max_cols else ws.max_column`.
- Errors inside the worksheet context are wrapped in `RuntimeError`.

```python
from noxl.engines import pyxl

# Detached values from a path
data = pyxl.read_rows(r"C:\reports\input.xlsx", sheetname="Data", origin="A2", max_cols=4)

# Live Cell objects require an explicit owner
with pyxl.PyxlSession() as session:
    wb = session.open_workbook(r"C:\reports\input.xlsx", read_only=True)
    cell_rows = pyxl.read_rows(wb, sheetname="Data", origin="A2", values_only=False)
    first_val = cell_rows[0][0].value
```

### `get_row_count` (`worksheet.row_count`)

```python
def row_count(
    src: PyxlWorksheet | PyxlWorkbookSource,
    /,
    sheetname: str | None = None,
    *,
    origin: CellAddressLike = "A1",
    num_cols: int | None = None,
    is_empty_row: Callable[[Row], bool] = _is_empty_row,
    use_max_row: bool = False,
) -> int
```

- `src` is positional-only; `sheetname` may be passed positionally or by keyword; `origin`, `num_cols`, `is_empty_row`, and `use_max_row` are keyword-only.
- Validates `origin` via `CellAddress.from_any(origin)` and `num_cols` via `require.positive_integer` **before** opening any path.
- Opens path inputs with `read_only=True, data_only=True`.
- `use_max_row=True`: returns `max(0, ws.max_row - start.row + 1)` without scanning cell values (includes blank rows); raises `ValueError` if `ws.max_row is None` (e.g., after `ws.reset_dimensions()` on a read-only sheet).
- `use_max_row=False` (default): scans columns `origin.col .. origin.col + num_cols - 1` (or through `ws.max_column` when `num_cols is None`) from `origin.row` downward, stopping at the first row where `is_empty_row(row)` returns `True` or at `ws.max_row`.
- Default `_is_empty_row` treats a row as empty when every cell/value is `None` or `""` (unlike `noxl.models.is_empty_cell_value`, whitespace `" "`, `"null"`, and `"none"` are **not** empty).

---

## Mapped data extraction

Source: [`src/noxl/engines/pyxl/read_data.py`](../src/noxl/engines/pyxl/read_data.py).

```python
def read_mapped_data(
    options: MappedDataSearchOptions,
    /,
    data_only: bool = True,
    scan_rows: int = 10,
    scan_cols: int = 50,
    key_normalizer: Callable[[Any], str] = lambda x: str(x).strip(),
    skip_incomplete_keys: bool = True,
) -> MappedData
```

Behavior:

1. Always opens `options.path` in its own short-lived `PyxlSession` with `read_only=True, data_only=data_only` (does not accept or implicitly reuse an existing workbook).
2. Resolves target sheet in order:
   1. `options.sheetname` (if truthy)
   2. `options.sheetname_selector` via `Array.find(..., strict=True)` (if `options.sheetname_selector_options` is set)
   3. The sole sheet if `len(wb.sheetnames) == 1`
   4. Otherwise raises `RuntimeError`.
3. Calls `find_header(ws, required_headers=options.columns, scan_rows=scan_rows, scan_cols=scan_cols, normalize_header_value=..., col_offset=options.col_offset)` respecting `options.case_sensitive` for both header discovery and column lookup.
4. Collects `options.val_cols` plus any headers matched by `options.column_selector` (if `options.column_selector_options` is set).
5. Streams data rows via `closing(ws.iter_rows(min_row=header.row + 1, max_row=ws.max_row, values_only=True))` (safe even when `ws.max_row is None` or sparse rows are shorter than the header):
   - Builds `key = tuple(key_normalizer(r[col_idx - 1]) for col_idx in key_indices.values())`.
   - Skips the row if any key element is falsy (`""`), or if `skip_incomplete_keys=True` and any key element equals `"None"` (the default `str(None)` result).
   - Tracks seen keys in `keys_seen` and raises `RuntimeError` if a duplicate normalized `key` is encountered.
   - Appends `[*key, *values, row_idx]` (where `row_idx` is the 1-based Excel row number).
6. Returns `MappedData(rows=rows, columns=[*options.key_cols, *_val_cols, "__row_index__"], header=header)`.
7. Wraps all errors in `RuntimeError`.

```python
from noxl.models import MappedDataSearchOptions
from noxl.engines import pyxl

opts = MappedDataSearchOptions(
    path=r"C:\reports\inventory.xlsx",
    sheetname="Data",
    key_cols=["Material", "Plant"],
    val_cols=["Stock", "Value"],
)
result = pyxl.read_mapped_data(opts)
# result.columns -> ["Material", "Plant", "Stock", "Value", "__row_index__"]
# result.rows[0] -> ["MAT-01", "US01", 120, 4500.0, 2]
```

---

## Worksheet writing

Source: [`src/noxl/engines/pyxl/worksheet/write.py`](../src/noxl/engines/pyxl/worksheet/write.py).

**Import explicitly:** `from noxl.engines.pyxl.worksheet import write` (not re-exported on `noxl.engines.pyxl` or `noxl.engines.pyxl.worksheet`).

All three helpers borrow the supplied worksheet, never close its parent workbook, and never save the workbook.

| Function | Signature | Behavior |
| --- | --- | --- |
| `delete_rows` | `(ws: PyxlWorksheet, /, row_min: int = 2, row_max: int \| None = None) -> PyxlWorksheet` | Rejects `ReadOnlyWorksheet` (`ValueError`) and non-positive `row_min`. Deletes rows `row_min..row_max` **inclusive** (`amount = row_max - row_min + 1`; no-op if `row_max < row_min`). |
| `clear_range` | `(ws: PyxlWorksheet, /, row_min: int = 2, row_max: int \| None = None, col_min: int = 1, col_max: int \| None = None) -> PyxlWorksheet` | Rejects `ReadOnlyWorksheet` (`ValueError`). Sets `ws.cell(row, col).value = None` across inclusive `[row_min..row_max]` x `[col_min..col_max]` (defaulting upper bounds to `ws.max_row` / `ws.max_column`). |
| `write_rows` | `(ws: PyxlWorksheet, rows: Sequence[Sequence[Any]], origin: CellAddressLike = "A2", /) -> PyxlWorksheet` | Positional-only arguments. Writes each value cell-by-cell (`O(M x N)`) starting at `origin`. Wraps errors in `RuntimeError`. |

```python
from pathlib import Path
from noxl.engines import pyxl
from noxl.engines.pyxl.worksheet import write as pyxl_write

path = Path(r"C:\reports\output.xlsx")

with pyxl.PyxlSession() as session:
    wb = session.open_workbook(path, read_only=False, data_only=False)
    ws = wb["Data"]
    pyxl_write.clear_range(ws, row_min=2)
    pyxl_write.write_rows(ws, [["A", 10], ["B", 20]], "A2")
    wb.save(path)  # explicit save required
```

**Notes (`worksheet/write.py`):**

- `write_rows` uses cell-by-cell `ws.cell(...).value = value` assignment; for large bulk writes into an existing template or when performance matters on Windows with Excel installed, consider [`xlcom.worksheet.write_rows`](xlcom.md#worksheet-writing-xlcomworksheetwritepy).
- When editing and saving a workbook that contains formulas, open with `data_only=False`; opening with the default `data_only=True` strips formulas and replaces them with cached values on `wb.save()`.
