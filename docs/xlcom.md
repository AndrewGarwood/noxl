# `noxl.engines.xlcom` (Windows Excel COM Engine)

`noxl.engines.xlcom` (also accessible as `noxl.xlcom`) automates Microsoft Excel through Windows COM (`pywin32` / `win32com.client`) and `psutil` process management.

- API reference: [Excel VBA API](https://learn.microsoft.com/en-us/office/vba/api/overview/excel)

**Requirements:** Windows, a local Microsoft Excel desktop installation, `pywin32>=312`, and `psutil` (installed transitively via `pyqi`).

---

## Import surface

Source: [`src/noxl/engines/xlcom/__init__.py`](../src/noxl/engines/xlcom/__init__.py)

| Import path | Exports |
| --- | --- |
| `noxl.engines.xlcom` (or `noxl.xlcom`) | `ExcelSession`, `ComWorkbookSource`, `TableReference`, `SheetKey`, `to_com_payload`, `is_empty_cell_value`, `refresh_all`, `legacy_text_import` (`legacy.text_import`), and submodules `workbook`, `worksheet`, `pivot`, `legacy` |
| `noxl.engines.xlcom.workbook` | `add_worksheet`, `resolve_dst_sheet`, `get_worksheet`, `get_sheetnames`, and `ManagedName` submodule (`entry`, `value`, `ref`, `ref_range`, `ref_range_value`) |
| `noxl.engines.xlcom.worksheet` | `range_by_dimensions`, `get_value`, `get_cell`, `get_range`, `read_range` (alias of `get_range`), `get_current_region`, `get_current_region_dimensions`, `clear_range`, `write_rows` |
| `noxl.engines.xlcom.pivot` | `create`, `refresh`, `CreateOptions`, `TableSource`, `TableDestination`, `Fields`, `FieldType`, `AxisFieldType`, `AxisFieldOptions`, `DataFieldOptions`, `FilterFieldOptions`, `AxisFieldOptionsInput`, `FilterFieldsInput`, `DataFieldsInput`, `is_aggregation_mapping`, `SlicerOptions`, `SlicerPosition`, `SlicerType`, `SortOrder` (`ExcelSortOrder`), `SortOptions` (`ExcelSortOptions`) |
| `noxl.engines.xlcom.legacy` | `text_import`, `ConnectionSource`, `get_text_import_attrs`, `delimiter_attrs`, `safe_setattr`, `TextImportAttributesDict`, `ExcelDelimiterAttributesDict` |

---

## Core types (`xlcom/types.py`)

Source: [`src/noxl/engines/xlcom/types.py`](../src/noxl/engines/xlcom/types.py)

- `ComWorkbookSource: TypeAlias = WorkbookSource[CDispatch]` (`win32com.client.CDispatch | str | Path`)
- `SheetKey: TypeAlias = str | int` — key passed to `Workbook.Worksheets(key)` (Excel COM integer indices are **1-based**).
- `TableReference(wb_source: ComWorkbookSource, sheetname: str, tablename: str)` — dataclass locating a PivotTable for [`pivot.refresh`](#pivottables-and-slicers-xlcompivot).

---

## `ExcelSession`

Source: [`src/noxl/engines/xlcom/session.py`](../src/noxl/engines/xlcom/session.py)

`ExcelSession` is a dataclass context manager that launches a dedicated `Excel.Application` instance via `win32com.client.DispatchEx("Excel.Application")`, tracks its OS PID, manages opened workbooks, and tears down both COM and the process on exit.

### Configuration fields

| Field | Type | Default | Meaning |
| --- | --- | --- | --- |
| `visible` | `bool` | `False` | Sets `excel.Visible` |
| `display_alerts` | `bool` | `False` | Sets `excel.DisplayAlerts` |
| `screen_updating` | `bool` | `False` | Sets `excel.ScreenUpdating` |
| `enable_events` | `bool` | `False` | Sets `excel.EnableEvents` |
| `auto_recover` | `bool` | `False` | Sets `excel.AutoRecover.Enabled` |
| `kill_on_exit` | `bool` | `True` | Force-terminates the owned `EXCEL.EXE` PID on cleanup if still running |
| `quit_timeout` | `float` | `5.0` | Seconds to wait for the Excel process to exit cleanly after `excel.Quit()` before force-killing (when `kill_on_exit=True`) |

### Properties

- `excel -> CDispatch` — active `Excel.Application` COM object; raises `RuntimeError` outside an active `with` block.
- `pid -> int` — OS PID of the launched Excel process (resolved from `Application.Hwnd` via `win32process.GetWindowThreadProcessId`); raises `RuntimeError` if inactive or PID could not be resolved.

### COM threading and cleanup lifecycle

1. **Entry (`__enter__`):**
   - Calls `pythoncom.CoInitialize()` on the calling thread.
   - Launches an isolated Excel process via `win32.DispatchEx("Excel.Application")` (does not attach to a user's running Excel window).
   - Resolves `_pid` and wraps it in `psutil.Process(self._pid)`.
   - Applies visibility/alert/updating/events/auto-recover flags and installs a `lute.WarningManager` ignore filter for `r".*wmf image format is not supported.*"`.
   - If any step in `__enter__` fails, `_cleanup()` quits/terminates Excel and calls `CoUninitialize()` before re-raising.
2. **Exit (`__exit__`):**
   - Calls `close_all_workbooks(save_changes=False)` (reverse insertion order) and calls `excel.Quit()`.
   - Clears COM references, runs `gc.collect()`, and waits up to `quit_timeout` seconds (`self._proc.wait(timeout=self.quit_timeout)`) for the process to exit cleanly.
   - If still running and `kill_on_exit=True`, calls `terminate_owned_process()` to guarantee no orphaned hidden `EXCEL.EXE` remains.
   - Calls `pythoncom.CoUninitialize()` and removes installed warning filters (in both `__exit__` and `_cleanup`).
   - Returns `False` (never suppresses exceptions).

**COM threading rules:**

- Keep all `ExcelSession` calls and returned `CDispatch` objects on the thread that entered the session (STA apartment).
- Do not pass COM `Workbook`/`Worksheet`/`Range` objects from one `ExcelSession` into another `ExcelSession` or across threads.
- Workbooks are tracked in `self._workbooks` keyed by normalized path (`ExcelSession.workbook_key(wb)`).

### Workbook, calculation, and process methods

| Method | Signature | Behavior |
| --- | --- | --- |
| `open_workbook` | `(path: StrPath, /, update_links: int = 0, read_only: bool = False, activate: bool = True) -> CDispatch` | Opens via `excel.Workbooks.Open(...)`, optionally activates, registers in `_workbooks`. |
| `add_workbook` | `(path: StrPath, /) -> CDispatch` | Creates a new workbook, immediately saves as `.xlsx` (`FileFormat=51`) at normalized `path`, and registers in `_workbooks`. |
| `resolve_wb_source` | `(src: ComWorkbookSource, /) -> CDispatch` | Calls `open_workbook(src)` for `str \| Path`; returns existing `CDispatch` unchanged (does not add it to `_workbooks`). |
| `close_workbook` | `(wb: CDispatch, /, save_changes: bool = False) -> None` | Calls `wb.Close(SaveChanges=save_changes)`, removes from `_workbooks`, and runs `gc.collect()`. |
| `close_all_workbooks` | `(/, save_changes: bool = False) -> None` | Closes every tracked workbook in reverse insertion order, logging warnings on failures, clears `_workbooks`, runs `gc.collect()`. |
| `save_workbook` | `(wb: CDispatch, /, timeout: float = 20.0) -> None` | Saves with a timeout watchdog (see below). |
| `terminate_owned_process` | `() -> bool` | Force-kills `self._proc` via `pyqi.fs.kill_procs`; returns `False` (and prints a `LogMsg`) if not running. |
| `wait_for_idle` | `(timeout_seconds: int = 900, poll_seconds: float = 2.0) -> None` | Polls `excel.CalculationState == CalculationState.DONE` and `bool(excel.Ready)`; raises `TimeoutError` at deadline. |
| `wait_for_async_query_complete` | `() -> None` | Calls `excel.CalculateUntilAsyncQueriesDone()` then `wait_for_idle()`. |
| `workbook_key` | `@staticmethod (wb: ComWorkbookSource, /) -> str` | Normalized path string (`pyqi.fs.normalized`) from a path or `wb.FullName`. |
| `is_readonly_workbook` | `(wb: CDispatch, /) -> bool` | Returns `bool(wb.ReadOnly)`. |

### Saving and watchdog behavior

`save_workbook(wb, timeout=20.0)` guards against Excel's `wb.Save()` blocking indefinitely (for example, on hidden prompts or stalled network shares):

1. Raises `RuntimeError` immediately if `wb.ReadOnly` is `True`.
2. Starts a daemon `threading.Timer(timeout, ...)`. If the timer fires before `wb.Save()` returns, it logs a warning and calls `self.terminate_owned_process()` to break the stuck COM call.
3. Raises `ExcelSaveTimeoutError` if the watchdog fired.
4. After a normal return, verifies `bool(wb.Saved)`; raises `RuntimeError` if the workbook is still dirty.

**Hazard:** if the save watchdog triggers, the owned `EXCEL.EXE` process is terminated immediately, invalidating **every** open COM object in that `ExcelSession`.

### Moving or copying sheets (`move_sheet`)

```python
def move_sheet(
    self,
    src: ComWorkbookSource,
    src_sheet: SheetKey,
    dst: ComWorkbookSource,
    *,
    dst_anchor_key: SheetKey | None = None,
    dst_anchor_how: Literal["Before", "After"] = "After",
    mk_copy: bool = True,
    result_sheetname: str | None = None,
) -> CDispatch
```

- Resolves `src` and `dst` via `resolve_wb_source`; both must be tracked in `self._workbooks` of the same `ExcelSession`.
- Requires that `src_ws.Name` does **not** already exist in `dst` (raises `ValueError` wrapped in `RuntimeError`).
- Defaults to placing after the last sheet of `dst` when `dst_anchor_key is None`.
- Invokes `src_ws.Copy(Before=..., After=...)` (if `mk_copy=True`) or `src_ws.Move(...)`, verifies workbook count, source/destination sheet counts, index bounds, and parent workbook, optionally renames to `result_sheetname`, saves `dst` via direct `dst.Save()` (not the watchdog `save_workbook`), verifies `dst.Saved`, and returns the destination worksheet `CDispatch`.

### COM add-in helpers

- `get_com_addin(name: str, /) -> CDispatch` — returns `self.excel.COMAddIns(name)`; raises `Exception` if `None` or lookup fails.
- `get_addins() -> list[CDispatch]` — iterates `1..COMAddIns.Count` (1-based COM indexing) and returns each `COMAddIns.Item(i)`.
- `get_addin_snapshots(attrs: Sequence[str] | None = None, /) -> list[dict[str, Any]]` — defaults to Excel COM PascalCase attributes `("Description", "ProgId", "Guid", "Connect")`; calls `get_addins()` and catches exceptions into `[{"error": repr(e)}]`.

```python
from pathlib import Path
from noxl.engines import xlcom

path = Path(r"C:\reports\template.xlsx")

with xlcom.ExcelSession() as xl:
    wb = xl.open_workbook(path)
    ws = xlcom.workbook.get_worksheet(wb, "Data")
    xlcom.worksheet.write_rows(ws, [["A", 10], ["B", 20]], origin="A2")
    xl.wait_for_idle(timeout_seconds=120)
    xl.save_workbook(wb, timeout=30.0)
    xl.close_workbook(wb)
```

---

## Workbook utilities and named ranges

Sources: [`src/noxl/engines/xlcom/utils.py`](../src/noxl/engines/xlcom/utils.py), [`workbook/_sheets.py`](../src/noxl/engines/xlcom/workbook/_sheets.py), [`workbook/_names.py`](../src/noxl/engines/xlcom/workbook/_names.py).

### `xlcom.refresh_all`

```python
def refresh_all(wb_source: ComWorkbookSource, /, *, save: bool = True) -> None
```

Opens a new `ExcelSession`, resolves `wb_source`, calls `wb.RefreshAll()`, calls `xl.wait_for_async_query_complete()`, and saves via `xl.save_workbook(wb)` when `save=True` and the workbook is not read-only. Wraps errors in `RuntimeError`.

### `xlcom.workbook` sheet helpers (`workbook/_sheets.py`)

| Function | Signature | Notes |
| --- | --- | --- |
| `get_sheetnames` | `(wb: CDispatch, /) -> list[str]` | Returns all worksheet names. Wraps errors in `RuntimeError`. |
| `get_worksheet` | `(wb: CDispatch, key: str \| int, /) -> CDispatch` | Returns `wb.Worksheets(key)`. Wraps errors in `RuntimeError`. |
| `add_worksheet` | `(wb: CDispatch, sheetname: Optional[str], /, after: Optional[int \| str] = None) -> CDispatch` | Resolves `anchor` worksheet COM object (`wb.Worksheets(count)` when `after is None`, `wb.Worksheets(after)` for `str`, or clamped 1-based `wb.Worksheets(idx)` for `int`), calls `wb.Worksheets.Add(After=anchor)`, and optionally sets `ws.Name`. |
| `resolve_dst_sheet` | `(wb: CDispatch, base: str, use_existing: bool = False) -> CDispatch` | Creates `base` if absent; if present and `use_existing=True`, returns `wb.Worksheets(base)`; otherwise creates the first free `f"{base}{idx}"` starting at `idx = 0`. |

### `xlcom.workbook.ManagedName` (`workbook/_names.py`)

Thin wrappers around workbook-level `wb.Names(name)`:

| Function | Return value |
| --- | --- |
| `entry(wb, name, /) -> CDispatch` | `wb.Names(name)` |
| `value(wb, name, /) -> Any` | `wb.Names(name).Value` |
| `ref(wb, name, /) -> Any` | `wb.Names(name).RefersTo` |
| `ref_range(wb, name, /) -> Any` | `wb.Names(name).RefersToRange` |
| `ref_range_value(wb, name, /) -> Any` | `wb.Names(name).RefersToRange.Value` |

---

## Payload sanitization and worksheet I/O

Sources: [`src/noxl/engines/xlcom/payload.py`](../src/noxl/engines/xlcom/payload.py), [`worksheet/read.py`](../src/noxl/engines/xlcom/worksheet/read.py), [`worksheet/write.py`](../src/noxl/engines/xlcom/worksheet/write.py).

### Payload sanitization and empty checks (`xlcom/payload.py`)

- `to_com_payload(rows: Sequence[Sequence[Any]], /) -> tuple[tuple[Any, ...], ...]` — converts a 2D sequence into nested tuples suitable for `Range.Value = ...`. Converts `Enum` to its `.value`, `Decimal` to `float`, `os.PathLike` (`Path`) to `str`, timezone-aware `datetime` to naive `datetime`, `datetime.time` to `"%I:%M:%S %p"`, and preserves `None`.
- `is_empty_cell_value(value: Any, /, empty_values: Sequence[Any] = (None, "")) -> bool` — checks `any(v == value for v in empty_values)`. Unlike `noxl.models.is_empty_cell_value`, does not strip/lowercase strings or treat `"null"`/`"none"` as empty.

### Worksheet reading (`xlcom/worksheet/read.py`)

| Function | Signature | Behavior |
| --- | --- | --- |
| `range_by_dimensions` | `(ws: CDispatch, origin: CellAddressLike, /, num_rows: int, num_cols: int) -> CDispatch` | Returns COM `Range` spanning `num_rows` x `num_cols` starting at `origin`. Raises `ValueError` if `num_rows <= 0` or `num_cols <= 0`. |
| `get_cell` | `(ws: CDispatch, addr: CellAddressLike = "A2", /) -> CDispatch` | Returns `ws.Cells(row, col)`. |
| `get_value` | `(ws: CDispatch, addr: CellAddressLike, /) -> Any` | Returns `get_cell(ws, addr).Value`. Wraps errors in `RuntimeError`. |
| `get_range` (`read_range`) | `(ws: CDispatch, origin: CellAddressLike = "A2", end: Optional[CellAddressLike] = None, /, use_current_region: bool = False) -> CDispatch` | Returns `ws.Range(start, end)` when `end` is provided; otherwise `ws.Range(start).CurrentRegion` if `use_current_region=True`, else single-cell `ws.Range(start)`. |
| `get_current_region` | `(ws: CDispatch, addr: CellAddressLike = "A2", /, include_header: bool = True) -> CDispatch` | Returns `CurrentRegion`; when `include_header=False`, offsets down 1 row and resizes by `Rows.Count - 1` (raises `ValueError` if `Rows.Count <= 1`). |
| `get_current_region_dimensions` | `(region: CDispatch, /) -> tuple[int, int]` | Returns `(region.Rows.Count, region.Columns.Count)`, validating both are non-`bool` integers. Wraps errors in `RuntimeError`. |

### Worksheet writing (`xlcom/worksheet/write.py`)

- `clear_range(ws: CDispatch, /, origin: CellAddressLike, num_rows: Optional[int] = None, num_cols: Optional[int] = None) -> None`
  - If both `num_rows` and `num_cols` are provided, clears `range_by_dimensions(ws, origin, num_rows, num_cols).ClearContents()`.
  - If either is `None`, clears only the single cell at `origin` via `get_range(ws, origin).ClearContents()`. Wraps errors in `RuntimeError`.
- `write_rows(ws: CDispatch, /, rows: Sequence[Sequence[Any]], origin: CellAddressLike = "A2") -> None`
  - No-op if `rows` (or standardized rows) is empty.
  - Standardizes row lengths via `pyqi.Array.matrix.standardize_row_length(rows)` first, computes `(M, N)` from the standardized matrix, sanitizes with `to_com_payload(...)`, and assigns the entire block in one COM call (`_range.Value = ...`). Wraps errors in `RuntimeError`.

---

## PivotTables and Slicers (`xlcom.pivot`)

Sources: [`pivot/field.py`](../src/noxl/engines/xlcom/pivot/field.py), [`pivot/options.py`](../src/noxl/engines/xlcom/pivot/options.py), [`pivot/slicer.py`](../src/noxl/engines/xlcom/pivot/slicer.py), [`pivot/table.py`](../src/noxl/engines/xlcom/pivot/table.py).

### Field configuration (`pivot/field.py`)

- `FieldType(BaseIntEnum)`: `ROW = 1` (`xlRowField`), `COLUMN = 2` (`xlColumnField`), `FILTER = 3` (`xlPageField`), `VALUE = 4` (`xlDataField`).
- `AxisFieldType = Literal[FieldType.ROW, FieldType.COLUMN]`.
- `DataFieldOptions(field: str, pivot_fn: ExcelAggregation, display_name: Optional[str] = None)`:
  - Property `display -> str`: `self.display_name or self.pivot_fn.field_text(self.field)`.
- `AxisFieldOptions`:
  - `field: str`
  - `subtotals: list[ExcelAggregation] = []` (empty list applies no custom subtotal payload)
  - `layout: LayoutForm = LayoutForm.OUTLINE`
  - `item_positions: dict[str, int] = {}` (1-based `PivotItem.Position`; `__post_init__` raises `ValueError` if any value `< 1`)
  - `repeat_labels: bool = False`
  - `include_new_items_in_filter: bool = False` (when `True`, sets `pf.IncludeNewItemsInFilter = True`)
- `FilterFieldOptions(field: str, selection: list[str] = [], enable_multiple_page_items: bool = True)`.
- `is_aggregation_mapping(value: Any, /) -> TypeGuard[Mapping[ExcelAggregation, Arbitrary[str]]]`.
- `Fields(rows=None, columns=None, values=None, filters=None, default_pivot_fn=ExcelAggregation.SUM)`:
  - Normalizes `rows` and `columns` (`str | AxisFieldOptions | Iterable[...]`) into `list[AxisFieldOptions]`.
  - Normalizes `filters` (`str | FilterFieldOptions | Iterable[...]`) into `list[FilterFieldOptions]`.
  - Normalizes `values` (`str | DataFieldOptions | Iterable[str | DataFieldOptions] | Mapping[ExcelAggregation, Arbitrary[str]]`) into `list[DataFieldOptions]`, using `default_pivot_fn` for plain strings or each mapping key as `pivot_fn`.

### Source, destination, and slicers (`pivot/options.py`, `pivot/slicer.py`)

- `TableSource(sheetname=None, tablename=None, origin=None, num_rows=None, num_cols=None, range_obj=None, range_spec=None)`:
  - If `range_spec: SheetRange` is passed, `__post_init__` copies `sheetname`, `origin`, and `num_cols`.
  - `resolve(wb: CDispatch, /) -> str | CDispatch` resolution priority:
    1. `range_obj` (returned directly)
    2. `tablename` (if `sheetname` is also set, returns `wb.Worksheets(sheetname).ListObjects(tablename).Range`; otherwise returns `tablename` string)
    3. `sheetname` + `origin`: if both `num_rows` and `num_cols` are set, returns the bounded `Range`; otherwise returns `start_cell.CurrentRegion`.
    4. Raises `ValueError` (wrapped in `RuntimeError`) if none of the above are provided.
- `TableDestination(sheetname: str = "Pivot", addr: CellAddressLike = "A3", tablename: str | None = None, use_existing_sheet: bool = False)` *(note: field name is `addr`, not `address`)*.
- `SlicerType(BaseIntEnum)`: `SLICER = 1`, `TIMELINE = 2`.
- `SlicerPosition(top: float = 100.0, left: float = 400.0, width: float = 150.0, height: float = 200.0)` (Excel points; `1 pt = 1/72 in`).
- `SlicerOptions(field: str, caption: Optional[str] = None, type: SlicerType = SlicerType.SLICER, position: Optional[SlicerPosition] = None, selection: list[str] = [])`: defaults `caption = field` in `__post_init__`.
- `CreateOptions`:
  - `wb_source: ComWorkbookSource`
  - `src: TableSource`
  - `dst: TableDestination = TableDestination()`
  - `fields: Fields = Fields()`
  - `slicers: list[SlicerOptions] = []`
  - `sort: ExcelSortOptions | None = None`
  - `save_on_close: bool = True`
  - `row_grand: bool = True`
  - `col_grand: bool = True`

### `pivot.create` and `pivot.refresh` (`pivot/table.py`)

- `pivot.refresh(pt: CDispatch | TableReference, *, save: bool = True) -> bool`:
  - For a `CDispatch` PivotTable, calls `bool(pt.RefreshTable())` (caller owns the session/saving).
  - For a `TableReference`, opens a new `ExcelSession`, resolves `wb_source`, refreshes `wb.Worksheets(sheetname).PivotTables(tablename)`, and saves via `xl.save_workbook(wb)` when `refreshed and save` and the workbook is writable.
- `pivot.create(options: CreateOptions, /) -> None`:
  - Opens its own `ExcelSession`, resolves `options.wb_source` and `options.src`, resolves the destination sheet via `workbook.resolve_dst_sheet`, verifies the destination cell is empty (`noxl.models._cell.is_empty_cell_value`), validates or auto-generates `dst_tablename`, creates a PivotCache (`SourceType=xlDatabase, Version=8`) and PivotTable (`DefaultVersion=8`, `xlCompactRow`), applies `row_grand`/`col_grand`, fields (hiding non-selected filter items while guarding against hiding all `PivotItems`), optional `AutoSort`, and slicers (auto-stacking vertically at `left=500.0` when `position` is `None`, setting `item.Selected` directly on each `SlicerItem`), saves when `options.save_on_close=True`, and closes the workbook.
- `pivot.create(*, wb_source, src, dst, fields, slicers, sort=None, save_on_close=True, row_grand=True, col_grand=True) -> None`:
  - Runs the same workflow using keyword arguments instead of a `CreateOptions` instance. Supply all five required keywords; use `slicers=[]` if no slicers are needed. Do not mix the two call forms.

```python
from pathlib import Path
from noxl import ExcelAggregation
from noxl.engines.xlcom import pivot

opts = pivot.CreateOptions(
    wb_source=Path(r"C:\reports\sales.xlsx"),
    src=pivot.TableSource(sheetname="Data", origin="A1"),
    dst=pivot.TableDestination(sheetname="Summary", addr="A3", use_existing_sheet=False),
    fields=pivot.Fields(
        rows=[pivot.AxisFieldOptions("Region", layout=pivot.LayoutForm.TABULAR, repeat_labels=True)],
        columns="Quarter",
        values={ExcelAggregation.SUM: ["Revenue", "Units"]},
        filters="Channel",
    ),
    sort=pivot.SortOptions(on="Region", by="Sum of Revenue", order=pivot.SortOrder.DSC),
    slicers=[pivot.SlicerOptions(field="Channel")],
)
pivot.create(opts)
```

**Notes (`pivot/table.py`):**

- `pivot.create` manages its own `ExcelSession`: pass a file path (`str | Path`) for `wb_source`, not a `CDispatch` owned by another session.

---

## Legacy text import wizard (`xlcom.legacy`)

Sources: [`legacy/import_wizard.py`](../src/noxl/engines/xlcom/legacy/import_wizard.py), [`legacy/types.py`](../src/noxl/engines/xlcom/legacy/types.py).

Imports a delimited text file through Excel's legacy `Worksheet.QueryTables` text import wizard and saves one or more `.xlsx` copies.

```python
def text_import(
    src: fs.StrPath,
    /,
    *outpath: fs.StrPath,
    delimiter: Literal["\t", ";", ",", " "] = "\t",
    qualifier: int = vba.xlTextQualifierNone,
    encoding: int = vba.xlUTF8,
    overwrite: bool = True,
) -> list[Path]
```

Also re-exported as `noxl.engines.xlcom.legacy_text_import`.

Behavior:

1. If `overwrite=False` and any `outpath` already exists, raises `FileExistsError` (wrapped in `RuntimeError`).
2. Starts an `ExcelSession`, infers column count via `pyqi.Csv.get_header_length(src, delimiter=delimiter)`, creates a blank workbook, adds a `QueryTable` with connection `f"TEXT;{src}"` at `A1` and every column set to `xlGeneralFormat`, calls `qt.Refresh(False)`, waits for `qt.Refreshing`, then deletes the `QueryTable`.
3. For each `outpath`, ensures `p.parent` exists, checks writability via `pyqi.fs.is_writable_dir(p.parent)`, unlinks any existing file, saves via `wb.SaveAs(Filename=str(p), FileFormat=xlOpenXMLWorkbook)`, sleeps `1s`, and appends `p` to the returned `list[Path]`.
4. Closes the temporary workbook with `SaveChanges=False`.

Supporting exports in `xlcom.legacy`:

- `ConnectionSource(String.BaseEnum)` — `TEXT = "TEXT"`.
- `get_text_import_attrs(column_types: tuple[int, ...], field_names=True, row_numbers=False, refresh_style=vba.xlInsertDeleteCells, encoding=vba.xlUTF8, parse_type=vba.xlDelimited, text_qualifier=vba.xlTextQualifierNone, delimiter="\t") -> TextImportAttributesDict`.
- `delimiter_attrs(delimiter: Literal["\t", ";", ",", " "] = "\t", /) -> ExcelDelimiterAttributesDict` — raises `ValueError` for unsupported delimiters.
- `safe_setattr(obj: CDispatch, key: str, value: Any, /) -> None` — wraps `setattr` errors in `RuntimeError`.
- `TextImportAttributesDict` and `ExcelDelimiterAttributesDict` (`TypedDict`s in `legacy/types.py`).

```python
from noxl.engines import xlcom

written = xlcom.legacy_text_import(
    r"C:\exports\sap_dump.tsv",
    r"C:\exports\sap_dump.xlsx",
    delimiter="\t",
    overwrite=True,
)
```
