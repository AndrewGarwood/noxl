# noxl documentation

`noxl` is a Python library (`>=3.11`) for reading, writing, and automating Excel workbooks through shared models/constants and two explicit execution engines:

- **`noxl.engines.pyxl`** — pure-Python `.xlsx`/`.xlsm` file I/O built on `openpyxl`, with explicit session ownership (`PyxlSession`).
- **`noxl.engines.xlcom`** — Windows desktop Excel automation built on `pywin32` COM (`ExcelSession`), covering bulk range I/O, workbook recalculation, PivotTables/Slicers, named ranges, and legacy text import.

These guides document the current source accurately, including known caveats and incomplete features.

---

## Choosing an engine

| Need | Engine | Requirements & trade-offs |
| --- | --- | --- |
| Read sheet metadata, detect headers, count rows, extract key/value mapped tables, read/write cell values in `.xlsx` without Excel | [`noxl.engines.pyxl`](pyxl.md) | Pure Python (`openpyxl>=3.1.5`); no Excel process or COM required. Does **not** recalculate formulas, refresh external queries, or create PivotTables/Slicers. |
| Fast bulk 2D `Range.Value` writes into formatted templates, PivotTables & Slicers, `RefreshAll` / async query waiting, sheet copy/move across workbooks, COM add-ins, named-range evaluation, delimited text import via `QueryTables` | [`noxl.engines.xlcom`](xlcom.md) | Requires **Windows**, a local **Microsoft Excel** desktop installation, `pywin32>=312`, and STA COM thread discipline (`ExcelSession` launches an isolated `EXCEL.EXE` via `DispatchEx` and terminates it on exit). |

> **Dependency note (`xlsxwriter`):** `xlsxwriter>=3.2.9` is listed in [`pyproject.toml`](../pyproject.toml), but no module in [`src/noxl/`](../src/noxl/) currently imports or uses `xlsxwriter`.

---

## Installation (`uv` local editable sources)

`noxl` requires Python `>=3.11` and depends on sibling local packages `lute` and `pyqi`, plus `openpyxl>=3.1.5`, `xlsxwriter>=3.2.9`, and `pywin32>=312` (`psutil` is also imported directly by `noxl.engines.xlcom.session` and resolved transitively via `pyqi`).

In a consuming project using `uv` with sibling checkouts (`../noxl`, `../pyqi`, `../lute`), declare all three editable local sources in `pyproject.toml`:

```toml
[project]
name = "my-project"
version = "0.1.0"
requires-python = ">=3.11"
dependencies = [
    "noxl",
]

[tool.uv.sources]
noxl = { path = "../noxl", editable = true }
pyqi = { path = "../pyqi", editable = true }
lute = { path = "../lute", editable = true }
```

Then install/sync the environment:

```powershell
uv sync
```

Adjust the relative paths in `[tool.uv.sources]` if your project sits at a different directory depth from `noxl`, `pyqi`, and `lute`.

---

## Top-level import surface

Source: [`src/noxl/__init__.py`](../src/noxl/__init__.py)

`noxl/__init__.py` executes:

```python
from .types import *      # also re-exports everything from noxl.models
from .engines import *    # exposes engine submodules: pyxl, xlcom
from .constants import *  # exposes EXCEL_EPOCH, DEFAULT_EXE, formatting, vba, and all xl* constants
from .utils import *      # exposes get_resolved_sheetname
```

| What you want | Available at top-level `noxl`? | Exact import |
| --- | --- | --- |
| Types & exceptions (`CalculationState`, `LayoutForm`, `ExcelSortOrder`, `ExcelSortOptions`, `ExcelAggregation`, `FunctionMeta`, `ExcelSaveTimeoutError`, `ExcelAutomationError`, `EXCEL_CVERR_VALUES`, `is_excel_error_value`) | Yes | `from noxl import ExcelAggregation, CalculationState` |
| Models (`CellAddress`, `CellValue`, `HeaderIndex`, `SheetRange`, `SheetCopyRequest`, `MappedDataSearchOptions`, `MappedData`, `WorkbookSource`, `normalize_cell_value`, `is_empty_cell_value`, etc.) | Yes | `from noxl import CellAddress, HeaderIndex` or `from noxl.models import ...` |
| Constants (`EXCEL_EPOCH`, `DEFAULT_EXE`, `CellFormat`, `DEFAULT_HEADER_FORMAT`, `ACCOUNTING_FORMAT_PROPERTIES`, `xlSum`, `xlOpenXMLWorkbook`, etc., plus `vba` and `formatting` submodules) | Yes | `from noxl import CellFormat, EXCEL_EPOCH, vba` or `from noxl.constants import ...` |
| Utilities (`get_resolved_sheetname`) | Yes | `from noxl import get_resolved_sheetname` |
| Engine submodules (`pyxl`, `xlcom`) | Submodule names only | `from noxl import pyxl, xlcom` or `from noxl.engines import pyxl, xlcom` |
| Engine classes & functions (`PyxlSession`, `read_rows`, `read_mapped_data`, `ExcelSession`, `pivot`, `legacy_text_import`, etc.) | **No** (engine-namespaced) | `from noxl.engines.pyxl import PyxlSession, read_rows` / `from noxl.engines.xlcom import ExcelSession, pivot` |
| Pyxl write helpers (`delete_rows`, `clear_range`, `write_rows`) | **No** (submodule-only) | `from noxl.engines.pyxl.worksheet import write` |
| `PyxlWorkbook`, `PyxlTable`, `WriteOnlyWorksheet` | **Yes** (`pyxl` and `pyxl.types`) | `from noxl.engines.pyxl import PyxlWorkbook` |

> **CLI entry point note:** [`pyproject.toml`](../pyproject.toml) declares `[project.scripts] noxl = "noxl:main"`, but [`src/noxl/__init__.py`](../src/noxl/__init__.py) does not currently define `main`.

---

## Guides

- [Models, Types, Constants, and Utilities](models-and-constants.md) — `noxl.types`, `noxl.models`, `noxl.constants`, and `noxl.utils`
- [`noxl.engines.pyxl` (openpyxl Engine)](pyxl.md) — `PyxlSession`, workbook/worksheet reading, row counting, `read_mapped_data`, and `worksheet.write`
- [`noxl.engines.xlcom` (Windows Excel COM Engine)](xlcom.md) — `ExcelSession`, COM cleanup/save watchdog, workbook/worksheet I/O, PivotTables/Slicers, and legacy text import

## Architecture Decision Records

- [ADR 0001: Explicit ownership and scoped cleanup of pyxl workbooks](adr/0001-pyxl-workbook-ownership.md) — Accepted & implemented; defines `PyxlSession` ownership vs. borrowing rules and cleanup error policy.

---

## Testing

From the `noxl` package root:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

Currently, the test suite consists of [`tests/test_pyxl_ownership.py`](../tests/test_pyxl_ownership.py), covering:

- `SessionTests` (7 tests) — `PyxlSession` single-use guards, reverse-order close, independent duplicate-path opens, failed-load unwind, cleanup error aggregation (`ExceptionGroup` vs. body-exception preservation), and no implicit save.
- `HelperOwnershipTests` (5 tests) — path-owned vs. borrowed workbook/worksheet cleanup, `read_rows(..., values_only=False)` live-cell path rejection, `read_mapped_data` cleanup, and raw resolver contracts.
- `RowCountTests` (4 tests) — `get_row_count` contiguous scanning, `use_max_row`, custom predicates, and pre-load validation.

No automated tests currently exist for `noxl.models`, `noxl.constants`, `noxl.utils`, `noxl.engines.pyxl.worksheet.write`, or `noxl.engines.xlcom`. All 16 tests in [`tests/test_pyxl_ownership.py`](../tests/test_pyxl_ownership.py) pass.
