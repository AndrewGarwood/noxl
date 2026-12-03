"""
*`@file`* `engines/xlcom/utils`
"""

from lute import LogMsg, annotate
from .types import (ComWorkbookSource)
from .session import (ExcelSession)



def refresh_all(wb_source: ComWorkbookSource, /, *, save: bool = True) -> None:
    """Open `wb_source` in an `ExcelSession`, run `wb.RefreshAll()`, wait for completion, and save when `save=True`."""
    try:
        with ExcelSession() as xl:
            wb = xl.resolve_wb_source(wb_source)
            wb.RefreshAll()
            xl.wait_for_async_query_complete()
            if save and not xl.is_readonly_workbook(wb):
                xl.save_workbook(wb)
    except Exception as e:
        raise RuntimeError(LogMsg.err(
            e, 
            wb_source=annotate(wb_source),
            save=save,
        )) from e

__all__ = ["refresh_all"]