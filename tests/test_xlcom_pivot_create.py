from __future__ import annotations

from typing import Callable
from unittest import TestCase
from unittest.mock import patch

from noxl.engines.xlcom import pivot
from noxl.engines.xlcom.pivot import table


class PivotCreateTests(TestCase):
    def setUp(self) -> None:
        self.session = self.enterContext(patch.object(table, "ExcelSession"))
        self.xl = self.session.return_value.__enter__.return_value
        self.wb = self.xl.resolve_wb_source.return_value
        self.resolve_sheet = self.enterContext(patch.object(table.workbook, "resolve_dst_sheet"))
        self.sheet = self.resolve_sheet.return_value
        self.sheet.Cells.return_value.Value = None
        self.create_pivot = self.wb.PivotCaches.return_value.Create.return_value.CreatePivotTable
        self.pt = self.create_pivot.return_value
        self.handle_fields = self.enterContext(patch.object(table, "_handle_fields"))
        self.handle_slicers = self.enterContext(patch.object(table, "_handle_slicers"))
        self.enterContext(patch.object(table, "time"))
        self.src = pivot.TableSource(tablename="Data")

    def test_positional_options(self) -> None:
        options = pivot.CreateOptions("input.xlsx", self.src)
        self.assertIsNone(pivot.create(options))

        self.xl.resolve_wb_source.assert_called_once_with("input.xlsx")
        self.handle_fields.assert_called_once_with(self.pt, options.fields)
        self.xl.save_workbook.assert_called_once_with(self.wb)
        self.xl.close_workbook.assert_called_once_with(self.wb, save_changes=False)

    def test_keyword_defaults(self) -> None:
        fields = pivot.Fields()
        self.assertIsNone(pivot.create(
            wb_source="input.xlsx", src=self.src, dst=pivot.TableDestination(),
            fields=fields, slicers=[]
        ))

        self.assertIs(self.pt.RowGrand, True)
        self.assertIs(self.pt.ColumnGrand, True)
        self.pt.PivotFields.assert_not_called()
        self.handle_fields.assert_called_once_with(self.pt, fields)
        self.handle_slicers.assert_not_called()
        self.xl.save_workbook.assert_called_once_with(self.wb)

    def test_keyword_overrides(self) -> None:
        dst = pivot.TableDestination("Summary", "B4", "SalesPivot", use_existing_sheet=True)
        fields = pivot.Fields(rows="Region")
        slicers = [pivot.SlicerOptions(field="Region")]
        sort = pivot.SortOptions(on="Region", by="Revenue", order=pivot.SortOrder.DSC)

        pivot.create(
            wb_source="input.xlsx", src=self.src, dst=dst, fields=fields, slicers=slicers,
            sort=sort, save_on_close=False, row_grand=False, col_grand=False
        )

        self.resolve_sheet.assert_called_once_with(self.wb, "Summary", True)
        self.sheet.Cells.assert_called_once_with(4, 2)
        self.assertEqual(self.create_pivot.call_args.kwargs["TableName"], "SalesPivot")
        self.assertIs(self.pt.RowGrand, False)
        self.assertIs(self.pt.ColumnGrand, False)
        self.pt.PivotFields.assert_called_once_with("Region")
        self.pt.PivotFields.return_value.AutoSort.assert_called_once_with(sort.order, "Revenue")
        self.handle_fields.assert_called_once_with(self.pt, fields)
        self.handle_slicers.assert_called_once_with(self.wb, self.sheet, self.pt, slicers)
        self.xl.save_workbook.assert_not_called()
        self.xl.close_workbook.assert_called_once_with(self.wb, save_changes=False)

    def test_invalid_call_forms_do_not_open_excel(self) -> None:
        create: Callable[..., None] = pivot.create
        with self.assertRaisesRegex(TypeError, "requires"):
            create(
                wb_source="input.xlsx", src=self.src, dst=pivot.TableDestination(),
                fields=pivot.Fields()
            )
        with self.assertRaisesRegex(TypeError, "does not accept keywords"):
            create(pivot.CreateOptions("input.xlsx", self.src), sort=None)
        self.session.assert_not_called()
