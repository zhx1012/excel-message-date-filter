import io
import unittest
from datetime import date, datetime

from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel

from excel_processor import (
    ExcelProcessingError,
    WorkbookData,
    SheetData,
    filter_workbook,
    inspect_workbook,
    parse_record_date,
    parse_record_datetime,
    _validate_dimensions,
)


class ExcelProcessorTests(unittest.TestCase):
    def test_filter_includes_both_boundary_dates(self) -> None:
        workbook = WorkbookData(
            sheets=[
                SheetData(
                    "留言",
                    [
                        ["留言日期", "留言内容"],
                        [datetime(2024, 12, 1, 23, 45), "第一天"],
                        [datetime(2024, 12, 7, 0, 5), "最后一天"],
                        [datetime(2024, 11, 30, 23, 59), "范围外"],
                        ["待确认", "日期无效"],
                    ],
                )
            ]
        )

        output_bytes, summary = filter_workbook(
            workbook,
            [{"sheet_index": 0, "header_row": 1, "date_column_index": 0}],
            date(2024, 12, 1),
            date(2024, 12, 7),
        )

        self.assertEqual(summary["record_count"], 2)
        self.assertEqual(summary["unreadable_dates"], 1)
        output = load_workbook(io.BytesIO(output_bytes), data_only=False)
        rows = list(output.active.iter_rows(values_only=True))
        self.assertEqual(rows[1:], [(datetime(2024, 12, 1, 23, 45), "第一天"), (datetime(2024, 12, 7, 0, 5), "最后一天")])

    def test_inspection_detects_a_date_column_after_title_rows(self) -> None:
        workbook = WorkbookData(
            sheets=[
                SheetData(
                    "留言明细",
                    [
                        ["留言导出"],
                        ["提交时间", "留言内容"],
                        [datetime(2024, 12, 1, 9, 30), "你好"],
                    ],
                )
            ]
        )

        inspected = inspect_workbook(workbook)

        self.assertEqual(inspected[0]["default_header_row"], 2)
        self.assertEqual(inspected[0]["default_date_column_index"], 0)
        self.assertTrue(inspected[0]["include_by_default"])

    def test_filter_uses_exact_start_and_end_times(self) -> None:
        workbook = WorkbookData(
            sheets=[
                SheetData(
                    "留言",
                    [
                        ["留言时间", "留言内容"],
                        ["2024-12-01 09:59:59", "开始前一秒"],
                        ["2024-12-01 10:00:00", "开始时刻"],
                        ["2024-12-01 11:30:00", "结束时刻"],
                        ["2024-12-01 11:30:01", "结束后一秒"],
                    ],
                )
            ]
        )

        output_bytes, summary = filter_workbook(
            workbook,
            [{"sheet_index": 0, "header_row": 1, "date_column_index": 0}],
            datetime(2024, 12, 1, 10, 0, 0),
            datetime(2024, 12, 1, 11, 30, 0),
        )

        self.assertEqual(summary["record_count"], 2)
        output = load_workbook(io.BytesIO(output_bytes), data_only=False)
        rows = list(output.active.iter_rows(values_only=True))
        self.assertEqual(
            [row[1] for row in rows[1:]],
            ["开始时刻", "结束时刻"],
        )

    def test_formula_like_message_is_written_as_text(self) -> None:
        message = '=HYPERLINK("https://example.invalid","打开")'
        workbook = WorkbookData(
            sheets=[
                SheetData(
                    "留言",
                    [["日期", "留言内容"], [date(2024, 12, 2), message]],
                )
            ]
        )

        output_bytes, _ = filter_workbook(
            workbook,
            [{"sheet_index": 0, "header_row": 1, "date_column_index": 0}],
            date(2024, 12, 1),
            date(2024, 12, 7),
        )

        output = load_workbook(io.BytesIO(output_bytes), data_only=False)
        message_cell = output.active.cell(row=2, column=2)
        self.assertEqual(message_cell.data_type, "s")
        self.assertEqual(message_cell.value, message)

    def test_date_parser_supports_chinese_text_and_excel_serials(self) -> None:
        expected = date(2024, 12, 7)
        excel_serial = to_excel(datetime(2024, 12, 7, 8, 30))

        self.assertEqual(parse_record_date("2024年12月7日 08:30"), expected)
        self.assertEqual(parse_record_date(excel_serial), expected)

    def test_datetime_parser_preserves_time_precision(self) -> None:
        expected = datetime(2024, 12, 7, 8, 30, 45)
        excel_serial = to_excel(expected)

        self.assertEqual(parse_record_datetime("2024年12月7日 08:30:45"), expected)
        self.assertEqual(parse_record_datetime(excel_serial), expected)

    def test_rejects_extremely_large_sheet_data_regions(self) -> None:
        with self.assertRaises(ExcelProcessingError):
            _validate_dimensions("过大工作表", 100_000, 256)


if __name__ == "__main__":
    unittest.main()
