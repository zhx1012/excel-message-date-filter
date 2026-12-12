from __future__ import annotations

import io
import math
import re
from dataclasses import dataclass
from datetime import date, datetime, time
from pathlib import PurePosixPath
from typing import Any, Iterable

import xlrd
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl import load_workbook as load_xlsx_workbook


MAX_ROWS_PER_SHEET = 100_000
MAX_COLUMNS_PER_SHEET = 256
MAX_CELLS_PER_SHEET = 2_000_000
INSPECTION_ROWS = 25
PREVIEW_ROWS = 5


class ExcelProcessingError(ValueError):
    """An input workbook cannot be inspected or filtered safely."""


@dataclass
class SheetData:
    name: str
    rows: list[list[Any]]


@dataclass
class WorkbookData:
    sheets: list[SheetData]


def read_workbook(filename: str, content: bytes) -> WorkbookData:
    """Read supported Excel formats into a small, format-neutral structure."""
    extension = PurePosixPath(filename.replace("\\", "/")).suffix.lower()
    if extension == ".xls":
        return _read_xls(content)
    if extension in {".xlsx", ".xlsm"}:
        return _read_xlsx(content)
    raise ExcelProcessingError("仅支持 .xlsx、.xlsm 和 .xls 格式。")


def inspect_workbook(workbook: WorkbookData) -> list[dict[str, Any]]:
    inspected_sheets: list[dict[str, Any]] = []
    workbook_has_date_column = any(
        option["suggested_date_column_index"] is not None
        for sheet in workbook.sheets
        for option in _header_options(sheet.rows)
    )

    for sheet_index, sheet in enumerate(workbook.sheets):
        options = _header_options(sheet.rows)
        default_option = _choose_default_header(options)
        default_date_column = (
            default_option["suggested_date_column_index"]
            if default_option
            else None
        )
        include_by_default = default_date_column is not None
        if not workbook_has_date_column and sheet_index == 0:
            include_by_default = True

        inspected_sheets.append(
            {
                "sheet_index": sheet_index,
                "sheet_name": sheet.name,
                "header_options": options,
                "default_header_row": (
                    default_option["row_number"] if default_option else None
                ),
                "default_date_column_index": default_date_column,
                "include_by_default": include_by_default,
                "sample_rows": [
                    [_json_value(value) for value in row]
                    for row in sheet.rows[:5]
                ],
            }
        )

    return inspected_sheets


def filter_workbook(
    workbook: WorkbookData,
    selections: list[dict[str, Any]],
    start_date: date | datetime,
    end_date: date | datetime,
) -> tuple[bytes, dict[str, Any]]:
    if not selections:
        raise ExcelProcessingError("请至少选择一个工作表进行筛选。")

    start_boundary = _datetime_boundary(start_date, is_end=False)
    end_boundary = _datetime_boundary(end_date, is_end=True)
    if start_boundary > end_boundary:
        raise ExcelProcessingError("开始时间不能晚于结束时间。")

    output = Workbook()
    output.remove(output.active)
    used_titles: set[str] = set()
    sheet_summaries: list[dict[str, Any]] = []
    total_matches = 0
    total_unreadable_dates = 0

    for selection in selections:
        sheet_index = _validated_index(
            selection.get("sheet_index"), len(workbook.sheets), "工作表"
        )
        source_sheet = workbook.sheets[sheet_index]
        header_row_number = _positive_integer(selection.get("header_row"), "表头行")
        date_column_index = _nonnegative_integer(
            selection.get("date_column_index"), "日期列"
        )

        if header_row_number > len(source_sheet.rows):
            raise ExcelProcessingError(
                f"工作表“{source_sheet.name}”的表头行超出数据范围。"
            )
        if date_column_index >= MAX_COLUMNS_PER_SHEET:
            raise ExcelProcessingError("日期列超出支持的列范围。")

        header_index = header_row_number - 1
        table_rows = source_sheet.rows[header_index:]
        column_count = max((len(row) for row in table_rows), default=0)
        if date_column_index >= column_count:
            raise ExcelProcessingError(
                f"工作表“{source_sheet.name}”中找不到所选的日期列。"
            )

        title = _unique_sheet_title(source_sheet.name, used_titles)
        destination = output.create_sheet(title=title)
        destination.sheet_view.showGridLines = False
        destination.freeze_panes = "A2"
        _append_safe_row(
            destination,
            _padded_row(source_sheet.rows[header_index], column_count),
        )
        _style_header(destination)

        match_count = 0
        unreadable_dates = 0
        preview: list[list[Any]] = []

        for row in source_sheet.rows[header_index + 1 :]:
            if not any(not _is_blank(value) for value in row):
                continue

            raw_date = row[date_column_index] if date_column_index < len(row) else None
            record_datetime = parse_record_datetime(raw_date)
            if record_datetime is None:
                unreadable_dates += 1
                continue
            if not start_boundary <= record_datetime <= end_boundary:
                continue

            padded_row = _padded_row(row, column_count)
            _append_safe_row(destination, padded_row)
            match_count += 1
            if len(preview) < PREVIEW_ROWS:
                preview.append([_json_value(value) for value in padded_row])

        _set_column_widths(destination, column_count)
        if column_count:
            destination.auto_filter.ref = destination.dimensions

        total_matches += match_count
        total_unreadable_dates += unreadable_dates
        sheet_summaries.append(
            {
                "sheet_name": source_sheet.name,
                "output_sheet_name": title,
                "header": [_json_value(value) for value in source_sheet.rows[header_index]],
                "match_count": match_count,
                "unreadable_dates": unreadable_dates,
                "preview_rows": preview,
            }
        )

    buffer = io.BytesIO()
    output.save(buffer)
    return buffer.getvalue(), {
        "record_count": total_matches,
        "unreadable_dates": total_unreadable_dates,
        "sheets": sheet_summaries,
    }


def parse_record_date(value: Any) -> date | None:
    record_datetime = parse_record_datetime(value)
    return record_datetime.date() if record_datetime is not None else None


def parse_record_datetime(value: Any) -> datetime | None:
    if isinstance(value, datetime):
        return value.replace(tzinfo=None)
    if isinstance(value, date):
        return datetime.combine(value, time.min)
    if isinstance(value, bool) or value is None:
        return None

    if isinstance(value, (int, float)):
        if not math.isfinite(value) or not 1 <= value <= 100_000:
            return None
        try:
            converted = from_excel(value)
        except (OverflowError, TypeError, ValueError):
            return None
        if isinstance(converted, datetime):
            return converted
        return None

    original_text = str(value).strip()
    if not original_text:
        return None

    if re.fullmatch(r"\d{8}", original_text):
        try:
            return datetime.strptime(original_text, "%Y%m%d")
        except ValueError:
            return None

    try:
        return datetime.fromisoformat(original_text.replace("Z", "+00:00")).replace(
            tzinfo=None
        )
    except ValueError:
        pass

    text = original_text.replace("年", "-").replace("月", "-").replace("日", "")
    text = text.replace("/", "-")
    if re.match(r"^\d{4}\.\d{1,2}\.\d{1,2}(?:\s|$)", text):
        text = text.replace(".", "-", 2)

    for date_format in (
        "%Y-%m-%d",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%Y-%m-%d %H:%M:%S.%f",
    ):
        try:
            return datetime.strptime(text, date_format)
        except ValueError:
            continue
    return None


def _datetime_boundary(value: date | datetime, is_end: bool) -> datetime:
    if isinstance(value, datetime):
        return value.replace(tzinfo=None)
    boundary_time = time.max if is_end else time.min
    return datetime.combine(value, boundary_time)


def _read_xlsx(content: bytes) -> WorkbookData:
    try:
        workbook = load_xlsx_workbook(
            io.BytesIO(content), read_only=True, data_only=True
        )
    except Exception as error:
        raise ExcelProcessingError(
            "无法读取工作簿，请确认文件未损坏、未加密且格式正确。"
        ) from error

    try:
        sheets: list[SheetData] = []
        for worksheet in workbook.worksheets:
            _validate_dimensions(
                worksheet.title, worksheet.max_row or 0, worksheet.max_column or 0
            )
            rows = [
                _trim_row(list(row))
                for row in worksheet.iter_rows(values_only=True)
            ]
            sheets.append(SheetData(worksheet.title, _trim_rows(rows)))
    finally:
        workbook.close()

    return WorkbookData(sheets)


def _read_xls(content: bytes) -> WorkbookData:
    try:
        workbook = xlrd.open_workbook(file_contents=content, on_demand=False)
    except Exception as error:
        raise ExcelProcessingError(
            "无法读取 .xls 工作簿，请确认文件未损坏或加密。"
        ) from error

    sheets: list[SheetData] = []
    for worksheet in workbook.sheets():
        _validate_dimensions(worksheet.name, worksheet.nrows, worksheet.ncols)
        rows: list[list[Any]] = []
        for row_index in range(worksheet.nrows):
            values: list[Any] = []
            for cell in worksheet.row(row_index):
                if cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        value = xlrd.xldate_as_datetime(cell.value, workbook.datemode)
                    except (OverflowError, ValueError):
                        value = None
                elif cell.ctype in {xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK}:
                    value = None
                elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                    value = bool(cell.value)
                elif cell.ctype == xlrd.XL_CELL_ERROR:
                    value = None
                else:
                    value = cell.value
                values.append(value)
            rows.append(_trim_row(values))
        sheets.append(SheetData(worksheet.name, _trim_rows(rows)))

    return WorkbookData(sheets)


def _header_options(rows: list[list[Any]]) -> list[dict[str, Any]]:
    options: list[dict[str, Any]] = []
    for row_index, row in enumerate(rows[:INSPECTION_ROWS]):
        if not any(not _is_blank(value) for value in row):
            continue

        columns = [
            {
                "column_index": column_index,
                "label": _column_label(value, column_index),
            }
            for column_index, value in enumerate(row)
        ]
        matching_columns = [
            column["column_index"]
            for column, value in zip(columns, row)
            if _is_date_header(value)
        ]
        options.append(
            {
                "row_number": row_index + 1,
                "columns": columns,
                "suggested_date_column_index": (
                    matching_columns[0] if matching_columns else None
                ),
                "nonempty_count": sum(not _is_blank(value) for value in row),
            }
        )
    return options


def _choose_default_header(options: list[dict[str, Any]]) -> dict[str, Any] | None:
    if not options:
        return None
    for option in options:
        if option["suggested_date_column_index"] is not None:
            return option
    return max(options, key=lambda option: (option["nonempty_count"], -option["row_number"]))


def _is_date_header(value: Any) -> bool:
    if value is None:
        return False
    original = str(value).strip()
    spaced_words = re.sub(r"(?<=[a-z0-9])(?=[A-Z])", " ", original)
    english_tokens = set(re.findall(r"[a-z]+", spaced_words.lower()))
    chinese_words = re.sub(r"[\s_\-（）()]+", "", original)
    return (
        any(word in chinese_words for word in ("日期", "时间"))
        or bool(english_tokens.intersection({"date", "time", "datetime", "timestamp"}))
    )


def _column_label(value: Any, index: int) -> str:
    if _is_blank(value):
        return f"第{get_column_letter(index + 1)}列（空表头）"
    text = str(value).replace("\n", " ").strip()
    return text[:80] or f"第{get_column_letter(index + 1)}列"


def _validate_dimensions(sheet_name: str, row_count: int, column_count: int) -> None:
    if row_count > MAX_ROWS_PER_SHEET:
        raise ExcelProcessingError(
            f"工作表“{sheet_name}”超过单表 {MAX_ROWS_PER_SHEET:,} 行的处理上限。"
        )
    if column_count > MAX_COLUMNS_PER_SHEET:
        raise ExcelProcessingError(
            f"工作表“{sheet_name}”超过单表 {MAX_COLUMNS_PER_SHEET} 列的处理上限。"
        )
    if row_count * column_count > MAX_CELLS_PER_SHEET:
        raise ExcelProcessingError(
            f"工作表“{sheet_name}”的数据区域过大，请先删除无关空白行或列。"
        )


def _validated_index(value: Any, length: int, field_name: str) -> int:
    index = _nonnegative_integer(value, field_name)
    if index >= length:
        raise ExcelProcessingError(f"所选{field_name}不存在。")
    return index


def _positive_integer(value: Any, field_name: str) -> int:
    if isinstance(value, bool) or not isinstance(value, int) or value < 1:
        raise ExcelProcessingError(f"{field_name}必须是正整数。")
    return value


def _nonnegative_integer(value: Any, field_name: str) -> int:
    if isinstance(value, bool) or not isinstance(value, int) or value < 0:
        raise ExcelProcessingError(f"{field_name}选择无效。")
    return value


def _unique_sheet_title(name: str, used_titles: set[str]) -> str:
    cleaned = re.sub(r"[\\/*?:\[\]]", "_", name).strip("' ") or "筛选结果"
    base = cleaned[:31]
    candidate = base
    suffix = 2
    while candidate.casefold() in used_titles:
        marker = f"_{suffix}"
        candidate = f"{base[: 31 - len(marker)]}{marker}"
        suffix += 1
    used_titles.add(candidate.casefold())
    return candidate


def _style_header(worksheet: Worksheet) -> None:
    for cell in worksheet[1]:
        cell.font = Font(name="Aptos", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill(fill_type="solid", fgColor="27594C")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    worksheet.row_dimensions[1].height = 30


def _set_column_widths(worksheet: Worksheet, column_count: int) -> None:
    for column_index in range(column_count):
        header = worksheet.cell(row=1, column=column_index + 1).value
        header_text = str(header or "")
        if any(word in header_text for word in ("留言", "内容", "备注", "评论")):
            width = 42
        elif any(word in header_text for word in ("日期", "时间", "date", "time")):
            width = 21
        else:
            width = 18
        worksheet.column_dimensions[get_column_letter(column_index + 1)].width = width


def _append_safe_row(worksheet: Worksheet, values: Iterable[Any]) -> None:
    safe_values = [
        ILLEGAL_CHARACTERS_RE.sub("", value) if isinstance(value, str) else value
        for value in values
    ]
    worksheet.append(safe_values)
    row_number = worksheet.max_row
    for column_number, value in enumerate(safe_values, start=1):
        cell = worksheet.cell(row=row_number, column=column_number)
        if isinstance(value, str):
            cell.data_type = "s"
        cell.alignment = Alignment(vertical="top", wrap_text=True)


def _padded_row(row: list[Any], width: int) -> list[Any]:
    return list(row[:width]) + [None] * max(0, width - len(row))


def _trim_row(row: list[Any]) -> list[Any]:
    while row and _is_blank(row[-1]):
        row.pop()
    return row


def _trim_rows(rows: list[list[Any]]) -> list[list[Any]]:
    while rows and not any(not _is_blank(value) for value in rows[-1]):
        rows.pop()
    return rows


def _is_blank(value: Any) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def _json_value(value: Any) -> Any:
    if isinstance(value, datetime):
        return value.isoformat(sep=" ")
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, float) and not math.isfinite(value):
        return None
    if isinstance(value, (str, int, float, bool)) or value is None:
        if isinstance(value, str) and len(value) > 400:
            return value[:397] + "..."
        return value
    return str(value)
