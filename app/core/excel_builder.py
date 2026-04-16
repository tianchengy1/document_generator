import copy
import math
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import Cell
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from app.config import settings
from app.core.exceptions import MissingFieldError, TemplateNotFoundError
from app.core.template_scanner import PlaceholderCell


def build_workbook(
    template_path: str,
    people: list[dict[str, str]],
    placeholders: list[PlaceholderCell],
) -> Workbook:
    template_file = Path(template_path)
    if not template_file.exists():
        raise TemplateNotFoundError(f"模板文件不存在: {template_path}")

    template_wb = load_workbook(template_file, data_only=True)
    template_sheet = template_wb.worksheets[0]

    output_wb = Workbook()
    output_wb.remove(output_wb.active)

    for idx, person in enumerate(people, start=1):
        target_sheet = output_wb.create_sheet(title=f"{idx:02d}")
        copy_sheet_format(template_sheet, target_sheet)
        fill_placeholders(target_sheet, person, placeholders)
        target_sheet.page_setup.paperSize = target_sheet.PAPERSIZE_A4
        target_sheet.page_setup.orientation = target_sheet.ORIENTATION_PORTRAIT
        target_sheet.page_setup.fitToPage = True
        target_sheet.page_setup.fitToWidth = 1
        target_sheet.page_setup.fitToHeight = 1
        target_sheet.print_area = get_print_area(target_sheet)

    return output_wb


def copy_sheet_format(source: Worksheet, target: Worksheet) -> None:
    for col_key, dimension in source.column_dimensions.items():
        target.column_dimensions[col_key].width = dimension.width

    for row_key, dimension in source.row_dimensions.items():
        target.row_dimensions[row_key].height = dimension.height

    for merge_range in source.merged_cells.ranges:
        target.merge_cells(str(merge_range))

    for row in source.iter_rows(
        min_row=1, max_row=source.max_row, min_col=1, max_col=source.max_column
    ):
        for source_cell in row:
            target_cell = target.cell(row=source_cell.row, column=source_cell.column)
            _copy_cell_style(source_cell, target_cell)
            # Also copy the cell value (needed for label columns like A)
            if source_cell.value is not None:
                target_cell.value = source_cell.value


def _copy_cell_style(source_cell: Cell, target_cell: Cell) -> None:
    target_cell.font = copy.copy(source_cell.font)
    target_cell.border = copy.copy(source_cell.border)
    target_cell.fill = copy.copy(source_cell.fill)
    target_cell.alignment = copy.copy(source_cell.alignment)
    target_cell.number_format = source_cell.number_format


def fill_placeholders(
    sheet: Worksheet,
    person: dict[str, str],
    placeholders: list[PlaceholderCell],
) -> None:
    grouped: dict[tuple[int, int], list[PlaceholderCell]] = defaultdict(list)
    for p in placeholders:
        grouped[(p.row, p.col)].append(p)

    missing_fields: set[str] = set()
    strategy = settings.MISSING_FIELD_STRATEGY
    for (row, col), items in grouped.items():
        value = items[0].original_value
        for item in items:
            field_name = item.field_name.strip()
            if field_name in person:
                replacement = str(person[field_name])
            else:
                missing_fields.add(field_name)
                if strategy == "keep":
                    replacement = f"{{{field_name}}}"
                elif strategy == "error":
                    continue
                else:
                    replacement = ""

            value = value.replace(f"{{{field_name}}}", replacement)

        if strategy == "error" and missing_fields:
            raise MissingFieldError(sorted(missing_fields))

        cell = sheet.cell(row=row, column=col)
        cell.value = value

        if len(value) > 20:
            current_height = sheet.row_dimensions[row].height or 15
            width = _effective_width_for_cell(sheet, row, col)
            sheet.row_dimensions[row].height = estimate_row_height(
                text=value, col_width=width, base_height=current_height
            )


def _effective_width_for_cell(sheet: Worksheet, row: int, col: int) -> float:
    merge_range_str = None
    for merged in sheet.merged_cells.ranges:
        if merged.min_row <= row <= merged.max_row and merged.min_col <= col <= merged.max_col:
            merge_range_str = merged
            break

    if merge_range_str is None:
        return _column_width(sheet, col)

    total = 0.0
    for col_idx in range(merge_range_str.min_col, merge_range_str.max_col + 1):
        total += _column_width(sheet, col_idx)
    return total


def _column_width(sheet: Worksheet, col: int) -> float:
    letter = get_column_letter(col)
    return sheet.column_dimensions[letter].width or 8.43


def estimate_row_height(text: str, col_width: float, base_height: float) -> float:
    if col_width <= 0:
        col_width = 8.43

    effective_width = 0
    for ch in text:
        effective_width += 2 if _is_chinese(ch) else 1
    line_count = max(1, math.ceil(effective_width / col_width))
    estimated = line_count * 15
    return max(base_height, estimated)


def _is_chinese(ch: str) -> bool:
    return "\u4e00" <= ch <= "\u9fff"


def get_print_area(sheet: Worksheet) -> str:
    min_row = None
    max_row = 1
    min_col = None
    max_col = 1

    for row in sheet.iter_rows(
        min_row=1, max_row=sheet.max_row, min_col=1, max_col=sheet.max_column
    ):
        for cell in row:
            has_value = cell.value not in (None, "")
            border = cell.border
            has_border = bool(
                border
                and (
                    border.left.style
                    or border.right.style
                    or border.top.style
                    or border.bottom.style
                    or border.diagonal.style
                )
            )
            if not has_value and not has_border:
                continue
            if min_row is None or cell.row < min_row:
                min_row = cell.row
            if min_col is None or cell.col_idx < min_col:
                min_col = cell.col_idx
            max_row = max(max_row, cell.row)
            max_col = max(max_col, cell.col_idx)

    if min_row is None or min_col is None:
        return "A1:A1"

    return (
        f"{get_column_letter(min_col)}{min_row}:"
        f"{get_column_letter(max_col)}{max_row}"
    )
