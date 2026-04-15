import re
from dataclasses import dataclass

from openpyxl.worksheet.worksheet import Worksheet

from app.config import settings


@dataclass
class PlaceholderCell:
    field_name: str
    row: int
    col: int
    original_value: str
    is_merged: bool
    merge_range: str | None


def get_merge_range_for_cell(sheet: Worksheet, row: int, col: int) -> str | None:
    for merge_range in sheet.merged_cells.ranges:
        if (
            merge_range.min_row <= row <= merge_range.max_row
            and merge_range.min_col <= col <= merge_range.max_col
        ):
            return str(merge_range)
    return None


def scan_placeholders(sheet: Worksheet) -> list[PlaceholderCell]:
    placeholders: list[PlaceholderCell] = []
    pattern = re.compile(settings.PLACEHOLDER_PATTERN)
    max_row = min(settings.SCAN_MAX_ROW, sheet.max_row)
    max_col = min(settings.SCAN_MAX_COL, sheet.max_column)

    for row in range(1, max_row + 1):
        for col in range(1, max_col + 1):
            cell = sheet.cell(row=row, column=col)
            if not isinstance(cell.value, str):
                continue

            matches = pattern.findall(cell.value)
            if not matches:
                continue

            merge_range = get_merge_range_for_cell(sheet, row, col)
            for field_name in matches:
                placeholders.append(
                    PlaceholderCell(
                        field_name=field_name.strip(),
                        row=row,
                        col=col,
                        original_value=cell.value,
                        is_merged=merge_range is not None,
                        merge_range=merge_range,
                    )
                )

    return placeholders
