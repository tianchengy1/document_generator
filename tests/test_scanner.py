from openpyxl import Workbook

from app.core.template_scanner import scan_placeholders


def test_single_placeholder():
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "{姓名}"
    placeholders = scan_placeholders(ws)
    assert len(placeholders) == 1
    p = placeholders[0]
    assert p.field_name == "姓名"
    assert p.row == 1
    assert p.col == 1


def test_multiple_placeholders_in_one_cell():
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "{姓名}/{性别}"
    placeholders = scan_placeholders(ws)
    fields = sorted([p.field_name for p in placeholders])
    assert fields == ["姓名", "性别"]


def test_merged_cell_placeholder():
    wb = Workbook()
    ws = wb.active
    ws.merge_cells("B2:C2")
    ws["B2"] = "{岗位}"
    placeholders = scan_placeholders(ws)
    assert len(placeholders) == 1
    assert placeholders[0].is_merged is True
    assert placeholders[0].merge_range == "B2:C2"


def test_no_placeholder_sheet():
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "固定文本"
    assert scan_placeholders(ws) == []


def test_out_of_range_ignored():
    """Test that placeholders beyond SCAN_MAX_ROW (200) and SCAN_MAX_COL (50) are ignored."""
    wb = Workbook()
    ws = wb.active
    ws.cell(row=201, column=1, value="{越界行}")
    ws.cell(row=1, column=51, value="{越界列}")
    placeholders = scan_placeholders(ws)
    assert placeholders == []


def test_strip_field_name():
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "{ 姓名 }"
    placeholders = scan_placeholders(ws)
    assert len(placeholders) == 1
    assert placeholders[0].field_name == "姓名"
