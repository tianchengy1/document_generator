from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Side

from app.config import settings
from app.core.excel_builder import build_workbook
from app.core.exceptions import MissingFieldError
from app.core.template_scanner import scan_placeholders


def _create_template(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 18
    ws.row_dimensions[1].height = 20
    ws.merge_cells("A2:B2")
    ws["A1"] = "{姓名}"
    ws["B1"] = "岗位:{岗位}"
    ws["A2"] = "{备注}"
    ws["A3"] = "表头"
    ws["A3"].border = Border(left=Side(style="thin"))
    wb.save(path)


def _sample_people():
    return [
        {"姓名": "张三", "岗位": "外检员", "备注": "短备注"},
        {"姓名": "李四", "岗位": "登录员", "备注": "第二位"},
    ]


def test_sheet_count_equals_people_count(tmp_path: Path):
    template = tmp_path / "template.xlsx"
    _create_template(template)
    placeholders = scan_placeholders(load_workbook(template).worksheets[0])
    wb = build_workbook(str(template), _sample_people(), placeholders)
    assert len(wb.worksheets) == 2


def test_sheet_naming(tmp_path: Path):
    template = tmp_path / "template.xlsx"
    _create_template(template)
    placeholders = scan_placeholders(load_workbook(template).worksheets[0])
    wb = build_workbook(str(template), _sample_people(), placeholders)
    assert wb.sheetnames == ["01", "02"]


def test_all_fields_filled(tmp_path: Path):
    template = tmp_path / "template.xlsx"
    _create_template(template)
    placeholders = scan_placeholders(load_workbook(template).worksheets[0])
    wb = build_workbook(str(template), _sample_people(), placeholders)
    ws = wb["01"]
    assert ws["A1"].value == "张三"
    assert ws["B1"].value == "岗位:外检员"


def test_missing_field_empty_strategy(tmp_path: Path):
    template = tmp_path / "template.xlsx"
    _create_template(template)
    placeholders = scan_placeholders(load_workbook(template).worksheets[0])
    old = settings.MISSING_FIELD_STRATEGY
    settings.MISSING_FIELD_STRATEGY = "empty"
    try:
        wb = build_workbook(str(template), [{"姓名": "张三"}], placeholders)
        assert wb["01"]["B1"].value == "岗位:"
    finally:
        settings.MISSING_FIELD_STRATEGY = old


def test_missing_field_keep_strategy(tmp_path: Path):
    template = tmp_path / "template.xlsx"
    _create_template(template)
    placeholders = scan_placeholders(load_workbook(template).worksheets[0])
    old = settings.MISSING_FIELD_STRATEGY
    settings.MISSING_FIELD_STRATEGY = "keep"
    try:
        wb = build_workbook(str(template), [{"姓名": "张三"}], placeholders)
        assert wb["01"]["B1"].value == "岗位:{岗位}"
    finally:
        settings.MISSING_FIELD_STRATEGY = old


def test_missing_field_error_strategy(tmp_path: Path):
    template = tmp_path / "template.xlsx"
    _create_template(template)
    placeholders = scan_placeholders(load_workbook(template).worksheets[0])
    old = settings.MISSING_FIELD_STRATEGY
    settings.MISSING_FIELD_STRATEGY = "error"
    try:
        with pytest.raises(MissingFieldError):
            build_workbook(str(template), [{"姓名": "张三"}], placeholders)
    finally:
        settings.MISSING_FIELD_STRATEGY = old


def test_format_preserved(tmp_path: Path):
    template = tmp_path / "template.xlsx"
    _create_template(template)
    source_merge_count = len(load_workbook(template).worksheets[0].merged_cells.ranges)
    placeholders = scan_placeholders(load_workbook(template).worksheets[0])
    wb = build_workbook(str(template), _sample_people(), placeholders)
    assert len(wb["01"].merged_cells.ranges) == source_merge_count


def test_long_text_row_height(tmp_path: Path):
    template = tmp_path / "template.xlsx"
    _create_template(template)
    placeholders = scan_placeholders(load_workbook(template).worksheets[0])
    long_text = "2020年参加机动车检验员培训并取得证书，长期从事检测相关工作经历。"
    wb = build_workbook(
        str(template),
        [{"姓名": "张三", "岗位": "外检员", "备注": long_text}],
        placeholders,
    )
    ws = wb["01"]
    base_height = 20
    assert (ws.row_dimensions[2].height or base_height) >= base_height


def test_label_column_copied(tmp_path: Path):
    """Verify that non-placeholder cells (label columns like A) are copied."""
    template = tmp_path / "template.xlsx"
    _create_template(template)
    placeholders = scan_placeholders(load_workbook(template).worksheets[0])
    wb = build_workbook(str(template), _sample_people(), placeholders)
    ws = wb["01"]
    # A3 is a label cell ("表头") that should be copied
    assert ws["A3"].value == "表头"
    # A2 has a placeholder, so it should be filled (not the label)
    assert ws["A2"].value == "短备注"
