from pathlib import Path

from pydantic import BaseModel, Field, field_validator


class GenerateRequest(BaseModel):
    template_path: str = Field(..., description="模板文件路径（相对项目根目录）")
    output_dir: str = Field(default="outputs/", description="输出目录")
    output_filename: str = Field(..., description="输出文件名，不含扩展名")
    people: list[dict[str, str]] = Field(..., min_length=1, description="人员数据列表")

    @field_validator("template_path")
    @classmethod
    def template_must_exist(cls, v: str) -> str:
        if not Path(v).exists():
            raise ValueError(f"模板文件不存在: {v}")
        return v

    @field_validator("output_filename")
    @classmethod
    def filename_must_be_valid(cls, v: str) -> str:
        invalid_chars = r'\/:*?"<>|'
        if any(c in v for c in invalid_chars):
            raise ValueError(f"文件名包含非法字符: {v}")
        return v


class GenerateResponse(BaseModel):
    success: bool
    excel_path: str | None = None
    pdf_path: str | None = None
    total_sheets: int | None = None
    missing_fields: list[str] | None = None
    error: str | None = None
    detail: str | None = None
