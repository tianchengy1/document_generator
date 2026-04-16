import io
import logging
import zipfile
from pathlib import Path

from fastapi import APIRouter, HTTPException
from fastapi.responses import StreamingResponse
from openpyxl import load_workbook

from app.core.excel_builder import build_workbook
from app.core.exceptions import (
    LibreOfficeNotFoundError,
    MissingFieldError,
    PdfExportError,
    PdfExportTimeoutError,
    TemplateNotFoundError,
)
from app.core.pdf_exporter import export_to_pdf
from app.core.template_scanner import scan_placeholders
from app.models.schemas import GenerateRequest

router = APIRouter()
logger = logging.getLogger(__name__)


@router.post("/generate")
async def generate_documents(request: GenerateRequest) -> StreamingResponse:
    try:
        template_path = Path(request.template_path)
        if not template_path.exists():
            raise TemplateNotFoundError(f"模板文件不存在: {template_path}")

        output_dir = Path(request.output_dir)
        output_dir.mkdir(parents=True, exist_ok=True)

        template_wb = load_workbook(template_path)
        placeholders = scan_placeholders(template_wb.worksheets[0])
        
        # 记录扫描到的占位符信息，便于调试
        field_names = list(set(p.field_name for p in placeholders))
        logger.info(f"扫描到 {len(placeholders)} 个占位符，字段: {field_names}")
        logger.info(f"人员数据包含字段: {list(request.people[0].keys()) if request.people else []}")

        workbook = build_workbook(
            template_path=str(template_path),
            people=request.people,
            placeholders=placeholders,
        )

        excel_path = output_dir / f"{request.output_filename}.xlsx"
        workbook.save(excel_path)
        pdf_path = Path(export_to_pdf(str(excel_path), str(output_dir)))

        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.write(excel_path, arcname=excel_path.name)
            zf.write(pdf_path, arcname=pdf_path.name)
        zip_buffer.seek(0)

        return StreamingResponse(
            zip_buffer,
            media_type="application/zip",
            headers={"Content-Disposition": f'attachment; filename="{request.output_filename}.zip"'},
        )
    except TemplateNotFoundError as exc:
        raise HTTPException(
            status_code=400,
            detail={"code": 400, "error": "模板文件不存在", "detail": str(exc)},
        ) from exc
    except MissingFieldError as exc:
        raise HTTPException(
            status_code=400,
            detail={
                "code": 400,
                "error": "缺少字段",
                "detail": str(exc),
                "missing_fields": exc.missing_fields,
            },
        ) from exc
    except LibreOfficeNotFoundError as exc:
        raise HTTPException(
            status_code=500,
            detail={"code": 500, "error": "LibreOffice 未找到", "detail": str(exc)},
        ) from exc
    except PdfExportTimeoutError as exc:
        raise HTTPException(
            status_code=504,
            detail={"code": 504, "error": "PDF 导出超时", "detail": str(exc)},
        ) from exc
    except PdfExportError as exc:
        raise HTTPException(
            status_code=500,
            detail={"code": 500, "error": "PDF 导出失败", "detail": str(exc)},
        ) from exc
    except Exception as exc:
        raise HTTPException(
            status_code=500,
            detail={"code": 500, "error": "未知错误", "detail": str(exc)},
        ) from exc
