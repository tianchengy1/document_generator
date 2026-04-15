import logging
import os
import shutil
import subprocess
import tempfile
from pathlib import Path

from filelock import FileLock
from pypdf import PdfReader

from app.config import settings
from app.core.exceptions import (
    LibreOfficeNotFoundError,
    PdfExportError,
    PdfExportTimeoutError,
)

logger = logging.getLogger(__name__)


def find_libreoffice() -> str:
    env_path = os.getenv("LIBREOFFICE_PATH") or settings.LIBREOFFICE_PATH
    if env_path:
        path = Path(env_path)
        if path.exists():
            return str(path.resolve())

    candidates = [
        "/usr/bin/soffice",
        "/usr/local/bin/soffice",
        "/opt/libreoffice/program/soffice",
        "C:/Program Files/LibreOffice/program/soffice.exe",
        "C:/Program Files (x86)/LibreOffice/program/soffice.exe",
    ]
    for candidate in candidates:
        c = Path(candidate)
        if c.exists():
            return str(c.resolve())

    which_result = shutil.which("soffice")
    if which_result:
        return str(Path(which_result).resolve())

    raise LibreOfficeNotFoundError(
        "未找到 LibreOffice。"
        " Linux: sudo apt-get install libreoffice;"
        " Mac: brew install --cask libreoffice;"
        " Windows: https://www.libreoffice.org/download/download-libreoffice/"
    )


def export_to_pdf(excel_path: str, output_dir: str) -> str:
    excel_file = Path(excel_path).resolve()
    output_path = Path(output_dir).resolve()
    output_path.mkdir(parents=True, exist_ok=True)

    soffice_path = find_libreoffice()
    lock_dir = Path(tempfile.gettempdir())
    lock_file = lock_dir / "soffice.lock"
    lock_timeout = settings.PDF_TIMEOUT_SECONDS + 30

    cmd = [
        soffice_path,
        "--headless",
        "--convert-to",
        "pdf",
        "--outdir",
        str(output_path),
        str(excel_file),
    ]

    with FileLock(str(lock_file), timeout=lock_timeout):
        try:
            result = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                timeout=settings.PDF_TIMEOUT_SECONDS,
                check=False,
            )
        except subprocess.TimeoutExpired as exc:
            raise PdfExportTimeoutError("PDF 导出超时") from exc

    if result.returncode != 0:
        raise PdfExportError(f"PDF 导出失败: {result.stderr.strip()}")

    pdf_path = output_path / f"{excel_file.stem}.pdf"
    if not pdf_path.exists():
        raise PdfExportError(f"PDF 文件未生成: {pdf_path}")

    expected_pages = 1
    try:
        from openpyxl import load_workbook

        wb = load_workbook(excel_file)
        expected_pages = len(wb.worksheets)
    except Exception:
        logger.warning("读取工作簿页数失败，跳过精确页数预估", exc_info=True)

    verify_pdf_pages(str(pdf_path), expected_pages)
    return str(pdf_path)


def verify_pdf_pages(pdf_path: str, expected_pages: int) -> bool:
    reader = PdfReader(pdf_path)
    actual = len(reader.pages)
    matched = actual == expected_pages
    if not matched:
        logger.warning(
            "PDF 页数不匹配，expected=%s, actual=%s, path=%s",
            expected_pages,
            actual,
            pdf_path,
        )
    return matched
