class TemplateNotFoundError(Exception):
    """模板文件不存在"""


class MissingFieldError(Exception):
    """模板中有占位符但请求数据中缺少对应字段"""

    def __init__(self, missing_fields: list[str]):
        self.missing_fields = missing_fields
        super().__init__(f"缺少字段: {missing_fields}")


class LibreOfficeNotFoundError(Exception):
    """LibreOffice 未安装或路径错误"""


class PdfExportError(Exception):
    """PDF 导出失败"""


class PdfExportTimeoutError(Exception):
    """PDF 导出超时"""
