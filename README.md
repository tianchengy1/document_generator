# Document Generator — 质量记录文件批量生成系统

基于 FastAPI + openpyxl + LibreOffice 的 Excel 批量生成服务。接收人员数据列表，扫描模板占位符，批量填充并生成带格式的 Excel 文件及 PDF，以 zip 流返回。

## 技术栈

| 组件 | 版本 | 用途 |
|------|------|------|
| Python | 3.11+ | 运行环境 |
| FastAPI | >=0.110.0 | Web 框架 |
| openpyxl | >=3.1.2 | Excel 读写 |
| LibreOffice | system | headless PDF 导出 |
| pypdf | >=4.0.0 | PDF 页数校验 |
| Pydantic | >=2.0.0 | 请求验证 |
| filelock | >=3.13.0 | LibreOffice 并发锁 |
| pytest | >=8.0.0 | 单元测试 |

## 目录结构

```
document_generator/
├── app/
│   ├── main.py              # FastAPI 应用入口，注册路由与日志
│   ├── config.py            # 全局配置（占位符模式、扫描范围、缺失字段策略等）
│   ├── api/
│   │   ├── __init__.py
│   │   └── generate.py      # POST /generate 端点
│   ├── core/
│   │   ├── __init__.py
│   │   ├── template_scanner.py  # 扫描模板占位符 → PlaceholderCell 列表
│   │   ├── excel_builder.py     # 复制模板格式 + 填充数据 + 行高自适应
│   │   ├── pdf_exporter.py      # LibreOffice headless 导出 PDF
│   │   ├── field_mapper.py      # 字段名标准化（预留）
│   │   └── exceptions.py        # 自定义异常类
│   └── models/
│       ├── __init__.py
│       └── schemas.py           # Pydantic 请求/响应模型
├── templates/              # Excel 模板存放目录
├── outputs/                # 生成文件输出目录
├── tests/
│   ├── test_scanner.py     # 占位符扫描器测试（6 个用例）
│   └── test_builder.py     # Excel 构建器测试（9 个用例）
├── Dockerfile              # 容器化部署
├── requirements.txt
└── README.md
```

## 核心流程

```
POST /generate
  │
  ├── 1. 验证 template_path 存在性（Pydantic validator + handler）
  │
  ├── 2. 加载模板（load_workbook, data_only=True）
  │      目的：公式单元格取缓存值而非公式字符串
  │
  ├── 3. 扫描占位符（scan_placeholders）
  │      正则 r"\{([^}]+)\}" 匹配模板中 {字段名}
  │      返回 PlaceholderCell 列表（含行号、列号、原始值、合并信息）
  │
  ├── 4. 构建 Workbook（build_workbook）
  │      对每个 person：
  │        a. copy_sheet_format — 复制列宽、行高、合并单元格、所有单元格样式和值
  │        b. fill_placeholders — 替换占位符，长文本自动调整行高
  │        c. 设置 A4 竖版打印 + 自动缩放 + 打印区域
  │
  ├── 5. 保存 Excel → 调用 LibreOffice 导出 PDF → 校验 PDF 页数
  │
  └── 6. 打包为 zip（xlsx + pdf）→ StreamingResponse 返回
```

## API 规范

### POST /generate

**请求体**（`GenerateRequest`）：

```json
{
  "template_path": "D:\\Work\\temp.xlsx",
  "output_dir": "D:\\Work\\generate",
  "output_filename": "temp_testing",
  "people": [
    {
      "姓名": "杨爱华",
      "性别": "女",
      "出生年月": "1978-12-02",
      "...": "... 其他字段按模板占位符定义"
    }
  ]
}
```

**字段说明**：

| 字段 | 类型 | 必填 | 说明 |
|------|------|------|------|
| `template_path` | string | 是 | 模板文件的绝对路径或相对路径 |
| `output_dir` | string | 否，默认 `outputs/` | 输出目录（文件也会写到这里） |
| `output_filename` | string | 是 | 输出文件名，不含扩展名，不含非法字符 |
| `people` | array[object] | 是，最少 1 项 | 人员数据，key 为字段名，value 为字符串 |

**响应**：`application/zip` 流，包含：
- `{output_filename}.xlsx` — 批量填充后的 Excel
- `{output_filename}.pdf` — 对应 PDF

**错误响应**（HTTP 状态码）：

| 状态码 | 异常类型 | 说明 |
|--------|----------|------|
| 400 | `TemplateNotFoundError` | 模板文件不存在 |
| 400 | `MissingFieldError` | 模板占位符在请求数据中缺失（仅 error 策略） |
| 500 | `LibreOfficeNotFoundError` | 系统未安装 LibreOffice |
| 500 | `PdfExportError` | LibreOffice 导出 PDF 失败 |
| 504 | `PdfExportTimeoutError` | PDF 导出超时 |
| 500 | 其他 | 未分类错误 |

## 配置项

配置文件：[`app/config.py`](app/config.py)

```python
class Settings:
    # 占位符正则模式（默认匹配 {字段名} 格式）
    PLACEHOLDER_PATTERN: str = r"\{([^}]+)\}"

    # 模板扫描范围限制
    SCAN_MAX_ROW: int = 200    # 最多扫描前 200 行
    SCAN_MAX_COL: int = 50     # 最多扫描前 50 列

    # 缺失字段处理策略
    MISSING_FIELD_STRATEGY: str = "empty"
    #   "empty" — 缺失字段替换为空字符串
    #   "keep"  — 缺失字段保留原占位符文本
    #   "error" — 缺失字段抛出 HTTP 400 异常

    # PDF 导出
    LIBREOFFICE_PATH: str = ""              # 为空时自动搜索
    PDF_TIMEOUT_SECONDS: int = 120          # LibreOffice 命令超时
    KEEP_INTERMEDIATE_FILES: bool = True    # 是否保留中间 xlsx 文件
```

## 占位符格式

模板中使用 `{字段名}` 花括号格式标记可替换位置：

```
A 列（标签）          B 列（占位符）
姓名                 {姓名}
性别                 {性别}
出生年月             {出生年月}
```

支持：
- 单字段占位符：`{姓名}`
- 同单元格多字段：`{姓名}/{性别}`
- 合并单元格占位符
- 字段名首尾自动 trim

## 运行方式

### 本地开发

```bash
pip install -r requirements.txt
uvicorn app.main:app --host 0.0.0.0 --port 8000 --reload
```

### Docker 部署

```bash
docker build -t document-generator .
docker run -p 8000:8000 -v ./templates:/app/templates -v ./outputs:/app/outputs document-generator
```

镜像预装了 LibreOffice + 文泉驿中文字体。

## 测试

```bash
pytest -q
```

当前 15 个测试用例全部通过（9 builder + 6 scanner）。

## 已知限制

1. **公式单元格**：使用 `data_only=True` 加载模板，要求模板已被 Excel 打开过并保存过（有缓存值），否则公式单元格返回 `None`。
2. **行高估算**：对含中文的长文本做了简化的行高估算（中文字符宽度计为 2），不区分字体大小。
3. **PDF 导出并发**：通过 `filelock` 串行化 LibreOffice 调用，高并发场景可能成为瓶颈。
4. **占位符扫描范围**：超过 200 行 / 50 列的占位符不会被扫描到。

## 调试

日志记录了每次请求扫描到的占位符字段和请求数据字段，便于排查不匹配问题：

```
INFO - 扫描到 19 个占位符，字段: ['姓名', '性别', '出生年月', ...]
INFO - 人员数据包含字段: ['姓名', '性别', '出生年月', ...]
```
