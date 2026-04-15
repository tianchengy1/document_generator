# 质量记录文件批量生成系统（Python）

## 项目说明

该服务通过 FastAPI 提供 `POST /generate` 接口，接收人员数据后：
- 扫描 Excel 模板中的 `${字段名}` 占位符
- 按人员批量复制 Sheet 并填充数据
- 生成 Excel 与 PDF
- 以 zip 流返回给调用方

## 目录结构

```text
document_generator/
├── app/
│   ├── main.py
│   ├── api/generate.py
│   ├── core/
│   │   ├── template_scanner.py
│   │   ├── excel_builder.py
│   │   ├── pdf_exporter.py
│   │   ├── field_mapper.py
│   │   └── exceptions.py
│   ├── models/schemas.py
│   └── config.py
├── templates/
├── outputs/
├── tests/
├── Dockerfile
├── requirements.txt
└── README.md
```

## 本地运行

```bash
pip install -r requirements.txt
uvicorn app.main:app --host 0.0.0.0 --port 8000 --reload
```

## 请求示例

```json
{
  "template_path": "templates/聘用表模板.xlsx",
  "output_dir": "outputs/",
  "output_filename": "聘用表_20240415",
  "people": [
    {
      "姓名": "张三",
      "性别": "男",
      "岗位": "外检员"
    }
  ]
}
```

## Java 调用示例（OkHttp）

```java
// Maven 依赖：com.squareup.okhttp3:okhttp:4.12.0
// 以及：com.fasterxml.jackson.core:jackson-databind

OkHttpClient client = new OkHttpClient.Builder()
    .callTimeout(180, TimeUnit.SECONDS)
    .build();

// 构建请求体
Map<String, Object> requestBody = new HashMap<>();
requestBody.put("template_path", "templates/聘用表模板.xlsx");
requestBody.put("output_filename", "聘用表_" + LocalDate.now());

List<Map<String, String>> people = new ArrayList<>();
Map<String, String> person = new LinkedHashMap<>();
person.put("姓名", employee.getName());
person.put("性别", employee.getGender());
person.put("出生年月", employee.getBirthDate().format(DateTimeFormatter.ofPattern("yyyy-MM-dd")));
person.put("身份证号码", employee.getIdNumber());
person.put("入职时间", employee.getHireDate().format(DateTimeFormatter.ofPattern("yyyy-MM-dd")));
person.put("文化程度", employee.getEducation());
person.put("毕业院校", employee.getSchool());
person.put("所学专业", employee.getMajor());
person.put("岗位", employee.getPosition());
// ... 其他字段按同样方式添加
people.add(person);
requestBody.put("people", people);

ObjectMapper mapper = new ObjectMapper();
String json = mapper.writeValueAsString(requestBody);

RequestBody body = RequestBody.create(json, MediaType.parse("application/json; charset=utf-8"));

Request request = new Request.Builder()
    .url("http://localhost:8000/generate")
    .post(body)
    .build();

try (Response response = client.newCall(request).execute()) {
    if (!response.isSuccessful()) {
        String errorBody = response.body() != null ? response.body().string() : "unknown error";
        throw new IOException("文件生成失败，HTTP " + response.code() + ": " + errorBody);
    }

    // 将 zip 写入临时文件
    byte[] zipBytes = response.body().bytes();
    Path zipFile = Files.createTempFile("doc_gen_", ".zip");
    Files.write(zipFile, zipBytes);

    // 解压 zip，提取 xlsx 和 pdf
    try (ZipInputStream zis = new ZipInputStream(new FileInputStream(zipFile.toFile()))) {
        ZipEntry entry;
        while ((entry = zis.getNextEntry()) != null) {
            Path outPath = Paths.get("output", entry.getName());
            Files.copy(zis, outPath, StandardCopyOption.REPLACE_EXISTING);
            System.out.println("已保存: " + outPath.toAbsolutePath());
        }
    }
    Files.deleteIfExists(zipFile);
}
```

## 测试

```bash
pytest -q
```
