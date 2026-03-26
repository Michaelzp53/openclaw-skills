---
name: smart-data-parser
description: 智能数据解析器 — Excel/CSV/PDF自动解析为结构化JSON，支持多Sheet、中文编码、自动部门识别。
version: 1.0.0
author: MIC OC Studio
price: "free"
tags: [data, excel, csv, pdf, parser, json]
---

# Smart Data Parser — 智能数据解析器

## 功能

- 📊 **Excel解析**：多Sheet支持，自动提取表头+数据
- 📋 **CSV解析**：自动检测编码（UTF-8/GBK/GB2312）和分隔符
- 📄 **PDF解析**：文本提取（需pdftotext）
- 🖼️ **图片识别**：获取图片信息
- 🏷️ **智能识别**：根据文件名自动识别业务类型
- 💾 **结构化输出**：统一JSON格式，可直接被AI Agent消费

## 安装

```bash
pip install openpyxl xlrd
```

## 快速使用

```python
from smart_parser import parse_file, batch_parse

# 解析单个文件
result = parse_file("sales_report.xlsx")
print(result["department"])   # 自动识别部门
print(result["row_count"])    # 数据行数
print(result["data"])         # 结构化数据

# 批量解析
results = batch_parse("/path/to/folder/")
for r in results:
    print(f"{r['filename']}: {r['row_count']} rows")
```

## 自定义关键词

```python
from smart_parser import SmartParser

parser = SmartParser()
parser.add_keywords("财务部", ["财务", "成本", "预算", "finance"])
parser.add_keywords("销售部", ["销售", "业绩", "sales", "revenue"])

result = parser.parse("Q3_revenue.xlsx")
# 自动识别为"销售部"
```

## 输出格式

```json
{
  "filename": "report.xlsx",
  "department": "销售部",
  "data_type": "销售报表",
  "row_count": 156,
  "data": {
    "sheets": {
      "Sheet1": {
        "headers": ["日期", "产品", "收入", "成本"],
        "rows": [
          {"日期": "2025-01", "产品": "A", "收入": 10000, "成本": 6000}
        ],
        "row_count": 156
      }
    }
  }
}
```

## License

MIT
