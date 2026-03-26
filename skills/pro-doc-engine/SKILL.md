---
name: pro-doc-engine
description: 专业文档生成引擎 — 一键创建带品牌封面/页眉页脚/专业表格/高亮框的Word报告。适用于任何行业的企业报告、分析报告、方案书。
version: 1.0.0
author: MIC OC Studio
price: "free"
tags: [document, word, report, professional, template]
---

# Pro Doc Engine — 专业文档生成引擎

## 功能

- 🎨 **品牌封面**：Logo + 公司名 + 文档信息表
- 📄 **页眉页脚**：品牌色Logo + 机密标识
- 📑 **章节标题**：编号标题 + 金色分隔线
- 💡 **高亮框**：5种颜色（蓝/红/绿/金/通用）
- 📊 **专业表格**：深色表头 + 交替行色
- 📋 **列表**：符号/编号/检查清单
- 📖 **目录页**：自动编号目录
- 🏁 **结尾页**：END标签 + 品牌信息

## 安装

```bash
# 依赖
pip install python-docx

# 下载
# 将 doc_engine.py 放入你的项目目录
```

## 快速使用

```python
from doc_engine import DocEngine

engine = DocEngine()
engine.add_header(text="公司名称 — 分析报告")
engine.add_footer()

engine.add_cover_page(
    title="2025年度经营分析报告",
    subtitle="全业务线数据洞察",
    version="V1.0",
    date="2025年3月",
    classification="内部文件"
)

engine.add_page_break()
engine.add_heading("1. 营收分析", level=1)
engine.add_gold_divider()
engine.add_callout_box("关键发现：Q3营收同比增长15%", bg_color="DCFCE7", icon="📈")

engine.add_table(
    headers=["业务线", "收入(万)", "同比", "占比"],
    rows=[
        ["业务A", "1,200", "+12%", "45%"],
        ["业务B", "800", "+18%", "30%"],
        ["业务C", "667", "+8%", "25%"],
    ]
)

engine.add_end_page()
engine.save_docx("报告_2025Q3.docx")
```

## 品牌定制

```python
# 自定义品牌色
engine = DocEngine()
engine.colors.PRIMARY = "1B3A5C"    # 深蓝
engine.colors.ACCENT = "C5A55A"     # 金色

# 自定义Logo
engine = DocEngine(logo_path="/path/to/your/logo.png")
```

## 输出格式

默认输出 `.docx`，可用Chrome headless转PDF：
```bash
/Applications/Google\ Chrome.app/Contents/MacOS/Google\ Chrome --headless --print-to-pdf=报告.pdf 报告.docx
```

## License

MIT
