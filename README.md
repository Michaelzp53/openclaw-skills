# 🛠️ OpenClaw AI Skills

开源AI技能包 — 一行命令安装，立即提升AI Agent能力。

## 📦 可用技能

| 技能 | 功能 | 安装 |
|------|------|------|
| [Pro Doc Engine](skills/pro-doc-engine/) | 专业Word报告生成器 | `pip install python-docx` |
| [Smart Data Parser](skills/smart-data-parser/) | Excel/CSV/PDF→JSON解析器 | `pip install openpyxl xlrd` |
| [Web Price Monitor](skills/web-price-monitor/) | Selenium竞品价格抓取 | `pip install selenium` |

## 🚀 快速使用

```bash
# 克隆本仓库
git clone https://github.com/Michaelzp53/openclaw-skills.git

# 安装依赖
pip install python-docx openpyxl xlrd selenium

# 使用（以文档引擎为例）
cd openclaw-skills/skills/pro-doc-engine
python3 -c "
from doc_engine import DocEngine
engine = DocEngine()
engine.add_cover_page('测试报告', '自动生成')
engine.save_docx('test.docx')
print('✅ 报告已生成')
"
```

## 💰 完整版（付费）

免费版包含核心功能。完整版包含：
- 更多模板和预设
- 自动化工作流引擎
- LLM集成（AI自动分析）
- 优先技术支持

👉 [购买完整版](https://gumroad.com)（即将上线）

## 📄 License

MIT
