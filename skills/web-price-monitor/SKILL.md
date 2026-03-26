---
name: web-price-monitor
description: 网页价格监控器 — 基于Selenium自动抓取竞品价格、评分、促销信息。支持携程/美团/京东/淘宝等平台。
version: 1.0.0
author: MIC OC Studio
price: "free"
tags: [scraper, selenium, price, competitor, monitoring]
---

# Web Price Monitor — 网页价格监控器

## 功能

- 🔍 **多平台抓取**：携程/美团/京东/淘宝价格
- 📊 **自动对比**：同品类竞品价格对比
- ⏰ **定时监控**：可配置每日自动抓取
- 📱 **通知推送**：价格变动飞书/邮件通知
- 🛡️ **反爬措施**：Headless隐藏/UA伪装/随机延迟

## 安装

```bash
pip install selenium
brew install --cask chromedriver
```

## 快速使用

```python
from web_monitor import PriceMonitor

monitor = PriceMonitor(city="成都", category="电子产品")

# 抓取竞品价格
results = monitor.scrape("iPhone 16 Pro Max")
for r in results:
    print(f"{r['name']}: ¥{r['price']} ({r['platform']})")

# 生成对比报告
report = monitor.compare_report()
monitor.save_report(report, "竞品价格_2025Q1.json")
```

## 定时监控

```python
# 每天9点自动抓取
monitor.schedule(daily="09:00", callback=lambda r: print(f"发现{len(r)}条更新"))

# 价格变动通知
monitor.on_price_drop(threshold=0.05, notify="飞书")
```

## License

MIT
