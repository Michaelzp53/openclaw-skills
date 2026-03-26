#!/usr/bin/env python3
"""
🔍 店铺AI系统 - 竞品价格抓取模块 (Selenium)
支持携程/美团电商平台竞品店铺价格、评分、评论抓取
"""
import os, json, sys, time, re
from datetime import datetime
from pathlib import Path

BASE_DIR = Path(__file__).parent.parent
DESKTOP_DIR = Path.home() / "Desktop"
REPORTS_DIR = DESKTOP_DIR

# ── 配置 ──
DEFAULT_CONFIG = {
    "city": "目标城市",
    "star_rating": 5,
    "hotel_name": "本店",
    "competitors": [
        "目标城市格兰云天国际店铺",
        "目标城市世纪柏悦店铺",
        "目标城市皇冠假日店铺",
        "目标城市喜来登店铺",
        "竞品店铺A"
    ],
    "ota_platforms": ["携程"],
    "scrape_fields": ["价格", "评分", "评论数", "商品", "促销"]
}

def init_driver():
    """初始化Selenium Chrome驱动（自动管理chromedriver）"""
    try:
        from selenium import webdriver
        from selenium.webdriver.chrome.options import Options
    except ImportError:
        raise RuntimeError("selenium未安装: pip install selenium")
    
    options = Options()
    options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("user-agent=Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                         "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option("useAutomationExtension", False)
    
    # 使用系统 chromedriver
    driver = webdriver.Chrome(options=options)
    
    driver.execute_cdp_cmd("Page.addScriptToEvaluateOnNewDocument", {
        "source": "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})"
    })
    return driver


def scrape_ctrip(city, hotel_keyword, max_wait=10):
    """
    携程竞品抓取
    搜索指定城市+关键词，提取店铺列表的价格和评分
    """
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    
    driver = init_driver()
    results = []
    
    try:
        # 携程搜索URL
        url = (f"https://m.ctrip.com/webapp/hotel/hotellist?"
               f"city=4&keyword={hotel_keyword}&checkin=&checkout=")
        print(f"🔍 携程搜索: {hotel_keyword} ({city})")
        print(f"   URL: {url}")
        
        driver.get(url)
        time.sleep(5)  # 等待页面加载
        
        # 尝试多种选择器提取店铺信息
        selectors = [
            (".hotel-info", ".hotel-name", ".price", ".score"),
            (".hotel-item", ".name", ".price", ".rating"),
            ("[class*='hotel']", "[class*='name']", "[class*='price']", "[class*='score']"),
        ]
        
        for item_sel, name_sel, price_sel, score_sel in selectors:
            try:
                items = driver.find_elements(By.CSS_SELECTOR, item_sel)
                if items:
                    for item in items[:15]:
                        hotel = {"platform": "携程"}
                        try:
                            name_el = item.find_elements(By.CSS_SELECTOR, name_sel)
                            hotel["name"] = name_el[0].text.strip() if name_el else ""
                        except:
                            hotel["name"] = ""
                        try:
                            price_el = item.find_elements(By.CSS_SELECTOR, price_sel)
                            raw_price = price_el[0].text.strip() if price_el else ""
                            # 提取数字
                            price_match = re.search(r'[\d,]+', raw_price.replace(",", ""))
                            hotel["price"] = int(price_match.group()) if price_match else 0
                            hotel["price_raw"] = raw_price
                        except:
                            hotel["price"] = 0
                        try:
                            score_el = item.find_elements(By.CSS_SELECTOR, score_sel)
                            hotel["rating"] = score_el[0].text.strip() if score_el else ""
                        except:
                            hotel["rating"] = ""
                        
                        if hotel["name"]:
                            results.append(hotel)
                    if results:
                        break
            except Exception:
                continue
        
        # 如果选择器都没命中，保存页面源码供调试
        if not results:
            print("⚠️ 选择器未命中，尝试通用提取...")
            # 尝试提取所有可见文本中的价格信息
            page_text = driver.find_element(By.TAG_NAME, "body").text
            price_matches = re.findall(r'¥(\d+)', page_text)
            if price_matches:
                results.append({
                    "platform": "携程",
                    "name": f"页面提取 ({hotel_keyword})",
                    "price": int(price_matches[0]),
                    "rating": "",
                    "note": "通用提取模式"
                })
        
        print(f"   📊 抓取到 {len(results)} 条记录")
        
    except Exception as e:
        print(f"❌ 携程抓取异常: {e}")
        results.append({"platform": "携程", "error": str(e)})
    finally:
        driver.quit()
    
    return results


def scrape_meituan(city, hotel_keyword):
    """美团竞品抓取"""
    from selenium.webdriver.common.by import By
    
    driver = init_driver()
    results = []
    
    try:
        url = (f"https://hotel.meituan.com/{city}/")
        print(f"🔍 美团搜索: {hotel_keyword} ({city})")
        
        driver.get(url)
        time.sleep(5)
        
        # 搜索框输入
        try:
            search_box = driver.find_element(By.CSS_SELECTOR, "input[type='text'], input[placeholder*='店铺']")
            search_box.clear()
            search_box.send_keys(hotel_keyword)
            time.sleep(1)
            from selenium.webdriver.common.keys import Keys
            search_box.send_keys(Keys.ENTER)
            time.sleep(3)
        except Exception:
            pass
        
        # 提取结果
        try:
            items = driver.find_elements(By.CSS_SELECTOR, ".hotel-item, [class*='hotel-list'] > div")
            for item in items[:15]:
                hotel = {"platform": "美团"}
                try:
                    hotel["name"] = item.find_element(By.CSS_SELECTOR, "[class*='name'], h3, a").text.strip()
                except:
                    hotel["name"] = ""
                try:
                    price_text = item.find_element(By.CSS_SELECTOR, "[class*='price'], .price").text.strip()
                    price_match = re.search(r'[\d,]+', price_text.replace(",", ""))
                    hotel["price"] = int(price_match.group()) if price_match else 0
                    hotel["price_raw"] = price_text
                except:
                    hotel["price"] = 0
                try:
                    hotel["rating"] = item.find_element(By.CSS_SELECTOR, "[class*='score'], [class*='rating']").text.strip()
                except:
                    hotel["rating"] = ""
                
                if hotel["name"]:
                    results.append(hotel)
        except Exception:
            pass
        
        print(f"   📊 抓取到 {len(results)} 条记录")
        
    except Exception as e:
        print(f"❌ 美团抓取异常: {e}")
        results.append({"platform": "美团", "error": str(e)})
    finally:
        driver.quit()
    
    return results


def generate_competitor_report(city=None, hotel_name=None, competitors=None):
    """生成竞品分析报告"""
    config = DEFAULT_CONFIG.copy()
    if city:
        config["city"] = city
    if hotel_name:
        config["hotel_name"] = hotel_name
    if competitors:
        config["competitors"] = competitors
    
    city = config["city"]
    hotel = config["hotel_name"]
    
    print(f"\n{'='*50}")
    print(f"📊 竞品价格分析: {hotel} ({city})")
    print(f"{'='*50}")
    
    # 抓取数据
    ctrip_results = scrape_ctrip(city, hotel)
    meituan_results = scrape_meituan(city, hotel)
    
    # 合并去重
    all_hotels = {}
    for r in ctrip_results + meituan_results:
        name = r.get("name", "")
        if name and "error" not in r:
            key = name
            if key not in all_hotels:
                all_hotels[key] = {
                    "name": name,
                    "prices": {},
                    "ratings": {}
                }
            platform = r.get("platform", "")
            if r.get("price"):
                all_hotels[key]["prices"][platform] = r["price"]
            if r.get("rating"):
                all_hotels[key]["ratings"][platform] = r["rating"]
    
    # 构建报告
    report = {
        "title": f"{city} 竞品店铺价格分析",
        "hotel": hotel,
        "city": city,
        "generated_at": datetime.now().isoformat(),
        "competitors": config["competitors"],
        "scraped_hotels": list(all_hotels.values()),
        "raw_ctrip": ctrip_results,
        "raw_meituan": meituan_results,
        "summary": {
            "total_scraped": len(all_hotels),
            "ctrip_count": len([r for r in ctrip_results if "error" not in r]),
            "meituan_count": len([r for r in meituan_results if "error" not in r]),
        }
    }
    
    # 保存报告
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    report_file = REPORTS_DIR / f"店铺AI_竞品分析_{city}_{ts}.json"
    with open(report_file, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    
    # 生成可读摘要
    print(f"\n📋 抓取结果汇总:")
    for h in list(all_hotels.values())[:10]:
        prices = h.get("prices", {})
        ctrip_p = prices.get("携程", "N/A")
        meituan_p = prices.get("美团", "N/A")
        print(f"  🏨 {h['name'][:20]} | 携程: ¥{ctrip_p} | 美团: ¥{meituan_p}")
    
    print(f"\n📁 报告已保存: {report_file}")
    return report


# ── CLI ──
if __name__ == "__main__":
    city = sys.argv[1] if len(sys.argv) > 1 else None
    hotel = sys.argv[2] if len(sys.argv) > 2 else None
    generate_competitor_report(city, hotel)
