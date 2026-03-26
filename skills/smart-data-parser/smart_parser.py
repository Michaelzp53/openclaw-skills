#!/usr/bin/env python3
"""
📊 酒店AI系统 - 数据解析引擎
支持：Excel/CSV/PDF/图片 → 结构化JSON
"""
import os, json, csv, re
from datetime import datetime
from pathlib import Path

BASE_DIR = Path(__file__).parent.parent
UPLOAD_DIR = BASE_DIR / "data" / "uploads"
PARSED_DIR = BASE_DIR / "data" / "parsed"
LOG_DIR = BASE_DIR / "logs"

for d in [UPLOAD_DIR, PARSED_DIR, LOG_DIR]:
    d.mkdir(parents=True, exist_ok=True)

# ── 文件解析 ──

def parse_excel(filepath):
    """解析Excel文件"""
    try:
        import openpyxl
        wb = openpyxl.load_workbook(filepath, data_only=True)
        result = {"sheets": {}}
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            rows = []
            headers = []
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                if i == 0:
                    headers = [str(c) if c else f"col_{j}" for j, c in enumerate(row)]
                else:
                    row_data = {}
                    for j, cell in enumerate(row):
                        if j < len(headers):
                            val = cell
                            if isinstance(val, datetime):
                                val = val.strftime("%Y-%m-%d")
                            elif val is None:
                                val = ""
                            row_data[headers[j]] = val
                    if any(str(v).strip() for v in row_data.values()):
                        rows.append(row_data)
            result["sheets"][sheet_name] = {
                "headers": headers,
                "rows": rows,
                "row_count": len(rows)
            }
        wb.close()
        return result
    except Exception as e:
        return {"error": str(e)}

def parse_csv(filepath):
    """解析CSV文件"""
    try:
        result = {"headers": [], "rows": []}
        encodings = ["utf-8", "gbk", "gb2312", "utf-8-sig"]
        content = None
        for enc in encodings:
            try:
                with open(filepath, "r", encoding=enc) as f:
                    content = f.read()
                break
            except:
                continue
        if not content:
            return {"error": "无法识别文件编码"}
        
        # Detect delimiter
        delimiter = ","
        if "\t" in content[:500]:
            delimiter = "\t"
        elif ";" in content[:500]:
            delimiter = ";"
        
        reader = csv.reader(content.splitlines(), delimiter=delimiter)
        for i, row in enumerate(reader):
            if i == 0:
                result["headers"] = [c.strip() for c in row]
            else:
                if any(c.strip() for c in row):
                    row_data = {}
                    for j, cell in enumerate(row):
                        if j < len(result["headers"]):
                            row_data[result["headers"][j]] = cell.strip()
                    result["rows"].append(row_data)
        result["row_count"] = len(result["rows"])
        return result
    except Exception as e:
        return {"error": str(e)}

def parse_image(filepath):
    """解析图片（OCR提取文字）"""
    try:
        # Try using built-in tools
        import subprocess
        result = subprocess.run(
            ["sips", "-g", "pixelWidth", "-g", "pixelHeight", filepath],
            capture_output=True, text=True
        )
        info = {"type": "image", "path": filepath}
        for line in result.stdout.split("\n"):
            if "pixelWidth" in line:
                info["width"] = int(line.split(":")[-1].strip())
            if "pixelHeight" in line:
                info["height"] = int(line.split(":")[-1].strip())
        info["note"] = "图片已接收，AI将使用Vision能力识别内容"
        return info
    except Exception as e:
        return {"error": str(e)}

def parse_pdf(filepath):
    """解析PDF（提取文本）"""
    try:
        import subprocess
        result = subprocess.run(
            ["python3", "-c", f"""
import subprocess
# Try pdftotext first
try:
    r = subprocess.run(['pdftotext', '{filepath}', '-'], capture_output=True, text=True)
    if r.returncode == 0:
        print(r.stdout[:5000])
    else:
        raise Exception("pdftotext failed")
except:
    # Fallback: note for AI processing
    print("PDF已接收，AI将解析内容")
"""],
            capture_output=True, text=True
        )
        return {"type": "pdf", "text": result.stdout.strip(), "path": filepath}
    except Exception as e:
        return {"error": str(e)}

# ── 主解析函数 ──

def detect_department(filename):
    """根据文件名猜测部门"""
    fname = filename.lower()
    mapping = {
        "运营部": ["房务", "客房", "前台", "洗衣", "健身", "fangwu", "housekeeping", "room", "laundry", "fitness"],
        "产品部": ["餐饮", "餐厅", "厨房", "canyin", "food", "fb", "banquet"],
        "人事部": ["人力", "人事", "排班", "考勤", "绩效", "薪酬", "hr", "salary"],
        "技术部": ["工程", "能耗", "维修", "设备", "能源", "engineering", "energy", "maintenance"],
        "安全部": ["保安", "安保", "消防", "security", "patrol"],
        "财务部": ["财务", "成本", "采购", "finance", "cost", "purchase"],
        "市场部": ["销售", "市场", "广告", "竞品", "sales", "marketing", "competitor"],
        "管理层": ["总经办", "总经理", "周报", "月报", "全院", "gm", "dashboard", "kpi"],
    }
    for dept, keywords in mapping.items():
        for kw in keywords:
            if kw in fname:
                return dept
    return "未识别"

def detect_data_type(filename, headers):
    """根据文件名和表头猜测数据类型"""
    fname = filename.lower()
    header_str = " ".join(str(h) for h in headers).lower() if headers else ""
    combined = fname + " " + header_str
    
    type_keywords = {
        "客房收入": ["入住率", "adr", "revpar", "房型", "occupancy", "revenue"],
        "洗衣营业": ["洗衣", "件数", "单价", "laundry"],
        "健身会员": ["会员", "健身", "游泳", "fitness", "member"],
        "客诉满意度": ["投诉", "满意度", "评分", "complaint", "satisfaction"],
        "餐厅营业": ["餐厅", "就餐", "人均", "restaurant", "dining"],
        "食材采购": ["食材", "采购", "库存", "ingredient", "inventory"],
        "排班表": ["排班", "班次", "工时", "shift", "schedule"],
        "绩效薪酬": ["绩效", "薪酬", "工资", "performance", "salary"],
        "能耗记录": ["电", "水", "气", "kwh", "能耗", "energy"],
        "维修工单": ["维修", "工单", "故障", "maintenance", "repair"],
        "成本汇总": ["成本", "预算", "实际", "差异", "cost", "budget"],
        "销售报表": ["销售", "渠道", "合同", "sales", "channel"],
        "广告数据": ["广告", "投放", "ROAS", "DSP", "SEM", "ad"],
        "巡检记录": ["巡检", "检查", "消防", "patrol", "inspection"],
    }
    
    for dtype, keywords in type_keywords.items():
        for kw in keywords:
            if kw in combined:
                return dtype
    return "通用数据"

def parse_file(filepath, department=None):
    """解析上传文件，返回结构化数据"""
    filepath = Path(filepath)
    filename = filepath.name
    ext = filepath.suffix.lower()
    
    print(f"📥 解析文件: {filename}")
    
    # Parse based on extension
    if ext in [".xlsx", ".xls"]:
        data = parse_excel(str(filepath))
        data["file_type"] = "excel"
    elif ext == ".csv":
        data = parse_csv(str(filepath))
        data["file_type"] = "csv"
    elif ext in [".png", ".jpg", ".jpeg", ".bmp", ".gif"]:
        data = parse_image(str(filepath))
        data["file_type"] = "image"
    elif ext == ".pdf":
        data = parse_pdf(str(filepath))
        data["file_type"] = "pdf"
    else:
        return {"error": f"不支持的文件格式: {ext}"}
    
    # Detect department
    if not department:
        department = detect_department(filename)
    
    # Detect data type
    headers = data.get("headers", [])
    if not headers and "sheets" in data:
        first_sheet = list(data["sheets"].values())[0] if data["sheets"] else {}
        headers = first_sheet.get("headers", [])
    data_type = detect_data_type(filename, headers)
    
    # Build result
    result = {
        "filename": filename,
        "filepath": str(filepath),
        "department": department,
        "data_type": data_type,
        "file_type": data.get("file_type", ext),
        "parsed_at": datetime.now().isoformat(),
        "data": data
    }
    
    # Add row count
    if "row_count" in data:
        result["row_count"] = data["row_count"]
    elif "sheets" in data:
        total = sum(s.get("row_count", 0) for s in data["sheets"].values())
        result["row_count"] = total
    
    # Save parsed result
    parsed_file = PARSED_DIR / f"{filepath.stem}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
    with open(parsed_file, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2, default=str)
    
    print(f"✅ 解析完成: 部门={department}, 类型={data_type}, 行数={result.get('row_count', 'N/A')}")
    print(f"📁 结构化数据: {parsed_file}")
    
    return result

def batch_parse(directory, department=None):
    """批量解析目录下所有文件"""
    results = []
    dirpath = Path(directory)
    if not dirpath.exists():
        return [{"error": f"目录不存在: {directory}"}]
    
    for f in sorted(dirpath.iterdir()):
        if f.is_file() and f.suffix.lower() in [".xlsx", ".xls", ".csv", ".pdf", ".png", ".jpg", ".jpeg"]:
            result = parse_file(str(f), department)
            results.append(result)
    
    print(f"\n📊 批量解析完成: {len(results)} 个文件")
    return results

# ── CLI ──
if __name__ == "__main__":
    import sys
    if len(sys.argv) < 2:
        print("用法:")
        print("  python3 parser.py <文件路径> [部门]")
        print("  python3 parser.py --batch <目录> [部门]")
        sys.exit(1)
    
    if sys.argv[1] == "--batch":
        dept = sys.argv[3] if len(sys.argv) > 3 else None
        batch_parse(sys.argv[2], dept)
    else:
        dept = sys.argv[2] if len(sys.argv) > 2 else None
        result = parse_file(sys.argv[1], dept)
        print(json.dumps(result, ensure_ascii=False, indent=2, default=str))
