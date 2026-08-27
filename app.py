# -*- coding: utf-8 -*-
"""
报销单自动填写工具
上传 PDF 发票 → 自动识别分类 → 填入 Excel 模板 → 导出 报销明细_已填.xlsx
"""

import streamlit as st
import pdfplumber
import openpyxl
from openpyxl.utils import get_column_letter
import os
import re
import shutil
from pathlib import Path
import tempfile
from datetime import datetime, timedelta
import traceback

# ============================================================
# 配置
# ============================================================
st.set_page_config(page_title="报销单自动填写工具", page_icon="📄", layout="wide")

DESKTOP = Path(os.environ["USERPROFILE"]) / "Desktop"
TEMPLATE_NAMES = ["差旅费报销单.xlsx", "差旅费明细表.xlsx"]
OUTPUT_NAME = "报销明细_已填.xlsx"

# 酒店数据起始行（上半部分）
HOTEL_START_ROW = 5
HOTEL_AREA_SIZE = 11  # 酒店数据区预留行数 (rows 5-15)

# 交通费数据起始行（下半部分）
TRANSPORT_START_ROW = 17
TRANSPORT_AREA_SIZE = 4  # 交通费数据区预留行数 (rows 17-20)
FOOTER_START_ROW = 21  # 底部汇总区起始行

# 中国主要城市列表（用于从地址中提取城市名）
CITIES = [
    "北京", "上海", "天津", "重庆",
    "广州", "深圳", "武汉", "成都", "杭州", "南京", "西安", "长沙",
    "青岛", "大连", "宁波", "厦门", "苏州", "无锡", "佛山", "东莞",
    "合肥", "福州", "南昌", "济南", "郑州", "太原", "沈阳", "长春",
    "哈尔滨", "石家庄", "昆明", "贵阳", "南宁", "海口", "三亚",
    "兰州", "西宁", "银川", "乌鲁木齐", "拉萨", "呼和浩特", "包头",
    "珠海", "惠州", "中山", "江门", "湛江", "茂名", "肇庆", "汕头",
    "温州", "嘉兴", "湖州", "绍兴", "金华", "台州", "泉州", "漳州",
    "烟台", "威海", "潍坊", "淄博", "济宁", "临沂", "泰安", "洛阳",
    "南阳", "宜昌", "襄阳", "荆州", "黄石", "岳阳", "株洲", "湘潭",
    "绵阳", "德阳", "宜宾", "柳州", "桂林", "吉林", "鞍山", "抚顺",
    "大庆", "齐齐哈尔", "徐州", "扬州", "镇江", "常州", "南通", "盐城",
    "泰州", "淮安", "连云港", "宿迁", "嘉兴", "金华", "衢州", "舟山",
    "丽水", "黄山", "芜湖", "蚌埠", "安庆", "马鞍山",
    "廊坊", "保定", "唐山", "秦皇岛", "邯郸", "沧州", "承德",
    "晋中", "运城", "临汾", "大同",
]

# ============================================================
# PDF 处理函数
# ============================================================

def extract_pdf_text(file_bytes, filename):
    """从 PDF 文件中提取文本"""
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
            tmp.write(file_bytes)
            tmp_path = tmp.name

        full_text = ""
        with pdfplumber.open(tmp_path) as pdf:
            for page in pdf.pages:
                text = page.extract_text()
                if text:
                    full_text += text + "\n"

        try:
            os.unlink(tmp_path)
        except Exception:
            pass

        return full_text.strip()
    except Exception as e:
        return f"ERROR:{str(e)}"


def is_itinerary_receipt(text, filename):
    """判断是否为行程单（需要跳过）"""
    if "行程单" in filename:
        return True
    if "行程单" in text:
        return True
    return False


def classify_invoice(text):
    """
    分类发票类型（按优先级判断）
    1. 飞机票
    2. 顺风车
    3. 打车/出租车
    4. 火车/高铁
    5. 酒店/住宿
    返回: "plane" | "carpool" | "taxi" | "train" | "hotel" | "unknown"
    """
    # 第一优先级：飞机票
    if re.search(r'飞机|航班|客票|民航|机票|航空|登机牌|舱位', text):
        return "plane"

    # 第二优先级：顺风车（单独判断，区别于普通打车）
    if re.search(r'顺风车', text):
        return "carpool"

    # 第三优先级：打车/出租车
    if re.search(r'出租车|TAXI|打车|起步价|网约车|出行服务|快车|专车', text):
        return "taxi"

    # 第四优先级：火车/高铁
    if re.search(r'火车|高铁|动车|铁路|列车|车次', text):
        return "train"

    # G/D/C 字头车次（如 G123, D456, C789）
    if re.search(r'\b[GDCgdc]\d{2,5}\b', text):
        return "train"

    # 第五优先级：酒店/住宿（仅当不包含上述交通关键词时）
    if re.search(r'酒店|住宿|房费|入住|宾馆|旅馆|退房', text):
        return "hotel"

    # 如果文本中有"交通工具类型"字段，读取其值
    vehicle_match = re.search(r'交通工具类型\s*[：:]?\s*(\S+)', text)
    if vehicle_match:
        vtype = vehicle_match.group(1)
        if vtype in ["飞机", "民航", "航空"]:
            return "plane"
        if vtype in ["出租车", "的士"]:
            return "taxi"
        if vtype in ["火车", "高铁", "动车"]:
            return "train"

    return "unknown"


def _find_city_in_text(search_text):
    """在给定文本中查找城市名"""
    if not search_text:
        return ""
    # 1. 匹配 XX市 模式
    city_match = re.search(r'([一-鿿]+市)', search_text)
    if city_match:
        return city_match.group(1).replace("市", "")
    # 2. 匹配已知城市名（长城市名优先）
    for city in sorted(CITIES, key=lambda x: -len(x)):
        if city in search_text:
            return city
    return ""


def extract_city(text, departure="", destination="", invoice_type=None):
    """
    从文本或字段值中提取城市名
    酒店发票：优先提取入住/酒店所在城市，排除销售方地址
    交通发票：优先从出发地/到达地提取
    """
    if invoice_type == "hotel":
        return _extract_hotel_city(text)

    # 交通类发票：优先从出发地/到达地提取
    for search_text in [departure, destination, text]:
        city = _find_city_in_text(search_text)
        if city:
            return city
    return ""


def _extract_hotel_city(text):
    """专门为酒店发票提取城市（避免提取销售方/购买方所在城市）"""
    lines = text.split('\n')

    # 1. 最优：在包含酒店/住宿/入住/房费的行中查找
    for line in lines:
        if re.search(r'酒店|宾馆|旅馆|住宿|入住|房间|客房|房费|民宿|旅社', line):
            city = _find_city_in_text(line)
            if city:
                return city

    # 2. 酒店名称中提取城市（如"北京XX酒店"、"上海XX宾馆"）
    for line in lines:
        m = re.search(r'([一-鿿]{2,3})(?:市)?(?:.*?)(?:酒店|宾馆|旅馆|饭店|旅社|民宿)', line)
        if m:
            prefix = m.group(1)
            for city in sorted(CITIES, key=lambda x: -len(x)):
                if prefix.startswith(city) or city.startswith(prefix):
                    return city

    # 3. 在备注区域查找酒店地址
    for i, line in enumerate(lines):
        if '备注' in line:
            city = _find_city_in_text(line)
            if city:
                return city
            if i + 1 < len(lines):
                city = _find_city_in_text(lines[i + 1])
                if city:
                    return city

    # 4. 兜底：搜索全文但排除"地址+电话"行（典型的销售方/购买方地址行）
    clean_lines = []
    for line in lines:
        if re.search(r'地址[：:].*电话', line) and not re.search(r'酒店|宾馆|住宿|入住', line):
            continue
        clean_lines.append(line)

    city = _find_city_in_text('\n'.join(clean_lines))
    return city or ""


def extract_date(text):
    """
    提取日期，返回 (year, month, day) 元组
    优先提取"出行日期"（表格中的行程日期），其次"开票日期"
    """
    # 1. 从行程表格中提取第一条出行日期
    # 格式：出行日期列后面跟着 YYYY-MM-DD 格式的日期
    # 找到 "出行日期" 表头后的第一条数据行中的日期
    lines = text.split('\n')
    for i, line in enumerate(lines):
        if '出行日期' in line:
            # 查找后续数据行中的日期（最多往后查 5 行）
            for j in range(i + 1, min(i + 6, len(lines))):
                data_line = lines[j]
                m = re.search(r'(\d{4})-(\d{1,2})-(\d{1,2})', data_line)
                if m:
                    return (int(m.group(1)), int(m.group(2)), int(m.group(3)))
            break

    # 2. 开票日期（中文格式）
    m = re.search(r'开票日期[：:]?\s*(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日', text)
    if m:
        return (int(m.group(1)), int(m.group(2)), int(m.group(3)))

    # 3. 开票日期（数字格式）
    m = re.search(r'开票日期[：:]?\s*(\d{4})[-/](\d{1,2})[-/](\d{1,2})', text)
    if m:
        return (int(m.group(1)), int(m.group(2)), int(m.group(3)))

    # 4. 行程时间
    m = re.search(r'行程时间[：:]?\s*(\d{4})[-/](\d{1,2})[-/](\d{1,2})', text)
    if m:
        return (int(m.group(1)), int(m.group(2)), int(m.group(3)))

    # 5. 上车时间
    m = re.search(r'上车时间[：:]?\s*(\d{4})[-/](\d{1,2})[-/](\d{1,2})', text)
    if m:
        return (int(m.group(1)), int(m.group(2)), int(m.group(3)))

    # 6. 用车时间
    m = re.search(r'用车时间[：:]?\s*(\d{4})[-/](\d{1,2})[-/](\d{1,2})', text)
    if m:
        return (int(m.group(1)), int(m.group(2)), int(m.group(3)))

    # 7. 任意日期格式（最后兜底）
    m = re.search(r'(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})', text)
    if m:
        return (int(m.group(1)), int(m.group(2)), int(m.group(3)))

    return None


def extract_departure_destination(text):
    """
    提取出发地和到达地
    返回 (departure, destination)

    支持两种格式：
    1. 电子发票行程表格式：出行人 身份证号 日期 出发地 到达地 等级 交通工具类型
    2. 行程单格式：起点/终点 或 城市/起点/终点 字段
    """
    departure = ""
    destination = ""

    lines = text.split('\n')

    # ---- 方法1: 从电子发票行程表格中提取 ----
    header_idx = -1
    for i, line in enumerate(lines):
        if '出发地' in line and '到达地' in line:
            header_idx = i
            break

    if header_idx >= 0:
        # 找到第一条数据行（有日期的行）
        for j in range(header_idx + 1, min(header_idx + 10, len(lines))):
            data_line = lines[j]
            date_match = re.search(r'(\d{4}-\d{2}-\d{2})', data_line)
            if not date_match:
                # 可能是续行（括号内容跨行），跳过
                continue

            # 提取日期之后的所有内容
            after_date = data_line[date_match.end():].strip()

            # 查找终点标记：等级列值 + 交通工具类型值
            # 模式：无/经济型/其他/... + 空格 + 出租车/其他/快车/...
            # 这些标记之后的内容是交通工具类型
            end_pattern = r'\s+(无|经济型|舒适型|豪华型|商务型|其他|硬座|软座|二等座|一等座|商务座|硬卧|软卧)\s+(出租车|的士|其他|快车|专车|顺风车|火车|高铁|动车|巴士)$'
            end_match = re.search(end_pattern, after_date)
            if end_match:
                route_part = after_date[:end_match.start()]
            else:
                # 尝试简单的模式
                simple_end = re.search(r'\s+(无|其他|经济型|出租车|快车|专车)\s*$', after_date)
                if simple_end:
                    route_part = after_date[:simple_end.start()]
                else:
                    route_part = after_date

            # 路线部分就是 departure + destination
            route_part = route_part.strip()

            # 出发地和到达地通常由空格分隔
            # 出发地一般是不含空格或内容较短的，到达地通常是公司名（可能含括号）
            # 策略：找到明确的空格分隔
            parts = route_part.split()
            if len(parts) >= 2:
                # 出发地 = 第一个词（通常是地点名）
                departure = parts[0]
                # 到达地 = 剩余所有词
                destination = ' '.join(parts[1:])

                # 跨行拼接：检查下一行是否是续行（括号内容）
                if j + 1 < len(lines):
                    next_line = lines[j + 1].strip()
                    # 如果下一行以右括号或中文开头，且不是新数据行（无日期）
                    if next_line and not re.search(r'\d{4}-\d{2}-\d{2}', next_line):
                        if re.match(r'^[）\)一-鿿]', next_line) or '门' in next_line:
                            destination += next_line
            elif len(parts) == 1:
                departure = parts[0]

            # 取到第一条数据后退出
            if departure or destination:
                break

    # ---- 方法2: 行程单格式（起点/终点字段） ----
    if not departure:
        # 查找 "起点" "终点" 在同一行
        for i, line in enumerate(lines):
            if '起点' in line and '终点' in line:
                if i + 1 < len(lines):
                    data = lines[i + 1]
                    # 按金额分割
                    m = re.search(r'([\d.]+\s*元)', data)
                    if m:
                        data = data[:m.start()]
                    parts = data.split()
                    # 取非数字、非时间的部分作为地点
                    locations = [p for p in parts
                                 if not re.match(r'^\d+$', p)
                                 and not re.match(r'\d{2}:\d{2}', p)
                                 and p not in ['天津市', '北京市', '市']]
                    # 倒数两个通常是起点和终点
                    if len(locations) >= 2:
                        # 排除城市名
                        addr_parts = [l for l in locations if not l.endswith('市')]
                        if len(addr_parts) >= 2:
                            departure = addr_parts[0]
                            destination = addr_parts[1]
                break

    if not departure:
        m = re.search(r'起点[：:]\s*(.+?)(?:\s{2,}|\n|$)', text)
        if m:
            departure = m.group(1).strip()

    if not destination:
        m = re.search(r'终点[：:]\s*(.+?)(?:\s{2,}|\n|$)', text)
        if m:
            destination = m.group(1).strip()

    # 清理
    departure = clean_address(departure)
    destination = clean_address(destination)

    return departure, destination


def clean_address(addr):
    """清理地址字符串"""
    if not addr:
        return ""
    addr = addr.strip()
    # 去掉末尾孤立的左括号
    while addr.endswith('(') or addr.endswith('（'):
        addr = addr[:-1].strip()
    # 去掉末尾的污染词
    contaminants = ['无', '其他', '出租车', '快车', '专车', '顺风车', '火车', '高铁', '动车']
    for cont in contaminants:
        if addr.endswith(cont) and len(addr) > len(cont) + 2:
            addr = addr[:-len(cont)].strip()
            break
    return addr


def extract_amount(text):
    """提取发票总金额"""
    # 1. 价税合计 小写
    m = re.search(r'(?:价税合计|合计).*?[（(]小写[）)].*?[¥￥]\s*([\d,]+\.?\d*)', text)
    if m:
        return float(m.group(1).replace(',', ''))

    # 2. 合 计 ¥xxx
    m = re.search(r'合\s*计\s*[¥￥]\s*([\d,]+\.?\d*)', text)
    if m:
        return float(m.group(1).replace(',', ''))

    # 3. (小写)¥xxx
    m = re.search(r'[（(]小写[）)]\s*[¥￥]\s*([\d,]+\.?\d*)', text)
    if m:
        return float(m.group(1).replace(',', ''))

    # 4. 金额字段
    m = re.search(r'金额[：:]?\s*[¥￥]?\s*([\d,]+\.?\d*)', text)
    if m:
        return float(m.group(1).replace(',', ''))

    # 5. 合计 xxx元
    m = re.search(r'合计\s*[¥￥]?\s*([\d,]+\.?\d*)', text)
    if m:
        return float(m.group(1).replace(',', ''))

    # 6. 查找最后一个 ¥xxx.xx 模式
    amounts = re.findall(r'[¥￥]\s*([\d,]+\.?\d*)', text)
    if amounts:
        # 取最大的金额作为总金额
        nums = [float(a.replace(',', '')) for a in amounts]
        return max(nums)

    return None


def extract_hotel_days(text):
    """提取住宿天数"""
    # 查找天数信息
    m = re.search(r'(\d+)\s*[晚天天]', text)
    if m:
        return int(m.group(1))

    # 查找入住和退房日期差
    checkin = re.search(r'入住[：:]?\s*(\d{4})[-/](\d{1,2})[-/](\d{1,2})', text)
    checkout = re.search(r'退房[：:]?\s*(\d{4})[-/](\d{1,2})[-/](\d{1,2})', text)
    if checkin and checkout:
        d1 = datetime(int(checkin.group(1)), int(checkin.group(2)), int(checkin.group(3)))
        d2 = datetime(int(checkout.group(1)), int(checkout.group(2)), int(checkout.group(3)))
        days = (d2 - d1).days
        return max(1, days)

    return None


def extract_first_trip_detail(text):
    """提取第一条行程的详细信息，用于多行程发票"""
    # 找出行数据表格
    # 格式：出行人 身份证号 出行日期 出发地 到达地 等级 交通工具类型
    # 有些格式：出行人 身份证号 出行日期 出发地 到达地 等 级 交通工具类型

    # 找"出行日期"表头后的第一条数据
    lines = text.split('\n')
    for i, line in enumerate(lines):
        if '出行日期' in line and ('出发地' in line or '到达地' in line):
            # 下一行是数据
            if i + 1 < len(lines):
                data_line = lines[i + 1]
                parts = data_line.split()
                # 找日期 → 后面跟着出发地和到达地
                for j, part in enumerate(parts):
                    if re.match(r'\d{4}-\d{2}-\d{2}', part):
                        departure = parts[j + 1] if j + 1 < len(parts) else ""
                        destination = parts[j + 2] if j + 2 < len(parts) else ""
                        return part, departure, destination
            break
    return None, None, None


def process_pdf(file_bytes, filename):
    """
    处理单个 PDF 文件
    返回: dict 包含提取的信息，或 None（如果跳过）
    """
    text = extract_pdf_text(file_bytes, filename)

    # 容错：文本太短（可能是扫描图片）
    if text.startswith("ERROR:"):
        return {"error": f"PDF 解析失败: {text[6:]}"}

    if len(text.strip()) < 10:
        return {"error": "该文件可能是图片，暂不支持"}

    # 检查是否为行程单
    if is_itinerary_receipt(text, filename):
        return {"skip": True, "reason": "行程单（已自动跳过）"}

    # 分类
    invoice_type = classify_invoice(text)

    # 提取日期
    date_tuple = extract_date(text)
    year = date_tuple[0] if date_tuple else None
    month = date_tuple[1] if date_tuple else None
    day = date_tuple[2] if date_tuple else None

    # 提取出发地和到达地
    departure, destination = extract_departure_destination(text)

    # 如果没有提取到出发地/到达地，尝试从行程表中提取
    if not departure or not destination:
        trip_date, trip_dep, trip_dest = extract_first_trip_detail(text)
        if not departure and trip_dep:
            departure = clean_address(trip_dep)
        if not destination and trip_dest:
            destination = clean_address(trip_dest)
        # 如果日期也没提取到，使用行程日期
        if not date_tuple and trip_date:
            parts = trip_date.split('-')
            year, month, day = int(parts[0]), int(parts[1]), int(parts[2])

    # 提取金额
    amount = extract_amount(text)

    # 提取城市（优先从出发地/到达地提取，酒店发票特殊处理）
    city = extract_city(text, departure, destination, invoice_type)

    # 确定项目名称
    if invoice_type == "hotel":
        project = "住宿费"
        days = extract_hotel_days(text) or 1
    elif invoice_type == "train":
        project = "高铁/火车票"
        days = None
    elif invoice_type == "taxi":
        project = "打车票"
        days = None
    elif invoice_type == "carpool":
        project = "顺风车"
        days = None
    elif invoice_type == "plane":
        project = "飞机票"
        days = None
    else:
        # 未知类型，按优先级再判断一次：飞机 → 顺风车 → 打车 → 火车 → 酒店
        if any(kw in text for kw in ['飞机', '航班', '客票', '民航', '机票', '航空']):
            project = "飞机票"
            invoice_type = "plane"
        elif any(kw in text for kw in ['顺风车']):
            project = "顺风车"
            invoice_type = "carpool"
        elif any(kw in text for kw in ['出租', 'TAXI', '打车', '起步价']):
            project = "打车票"
            invoice_type = "taxi"
        elif any(kw in text for kw in ['火车', '高铁', '动车']):
            project = "高铁/火车票"
            invoice_type = "train"
        elif any(kw in text for kw in ['酒店', '住宿', '宾馆', '房费', '入住']):
            project = "住宿费"
            invoice_type = "hotel"
            days = extract_hotel_days(text) or 1
        else:
            project = "其他交通费"
            invoice_type = "taxi"

    if invoice_type != "hotel":
        days = None

    # 提取备注（特殊说明）
    notes = ""
    # 检查是否有 "客户-另一个客户处" 这类备注
    note_match = re.search(r'备注[：:]?\s*(.+?)(?:\n|$)', text)
    if note_match and note_match.group(1).strip():
        notes = note_match.group(1).strip()

    return {
        "skip": False,
        "filename": filename,
        "type": invoice_type,
        "project": project,
        "city": city or "",
        "year": year or "",
        "month": month or "",
        "day": day or "",
        "departure": departure or "",
        "destination": destination or "",
        "amount": amount,
        "days": days,
        "notes": notes,
        "raw_text_preview": text[:300],
    }


# ============================================================
# Excel 填写函数
# ============================================================

def copy_template(template_path, output_path):
    """复制模板文件"""
    shutil.copy2(template_path, output_path)


def fill_excel(output_path, hotel_invoices, transport_invoices):
    """
    向 Excel 文件中填入发票数据
    hotel_invoices: 酒店发票列表
    transport_invoices: 交通发票列表
    """
    wb = openpyxl.load_workbook(output_path)
    ws = wb.active

    # ---- 计算需要插入的行数 ----
    needed_hotel_rows = max(len(hotel_invoices), 1)  # 至少保留1行模板行
    extra_hotel_rows = needed_hotel_rows - HOTEL_AREA_SIZE
    if extra_hotel_rows > 0:
        # 在酒店区域末尾插入行（在交通费表头之前）
        insert_before = TRANSPORT_START_ROW
        ws.insert_rows(insert_before, extra_hotel_rows)
        # 交通费起始行和底部起始行后移
        transport_start = TRANSPORT_START_ROW + extra_hotel_rows
        footer_start = FOOTER_START_ROW + extra_hotel_rows
    else:
        transport_start = TRANSPORT_START_ROW
        footer_start = FOOTER_START_ROW

    needed_transport_rows = max(len(transport_invoices), 1)
    extra_transport_rows = needed_transport_rows - TRANSPORT_AREA_SIZE
    if extra_transport_rows > 0:
        # 在交通费数据区域末尾插入行（在底部汇总区之前）
        insert_before = footer_start
        ws.insert_rows(insert_before, extra_transport_rows)
        # 底部起始行后移
        footer_start += extra_transport_rows

    # ---- 清除旧数据 ----
    # 清除酒店区域
    hotel_area_end = HOTEL_START_ROW + HOTEL_AREA_SIZE + max(0, extra_hotel_rows) - 1
    for row in range(HOTEL_START_ROW, hotel_area_end + 1):
        for col in range(1, 12):
            cell = ws.cell(row=row, column=col)
            if cell.value is not None and str(cell.value).strip():
                cell.value = None

    # 清除交通费区域
    transport_area_end = transport_start + TRANSPORT_AREA_SIZE + max(0, extra_transport_rows) - 1
    for row in range(transport_start, transport_area_end + 1):
        for col in range(1, 12):
            cell = ws.cell(row=row, column=col)
            if cell.value is not None and str(cell.value).strip():
                cell.value = None

    # ---- 填写酒店数据 ----
    for i, inv in enumerate(hotel_invoices):
        row = HOTEL_START_ROW + i

        # A: 序号
        ws.cell(row=row, column=1, value=i + 1)
        # B: 项目
        ws.cell(row=row, column=2, value=inv.get("project", "住宿费"))
        # C: 地区
        ws.cell(row=row, column=3, value=inv.get("city", ""))
        # D: 入住日期-年
        ws.cell(row=row, column=4, value=inv.get("year", ""))
        # E: 入住日期-月
        ws.cell(row=row, column=5, value=inv.get("month", ""))
        # F: 入住日期-日
        ws.cell(row=row, column=6, value=inv.get("day", ""))
        # G-I: 退房日期（留空，通常没有退房日期信息）
        # J: 天数
        days = inv.get("days", 1)
        ws.cell(row=row, column=10, value=days if days else 1)
        # K: 金额
        ws.cell(row=row, column=11, value=inv.get("amount", ""))

    # ---- 填写交通费数据 ----
    for i, inv in enumerate(transport_invoices):
        row = transport_start + i

        # A: 序号
        ws.cell(row=row, column=1, value=i + 1)
        # B: 项目
        ws.cell(row=row, column=2, value=inv.get("project", ""))
        # C: 地区
        ws.cell(row=row, column=3, value=inv.get("city", ""))
        # D: 年
        ws.cell(row=row, column=4, value=inv.get("year", ""))
        # E: 月
        ws.cell(row=row, column=5, value=inv.get("month", ""))
        # F: 日
        ws.cell(row=row, column=6, value=inv.get("day", ""))
        # G: 起点
        ws.cell(row=row, column=7, value=inv.get("departure", ""))
        # H: 终点
        ws.cell(row=row, column=8, value=inv.get("destination", ""))
        # I: 金额
        ws.cell(row=row, column=9, value=inv.get("amount", ""))
        # J: 备注
        ws.cell(row=row, column=10, value=inv.get("notes", ""))

    wb.save(output_path)


# ============================================================
# Streamlit UI
# ============================================================

st.title("📄 差旅费报销单 — 自动填写工具")
st.caption("上传电子发票 PDF，自动识别分类并填入 Excel 报销模板")

st.markdown("---")

# ---- 左侧：模板选择 ----
col1, col2 = st.columns([2, 1])

with col1:
    st.subheader("第一步：选择 Excel 模板")
    st.markdown("模板文件应为 **差旅费报销单.xlsx** 或 **差旅费明细表.xlsx**")

    # 自动检测桌面上的模板
    found_templates = []
    for name in TEMPLATE_NAMES:
        p = DESKTOP / name
        if p.exists():
            found_templates.append(p)

    template_path = None

    if found_templates:
        st.success(f"✅ 在桌面上找到 {len(found_templates)} 个模板文件")
        for tp in found_templates:
            st.code(str(tp))

        # 优先使用差旅费报销单，否则用差旅费明细表
        for name in TEMPLATE_NAMES:
            p = DESKTOP / name
            if p.exists():
                template_path = str(p)
                break
    else:
        st.warning("⚠️ 桌面上未找到模板文件，请手动上传")

    uploaded_template = st.file_uploader(
        "上传 Excel 模板（.xlsx）",
        type=["xlsx"],
        key="template_uploader",
        help="如果桌面上没有模板，请在此上传"
    )

    if uploaded_template:
        # 保存上传的模板到临时文件
        tmp_template = Path(tempfile.gettempdir()) / uploaded_template.name
        with open(tmp_template, "wb") as f:
            f.write(uploaded_template.getvalue())
        template_path = str(tmp_template)
        st.success(f"✅ 已加载模板: {uploaded_template.name}")

with col2:
    st.subheader("模板结构说明")
    st.markdown("""
    **上半部分 — 住宿费**
    - 酒店/住宿/房费 发票填这里
    - 序号 · 项目 · 地区 · 入住日期 · 天数 · 金额

    **下半部分 — 交通费**
    - 火车票/打车票 发票填这里
    - 序号 · 项目 · 地区 · 日期 · 起点 · 终点 · 金额 · 备注
    """)

st.markdown("---")

# ---- 上传 PDF ----
st.subheader("第二步：上传 PDF 发票")
st.markdown("拖拽 PDF 文件到下方区域，或点击浏览选择多个文件")

uploaded_pdfs = st.file_uploader(
    "上传电子发票 PDF（支持多选）",
    type=["pdf"],
    accept_multiple_files=True,
    key="pdf_uploader",
    help="可以一次性选择多个 PDF 文件，或拖拽到此处"
)

# ---- 初始化会话状态 ----
if 'extracted_invoices' not in st.session_state:
    st.session_state.extracted_invoices = None
if 'skipped_files' not in st.session_state:
    st.session_state.skipped_files = []
if 'error_files' not in st.session_state:
    st.session_state.error_files = []
if 'saved_template_path' not in st.session_state:
    st.session_state.saved_template_path = None

st.markdown("---")

# ---- 阶段一：提取数据 ----
if st.session_state.extracted_invoices is None:
    process_btn = st.button(
        "🚀 开始处理（提取数据）",
        type="primary",
        use_container_width=True,
        disabled=(not template_path or not uploaded_pdfs)
    )

    if not template_path:
        st.info("👆 请先选择或上传 Excel 模板")
    if not uploaded_pdfs:
        st.info("👆 请上传至少一个 PDF 发票文件")

    if process_btn and template_path and uploaded_pdfs:
        st.session_state.saved_template_path = template_path

        all_invoices = []
        skipped = []
        errors = []

        progress_bar = st.progress(0)
        status_text = st.empty()

        total = len(uploaded_pdfs)
        for idx, pdf_file in enumerate(uploaded_pdfs):
            status_text.text(f"正在提取: {pdf_file.name} ({idx + 1}/{total})")
            progress_bar.progress((idx + 1) / total)

            result = process_pdf(pdf_file.getvalue(), pdf_file.name)

            if result.get("error"):
                errors.append({"filename": pdf_file.name, "error": result["error"]})
            elif result.get("skip"):
                skipped.append({"filename": pdf_file.name, "reason": result["reason"]})
            else:
                all_invoices.append(result)

        progress_bar.progress(1.0)
        status_text.text("提取完成！请在下方逐张确认发票分类。")

        st.session_state.extracted_invoices = all_invoices
        st.session_state.skipped_files = skipped
        st.session_state.error_files = errors
        st.rerun()

# ---- 阶段二：人工确认 + 生成 Excel ----
if st.session_state.extracted_invoices is not None:
    invoices = st.session_state.extracted_invoices

    st.markdown("---")
    st.subheader("📋 第三步：确认发票分类")
    st.caption("请逐张核对发票信息，必要时修正「地区」和「分类」。确认无误后点击底部按钮生成 Excel。")

    if not invoices:
        st.warning("没有成功提取到发票数据。")
        if st.button("🔄 重新上传"):
            st.session_state.extracted_invoices = None
            st.session_state.skipped_files = []
            st.session_state.error_files = []
            st.rerun()
    else:
        # 表头 (7列)
        h_cols = st.columns([1.5, 1.1, 0.9, 1.6, 0.8, 1.1, 1.3])
        h_cols[0].markdown("**📎 文件名**")
        h_cols[1].markdown("**📅 日期**")
        h_cols[2].markdown("**📍 地区**")
        h_cols[3].markdown("**🧭 出发 → 到达**")
        h_cols[4].markdown("**💰 金额**")
        h_cols[5].markdown("**🤖 自动分类**")
        h_cols[6].markdown("**✏️ 修正分类**")
        st.divider()

        CATEGORY_OPTIONS = [
            "住宿费",
            "飞机票",
            "高铁/火车票",
            "打车票",
            "顺风车",
            "其他交通费",
        ]

        for i, inv in enumerate(invoices):
            date_str = ""
            if inv.get('year') and inv.get('month') and inv.get('day'):
                date_str = f"{inv['year']}-{str(inv['month']).zfill(2)}-{str(inv['day']).zfill(2)}"

            route_str = f"{inv.get('departure', '')} → {inv.get('destination', '')}"
            if route_str.strip() in ("→", ""):
                route_str = "—"

            amount_str = f"¥{inv['amount']:,.2f}" if inv.get('amount') else "—"

            auto_cat = inv.get('project', '其他交通费')
            extracted_city = inv.get('city', '')

            cols = st.columns([1.5, 1.1, 0.9, 1.6, 0.8, 1.1, 1.3])
            cols[0].markdown(f"**{inv['filename']}**")
            cols[1].markdown(date_str if date_str else "—")

            # 可编辑的地区文本框
            user_city = cols[2].text_input(
                "地区",
                value=extracted_city,
                key=f"city_{i}",
                label_visibility="collapsed",
                placeholder="城市"
            )

            cols[3].markdown(route_str)
            cols[4].markdown(amount_str)

            # 自动分类标签（6种）
            if "飞机" in auto_cat:
                cols[5].info(f"✈️ {auto_cat}")
            elif "火车" in auto_cat or "高铁" in auto_cat:
                cols[5].info(f"🚄 {auto_cat}")
            elif "住宿" in auto_cat:
                cols[5].warning(f"🏨 {auto_cat}")
            elif "顺风车" in auto_cat:
                cols[5].success(f"🚗 {auto_cat}")
            elif "打车" in auto_cat:
                cols[5].success(f"🚕 {auto_cat}")
            else:
                cols[5].info(f"🔖 {auto_cat}")

            # 修正分类下拉框
            default_idx = CATEGORY_OPTIONS.index(auto_cat) if auto_cat in CATEGORY_OPTIONS else 5
            user_cat = cols[6].selectbox(
                "修正分类",
                CATEGORY_OPTIONS,
                index=default_idx,
                key=f"invoice_cat_{i}",
                label_visibility="collapsed"
            )
            st.session_state.extracted_invoices[i]['user_category'] = user_cat

            # 原文预览（可折叠）
            with st.expander(f"📝 原文预览: {inv['filename']}", expanded=False):
                preview = inv.get('raw_text_preview', '')
                st.text_area(
                    "PDF 提取文本",
                    value=preview[:200],
                    height=120,
                    disabled=True,
                    key=f"preview_{i}",
                    label_visibility="collapsed"
                )

        st.markdown("---")

        # 操作按钮
        btn_col1, btn_col2 = st.columns([2, 1])
        with btn_col1:
            if st.button("📥 确认分类并生成 Excel", type="primary", use_container_width=True):
                hotel_invoices = []
                transport_invoices = []

                for i, inv in enumerate(invoices):
                    user_cat = inv.get('user_category', inv.get('project', '其他交通费'))
                    inv['project'] = user_cat

                    # 读取用户编辑的地区
                    edited_city = st.session_state.get(f"city_{i}", inv.get('city', ''))
                    inv['city'] = edited_city

                    if user_cat == '住宿费':
                        inv['type'] = 'hotel'
                        if not inv.get('days'):
                            inv['days'] = 1
                        hotel_invoices.append(inv)
                    else:
                        # 其余 5 类全部填入交通费区域（下半部分）
                        transport_invoices.append(inv)

                output_path = str(DESKTOP / OUTPUT_NAME)
                saved_tpl = st.session_state.saved_template_path

                try:
                    copy_template(saved_tpl, output_path)
                    fill_excel(output_path, hotel_invoices, transport_invoices)
                    st.success(f"✅ Excel 已生成: **{output_path}**")

                    st.markdown("---")
                    st.subheader("📊 生成结果")

                    if hotel_invoices:
                        st.markdown("**🏨 住宿费（上半部分）**")
                        h_data = []
                        for idx, inv in enumerate(hotel_invoices):
                            h_data.append({
                                "序号": idx + 1,
                                "地区": inv.get('city', ''),
                                "日期": f"{inv.get('year','')}-{str(inv.get('month','')).zfill(2)}-{str(inv.get('day','')).zfill(2)}",
                                "天数": inv.get('days', 1),
                                "金额": f"¥{inv.get('amount', '')}",
                                "文件": inv['filename'],
                            })
                        st.dataframe(h_data, use_container_width=True, hide_index=True)

                    if transport_invoices:
                        st.markdown("**🚕 交通费（下半部分）**")
                        t_data = []
                        for idx, inv in enumerate(transport_invoices):
                            t_data.append({
                                "序号": idx + 1,
                                "类型": inv['project'],
                                "地区": inv.get('city', ''),
                                "日期": f"{inv.get('year','')}-{str(inv.get('month','')).zfill(2)}-{str(inv.get('day','')).zfill(2)}",
                                "起点": inv.get('departure', ''),
                                "终点": inv.get('destination', ''),
                                "金额": f"¥{inv.get('amount', '')}",
                                "文件": inv['filename'],
                            })
                        st.dataframe(t_data, use_container_width=True, hide_index=True)

                    col_a, col_b, col_c = st.columns(3)
                    with col_a:
                        st.metric("住宿费", len(hotel_invoices))
                    with col_b:
                        st.metric("交通费", len(transport_invoices))
                    with col_c:
                        st.metric("跳过/异常", len(st.session_state.skipped_files) + len(st.session_state.error_files))

                    st.success(f"🎉 完成！请到桌面查看 **{OUTPUT_NAME}**")

                except Exception as e:
                    st.error(f"❌ 生成 Excel 失败: {e}")
                    st.code(traceback.format_exc())

        with btn_col2:
            if st.button("🔄 重新上传", use_container_width=True):
                st.session_state.extracted_invoices = None
                st.session_state.skipped_files = []
                st.session_state.error_files = []
                st.rerun()

        # 跳过的文件
        if st.session_state.skipped_files:
            with st.expander(f"⏭️ 已跳过 {len(st.session_state.skipped_files)} 个行程单", expanded=False):
                for s in st.session_state.skipped_files:
                    st.info(f"📎 {s['filename']} — {s['reason']}")

        # 错误文件
        if st.session_state.error_files:
            with st.expander(f"⚠️ {len(st.session_state.error_files)} 个文件处理异常", expanded=True):
                for e in st.session_state.error_files:
                    st.warning(f"📎 {e['filename']} — {e['error']}")

st.markdown("---")
st.caption('💡 提示：行程单（文件名或内容含"行程单"）会自动跳过。扫描图片类 PDF 会提示不支持。上传 PDF 后先提取数据，逐张确认分类后再生成 Excel。')
