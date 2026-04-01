#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
财经早报生成器 - 最终版 v2.2
Word版本改为色块形式，类似网页样式，提升可读性
"""

import os
import requests
from datetime import datetime, timedelta
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import parse_xml

# ============ 配置 ============
PUSHPLUS_TOKEN = os.environ.get('PUSHPLUS_TOKEN', '645bacaf67b54330a3da29b0ff97d81a')
PUSHPLUS_URL = 'http://www.pushplus.plus/send'
SAVE_DIR = os.environ.get('SAVE_DIR', 'output')

# 确保保存目录存在
os.makedirs(SAVE_DIR, exist_ok=True)

# ============ 配色方案 ============
COLORS = {
    'title_blue': '#0066CC',
    'red': '#DC143C',
    'green': '#228B22',
    'orange': '#FF8C00',
    'gold': '#DAA520',
    'gray': '#808080',
}

def hex_to_rgb(hex_color):
    hex_color = hex_color.lstrip('#')
    return RGBColor(int(hex_color[0:2], 16), int(hex_color[2:4], 16), int(hex_color[4:6], 16))

# ============ 动态获取日期 ============
def get_today_info():
    """获取今天的日期信息"""
    today = datetime.now()
    weekday_list = ['星期一', '星期二', '星期三', '星期四', '星期五', '星期六', '星期日']
    return {
        'date': today.strftime('%Y年%m月%d日'),
        'weekday': weekday_list[today.weekday()],
        'date_str': today.strftime('%Y%m%d')
    }

# 获取今日信息
today_info = get_today_info()
REPORT_DATE = today_info['date']
WEEKDAY = today_info['weekday']
DATE_STR = today_info['date_str']

GLOBAL_MARKET = [
    {"name": "美股三大指数", "data": "道指+0.56% 纳指+0.87% 标普+0.67%", "logic": "美联储放鸽+科技股财报超预期", "effect": "风险偏好回升，利好AI产业链", "impact": "↑ 利好", "stars": "★★★", "bg_color": "FFF8F0", "border_color": "FF8C00", "impact_color": "DC143C"},
    {"name": "美元指数", "data": "104.2(-0.15%)", "logic": "美元走弱→北向资金回流", "effect": "人民币汇率企稳", "impact": "↑ 利好", "stars": "★★★", "bg_color": "F0F8FF", "border_color": "4169E1", "impact_color": "DC143C"},
    {"name": "黄金价格", "data": "$2265(+0.30%) 创历史新高", "logic": "地缘风险+央行购金+降息预期", "effect": "黄金股业绩预期大幅上修", "impact": "↑ 重大利好", "stars": "★★★★★", "bg_color": "FFF0F5", "border_color": "DC143C", "impact_color": "DC143C"},
    {"name": "原油价格", "data": "WTI $83.5(+1.2%)", "logic": "OPEC+减产+中东局势", "effect": "通胀预期升温", "impact": "→ 警示", "stars": "★★★", "bg_color": "FFF8F0", "border_color": "FF8C00", "impact_color": "FF8C00"},
    {"name": "美债收益率", "data": "10年期4.25%(+0.08%)", "logic": "通胀担忧+降息预期降温", "effect": "成长股估值承压", "impact": "↓ 偏空", "stars": "★★★", "bg_color": "F0FFF0", "border_color": "228B22", "impact_color": "228B22"},
]

POLICY_NEWS = [
    {"title": "工信部发布AI产业指导意见", "content": "明确算力基建、大模型、智能终端三大方向", "effect": "AI产业链受益", "view": "科技成长主线确立", "impact": "↑ 重大利好", "stars": "★★★★★", "bg_color": "E6FFE6", "border_color": "228B22", "impact_color": "DC143C"},
    {"title": "央行开展1000亿逆回购", "content": "净回笼200亿", "effect": "短期资金面趋紧", "view": "货币政策中性偏紧", "impact": "→ 中性偏空", "stars": "★★", "bg_color": "F0F8FF", "border_color": "4169E1", "impact_color": "4169E1"},
    {"title": "证监会优化再融资规则", "content": "支持科技创新企业融资", "effect": "利好创业板、科创板", "view": "科技股融资环境改善", "impact": "↑ 利好", "stars": "★★★★", "bg_color": "E6FFE6", "border_color": "228B22", "impact_color": "DC143C"},
    {"title": "一线城市限购优化传闻", "content": "政策落地预期升温", "effect": "若落地将提振地产链", "view": "等待政策明确信号", "impact": "→ 潜在利好", "stars": "★★", "bg_color": "FFF8DC", "border_color": "DAA520", "impact_color": "DAA520"},
    {"title": "美联储会议纪要偏鹰", "content": "暗示年内降息次数可能减少", "effect": "外资流出压力增加", "view": "高估值板块承压", "impact": "↓ 偏空", "stars": "★★★", "bg_color": "F0FFF0", "border_color": "228B22", "impact_color": "228B22"},
]

CAPITAL_DATA = [
    {"indicator": "两市成交额", "value": "11323亿", "impact": "↑ 利好", "analysis": "维持万亿以上，量能健康"},
    {"indicator": "北向资金", "value": "净卖出15.5亿", "impact": "↓ 偏空", "analysis": "尾盘回流明显"},
    {"indicator": "融资余额", "value": "15234亿", "impact": "↑ 利好", "analysis": "杠杆资金积极入场"},
    {"indicator": "涨跌家数比", "value": "2856:1987", "impact": "↑ 利好", "analysis": "涨多跌少，情绪偏暖"},
]

FUND_FLOW = {
    "inflow": [("AI算力", "+45亿"), ("黄金", "+28亿"), ("军工", "+18亿")],
    "outflow": [("新能源", "-32亿"), ("白酒", "-15亿")],
    "analysis": "机构调仓从高估值消费转向政策驱动成长+周期涨价品种"
}

KEY_STOCKS = [
    {"name": "中兵红箭", "code": "000519", "price": "17.28元", "target": "18.5元(+7%)", "stop": "16.5元", "tag": "重点关注", "border_color": "0066CC", "bg_color": "F0F8FF", "tag_bg": "0066CC", "analysis": "股价在16-17.5元区间震荡，多次试探压力位，筹码趋于集中", "factors": ["政策面：国防预算增长7.2%，军工进入采购周期", "资金面：机构调研增加，Q4持仓环比提升", "基本面：超硬材料扭亏，军工订单饱满，PE仅25倍", "技术面：震荡整理，等待突破"], "suggestion": "突破17.5元轻仓跟进，回踩17元加仓，止损16.5元"},
    {"name": "赤峰黄金", "code": "600988", "price": "23.85元", "target": "26.0元(+9%)", "stop": "22.5元", "tag": "强烈推荐", "border_color": "DC143C", "bg_color": "FFFAFA", "tag_bg": "DC143C", "analysis": "突破22-24元平台创两年新高，量价配合良好，MACD金叉向上", "factors": ["政策面：央行连续17个月增持黄金，去美元化趋势", "资金面：北向资金连续5日净流入", "基本面：金价创历史新高，Q1业绩预增50%+", "技术面：突破平台+MACD金叉+量价齐升"], "suggestion": "回踩23.5元积极介入，突破25元加仓，止损22.5元"},
    {"name": "航天电子", "code": "600879", "price": "13.85元", "target": "14.2元(+2.5%)", "stop": "13.2元", "tag": "观望", "border_color": "888888", "bg_color": "F9F9F9", "tag_bg": "888888", "analysis": "13.5-14元横盘整理，波动率低，成交量萎缩，缺乏催化剂", "factors": ["政策面：航天军工景气回升，但非龙头", "资金面：机构关注度一般", "基本面：治理优化，但短期无业绩催化", "技术面：横盘整理，等待方向"], "suggestion": "暂不介入，观望为主，突破14元可轻仓试盘"},
]

PLATFORM_STOCKS = [
    {"name": "新易盛", "code": "300502", "industry": "AI算力", "buy": "125.0元", "target": "145.0元(+16%)", "stop": "118.0元", "border_color": "FF8C00", "bg_color": "FFFAF0", "tag_bg": "FF8C00", "core_view": "800G光模块放量在即，英伟达核心供应商", "key_logic": "AI基建+800G放量+毛利率提升", "risks": "AI投资不及预期、价格竞争"},
    {"name": "珀莱雅", "code": "603605", "industry": "化妆品", "buy": "95.0元", "target": "110.0元(+16%)", "stop": "90.0元", "border_color": "DC143C", "bg_color": "FFFAFA", "tag_bg": "DC143C", "core_view": "国货美妆龙头，线上渠道优势显著", "key_logic": "消费复苏+国货替代+渠道红利", "risks": "消费复苏不及预期、竞争加剧"},
    {"name": "药明康德", "code": "603259", "industry": "CXO", "buy": "48.5元", "target": "56.0元(+15%)", "stop": "45.0元", "border_color": "0066CC", "bg_color": "F0F8FF", "tag_bg": "0066CC", "core_view": "CXO龙头触底反弹，订单回暖", "key_logic": "融资回暖+订单恢复+估值低位", "risks": "地缘政治、订单恢复不及预期"},
    {"name": "宁德时代", "code": "300750", "industry": "新能源", "buy": "210.0元", "target": "240.0元(+14%)", "stop": "195.0元", "border_color": "228B22", "bg_color": "F0FFF0", "tag_bg": "228B22", "core_view": "动力电池龙头，海外产能放量", "key_logic": "海外订单+产能提升+成本下降", "risks": "价格战、海外政策不确定"},
    {"name": "招商银行", "code": "600036", "industry": "银行", "buy": "38.0元", "target": "42.0元(+11%)", "stop": "36.0元", "border_color": "DAA520", "bg_color": "FFFAF0", "tag_bg": "DAA520", "core_view": "零售银行龙头，股息率超5%", "key_logic": "高股息+资产质量稳健+估值修复", "risks": "息差收窄、宏观经济下行"},
]

def set_cell_shading(cell, color_hex):
    """设置单元格背景色"""
    from docx.oxml.ns import nsdecls
    color_hex = color_hex.lstrip('#')
    shading_xml = parse_xml(r'<w:shd {} w:fill="{}"/>'.format(nsdecls('w'), color_hex))
    cell._tc.get_or_add_tcPr().append(shading_xml)

def set_cell_border_left(cell, color_hex, size="24"):
    """设置单元格左边框"""
    from docx.oxml.ns import nsdecls
    color_hex = color_hex.lstrip('#')
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(
        r'<w:tcBorders {}><w:left w:val="single" w:sz="{}" w:color="{}"/></w:tcBorders>'
        .format(nsdecls('w'), size, color_hex)
    )
    tcPr.append(tcBorders)

def set_cell_border_all(cell, color_hex, size="18"):
    """设置单元格四周边框"""
    from docx.oxml.ns import nsdecls
    color_hex = color_hex.lstrip('#')
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(
        r'<w:tcBorders {}>'
        r'<w:top w:val="single" w:sz="{}" w:color="{}"/>'
        r'<w:left w:val="single" w:sz="{}" w:color="{}"/>'
        r'<w:bottom w:val="single" w:sz="{}" w:color="{}"/>'
        r'<w:right w:val="single" w:sz="{}" w:color="{}"/>'
        r'</w:tcBorders>'.format(nsdecls('w'), size, color_hex, size, color_hex, size, color_hex, size, color_hex)
    )
    tcPr.append(tcBorders)

def add_section_title(doc, title, color="0066CC"):
    """添加章节标题"""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run(title)
    run.bold = True
    run.font.size = Pt(14)
    run.font.color.rgb = hex_to_rgb(color)

def add_market_block(doc, item):
    """添加市场数据色块"""
    table = doc.add_table(rows=1, cols=1)
    table.style = 'Table Grid'
    cell = table.cell(0, 0)
    
    set_cell_shading(cell, item['bg_color'])
    set_cell_border_left(cell, item['border_color'], "36")
    
    # 标题行
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    title_run = p.add_run(f"【{item['name']}】")
    title_run.bold = True
    title_run.font.size = Pt(11)
    title_run.font.color.rgb = RGBColor(51, 51, 51)
    
    impact_run = p.add_run(f"  {item['impact']} {item['stars']}")
    impact_run.bold = True
    impact_run.font.size = Pt(11)
    impact_run.font.color.rgb = hex_to_rgb(item['impact_color'])
    
    # 数据
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    data_run = p.add_run(f"数据：{item['data']}")
    data_run.font.size = Pt(10)
    data_run.font.color.rgb = RGBColor(0, 0, 0)
    
    # 逻辑
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(1)
    logic_label = p.add_run("逻辑：")
    logic_label.bold = True
    logic_label.font.size = Pt(10)
    logic_label.font.color.rgb = RGBColor(102, 102, 102)
    logic_text = p.add_run(item['logic'])
    logic_text.font.size = Pt(10)
    logic_text.font.color.rgb = RGBColor(0, 0, 0)
    
    # 影响
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(1)
    effect_label = p.add_run("对A股影响：")
    effect_label.bold = True
    effect_label.font.size = Pt(10)
    effect_label.font.color.rgb = RGBColor(102, 102, 102)
    effect_text = p.add_run(item['effect'])
    effect_text.font.size = Pt(10)
    effect_text.font.color.rgb = RGBColor(0, 0, 0)

def add_policy_block(doc, item):
    """添加政策色块"""
    table = doc.add_table(rows=1, cols=1)
    table.style = 'Table Grid'
    cell = table.cell(0, 0)
    
    set_cell_shading(cell, item['bg_color'])
    set_cell_border_left(cell, item['border_color'], "36")
    
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    title_run = p.add_run(f"【{item['title']}】")
    title_run.bold = True
    title_run.font.size = Pt(11)
    title_run.font.color.rgb = RGBColor(51, 51, 51)
    
    impact_run = p.add_run(f"  {item['impact']} {item['stars']}")
    impact_run.bold = True
    impact_run.font.size = Pt(11)
    impact_run.font.color.rgb = hex_to_rgb(item['impact_color'])
    
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    content_run = p.add_run(item['content'])
    content_run.font.size = Pt(10)
    content_run.font.color.rgb = RGBColor(0, 0, 0)
    
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(1)
    effect_label = p.add_run("影响：")
    effect_label.bold = True
    effect_label.font.size = Pt(10)
    effect_label.font.color.rgb = RGBColor(102, 102, 102)
    effect_text = p.add_run(item['effect'])
    effect_text.font.size = Pt(10)
    effect_text.font.color.rgb = RGBColor(0, 0, 0)
    
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(1)
    view_label = p.add_run("观点：")
    view_label.bold = True
    view_label.font.size = Pt(10)
    view_label.font.color.rgb = RGBColor(102, 102, 102)
    view_text = p.add_run(item['view'])
    view_text.font.size = Pt(10)
    view_text.font.color.rgb = RGBColor(0, 0, 0)

def add_stock_card(doc, stock):
    """添加个股卡片"""
    table = doc.add_table(rows=1, cols=1)
    table.style = 'Table Grid'
    cell = table.cell(0, 0)
    
    set_cell_shading(cell, stock['bg_color'])
    set_cell_border_all(cell, stock['border_color'], "24")
    
    # 名称和标签
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(3)
    name_run = p.add_run(f"{stock['name']} ({stock['code']})")
    name_run.bold = True
    name_run.font.size = Pt(12)
    name_run.font.color.rgb = hex_to_rgb(stock['border_color'])
    
    tag_run = p.add_run(f"  [{stock['tag']}]")
    tag_run.bold = True
    tag_run.font.size = Pt(10)
    tag_run.font.color.rgb = hex_to_rgb(stock['tag_bg'])
    
    # 价格信息
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    price_run = p.add_run(f"昨收：{stock['price']} | 目标：{stock['target']} | 止损：{stock['stop']}")
    price_run.font.size = Pt(10)
    price_run.font.color.rgb = RGBColor(0, 0, 0)
    
    # 走势分析
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    analysis_label = p.add_run("走势分析：")
    analysis_label.bold = True
    analysis_label.font.size = Pt(10)
    analysis_label.font.color.rgb = RGBColor(51, 51, 51)
    
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    analysis_text = p.add_run(stock['analysis'])
    analysis_text.font.size = Pt(9)
    analysis_text.font.color.rgb = RGBColor(85, 85, 85)
    
    # 四要素
    for factor in stock['factors']:
        p = cell.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.left_indent = Inches(0.1)
        factor_run = p.add_run(f"• {factor}")
        factor_run.font.size = Pt(9)
        factor_run.font.color.rgb = RGBColor(0, 0, 0)
    
    # 操作建议
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    suggestion_label = p.add_run("操作建议：")
    suggestion_label.bold = True
    suggestion_label.font.size = Pt(10)
    suggestion_label.font.color.rgb = hex_to_rgb(stock['border_color'])
    
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    suggestion_text = p.add_run(stock['suggestion'])
    suggestion_text.font.size = Pt(9)
    suggestion_text.font.color.rgb = RGBColor(0, 0, 0)

def add_platform_card(doc, stock):
    """添加平台突破金股卡片"""
    table = doc.add_table(rows=1, cols=1)
    table.style = 'Table Grid'
    cell = table.cell(0, 0)
    
    set_cell_shading(cell, stock['bg_color'])
    set_cell_border_all(cell, stock['border_color'], "24")
    
    # 名称和行业
    p = cell.paragraphs[0]
    name_run = p.add_run(f"{stock['name']} ({stock['code']})")
    name_run.bold = True
    name_run.font.size = Pt(11)
    name_run.font.color.rgb = hex_to_rgb(stock['border_color'])
    
    tag_run = p.add_run(f"  [{stock['industry']}]")
    tag_run.bold = True
    tag_run.font.size = Pt(9)
    tag_run.font.color.rgb = hex_to_rgb(stock['tag_bg'])
    
    # 价格
    p = cell.add_paragraph()
    price_run = p.add_run(f"买入：{stock['buy']} | 目标：{stock['target']} | 止损：{stock['stop']}")
    price_run.font.size = Pt(9)
    price_run.font.color.rgb = RGBColor(0, 0, 0)
    
    # 核心观点
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    view_label = p.add_run("核心观点：")
    view_label.bold = True
    view_label.font.size = Pt(9)
    view_label.font.color.rgb = RGBColor(51, 51, 51)
    view_text = p.add_run(stock['core_view'])
    view_text.font.size = Pt(9)
    view_text.font.color.rgb = RGBColor(85, 85, 85)
    
    # 逻辑和风险
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(3)
    logic_label = p.add_run("逻辑：")
    logic_label.bold = True
    logic_label.font.size = Pt(9)
    logic_label.font.color.rgb = hex_to_rgb(stock['border_color'])
    logic_text = p.add_run(stock['key_logic'])
    logic_text.font.size = Pt(9)
    logic_text.font.color.rgb = RGBColor(0, 0, 0)
    
    p = cell.add_paragraph()
    risk_label = p.add_run("风险：")
    risk_label.bold = True
    risk_label.font.size = Pt(9)
    risk_label.font.color.rgb = RGBColor(220, 20, 60)
    risk_text = p.add_run(stock['risks'])
    risk_text.font.size = Pt(9)
    risk_text.font.color.rgb = RGBColor(0, 0, 0)

def generate_word_report():
    """生成Word报告（色块形式）"""
    doc = Document()
    
    # 设置默认字体
    doc.styles['Normal'].font.name = 'Microsoft YaHei'
    doc.styles['Normal']._element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')
    
    # 标题
    title = doc.add_heading('【3分钟精研】财经早报', level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title.runs[0]
    title_run.font.color.rgb = RGBColor(0, 102, 204)
    title_run.font.size = Pt(20)
    title_run.font.name = 'Microsoft YaHei'
    title_run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')
    
    # 日期
    date_p = doc.add_paragraph()
    date_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    date_run = date_p.add_run(f'{REPORT_DATE} {WEEKDAY} | 资深分析师观点')
    date_run.font.size = Pt(12)
    date_run.font.color.rgb = RGBColor(0, 0, 0)
    date_run.font.name = 'Microsoft YaHei'
    date_run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')
    
    doc.add_paragraph()
    
    # 一、全球市场
    add_section_title(doc, '一、全球市场速览与涨跌逻辑', '0066CC')
    for item in GLOBAL_MARKET:
        add_market_block(doc, item)
    
    # 二、国内政策
    add_section_title(doc, '二、国内政策与事件解读', '0066CC')
    for item in POLICY_NEWS:
        add_policy_block(doc, item)
    
    # 三、资金面
    add_section_title(doc, '三、A股资金面与情绪分析', '0066CC')
    
    # 资金数据表格
    table = doc.add_table(rows=1, cols=4)
    table.style = 'Light Grid Accent 1'
    hdr_cells = table.rows[0].cells
    headers = ['指标', '数据', '影响', '分析师解读']
    for i, header in enumerate(headers):
        hdr_cells[i].text = header
        for paragraph in hdr_cells[i].paragraphs:
            for run in paragraph.runs:
                run.font.bold = True
                run.font.size = Pt(10)
    
    for item in CAPITAL_DATA:
        row_cells = table.add_row().cells
        row_cells[0].text = item['indicator']
        row_cells[1].text = item['value']
        row_cells[2].text = item['impact']
        row_cells[3].text = item['analysis']
        for cell in row_cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(9)
    
    # 资金流向
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.add_run('资金流向：').bold = True
    for name, val in FUND_FLOW['inflow']:
        run = p.add_run(f" ↑ {name}({val})")
        run.font.color.rgb = RGBColor(220, 20, 60)
    for name, val in FUND_FLOW['outflow']:
        run = p.add_run(f" ↓ {name}({val})")
        run.font.color.rgb = RGBColor(34, 139, 34)
    
    p = doc.add_paragraph()
    p.add_run('分析师观点：').bold = True
    p.add_run(FUND_FLOW['analysis'])
    
    # 四、行情预测
    add_section_title(doc, '四、今日股市行情预测与策略', 'DC143C')
    
    # 行情预测色块
    table = doc.add_table(rows=1, cols=1)
    table.style = 'Table Grid'
    cell = table.cell(0, 0)
    set_cell_shading(cell, 'FFF5F5')
    set_cell_border_all(cell, 'DC143C', "36")
    
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(3)
    title_run = p.add_run('大势研判：震荡上行概率大')
    title_run.bold = True
    title_run.font.size = Pt(12)
    title_run.font.color.rgb = RGBColor(220, 20, 60)
    
    rating_run = p.add_run('  ↑ 看涨 ★★★★')
    rating_run.bold = True
    rating_run.font.size = Pt(12)
    rating_run.font.color.rgb = RGBColor(220, 20, 60)
    
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    forecast_text = p.add_run('预计今日A股高开震荡，沪指运行区间3350-3385点。隔夜美股全线收涨，国内AI产业政策落地，融资余额持续增加，多重利好支撑开盘。')
    forecast_text.font.size = Pt(10)
    forecast_text.font.color.rgb = RGBColor(0, 0, 0)
    
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    key_label = p.add_run('关键点位：')
    key_label.bold = True
    key_label.font.size = Pt(10)
    key_text = p.add_run('强支撑3340 | 支撑3350 | 压力3385 | 强压3400')
    key_text.font.size = Pt(10)
    key_text.font.color.rgb = RGBColor(0, 0, 0)
    
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    scene_label = p.add_run('情景分析：')
    scene_label.bold = True
    scene_label.font.size = Pt(10)
    
    scenes = [
        ('情景A(50%)：', '高开震荡，收于3370附近', 'DC143C'),
        ('情景B(30%)：', '放量突破3385，收于3390上方', 'FF8C00'),
        ('情景C(20%)：', '冲高回落，收于3360下方', '228B22'),
    ]
    for scene_title, scene_desc, color in scenes:
        p = cell.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.left_indent = Inches(0.1)
        scene_title_run = p.add_run(scene_title)
        scene_title_run.bold = True
        scene_title_run.font.size = Pt(10)
        scene_title_run.font.color.rgb = hex_to_rgb(color)
        scene_desc_run = p.add_run(scene_desc)
        scene_desc_run.font.size = Pt(10)
        scene_desc_run.font.color.rgb = RGBColor(0, 0, 0)
    
    # 操作策略（底部色块）
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    strategy_run = p.add_run('操作策略：仓位6-7成 | 进攻：AI算力/黄金/军工 | 防守：高股息红利')
    strategy_run.bold = True
    strategy_run.font.size = Pt(11)
    strategy_run.font.color.rgb = RGBColor(220, 20, 60)
    
    # 五、重点个股
    add_section_title(doc, '五、重点个股深度分析', 'DC143C')
    for stock in KEY_STOCKS:
        add_stock_card(doc, stock)
        doc.add_paragraph()
    
    # 六、平台突破金股
    add_section_title(doc, '六、平台突破金股推荐', 'DC143C')
    p = doc.add_paragraph()
    p.add_run('选股标准：平台整理≥10日，振幅≤15%，量能萎缩30-50%，MACD金叉/即将金叉，业绩预增≥30%').font.size = Pt(9)
    
    for stock in PLATFORM_STOCKS:
        add_platform_card(doc, stock)
        doc.add_paragraph()
    
    # 结尾
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    disclaimer = p.add_run('本报告基于公开信息综合分析，仅供参考，不构成投资建议 | 股市有风险，投资需谨慎')
    disclaimer.font.size = Pt(9)
    disclaimer.font.color.rgb = RGBColor(0, 0, 0)
    
    # 保存
    filename = f"{DATE_STR}_财经早报.docx"
    filepath = os.path.join(SAVE_DIR, filename)
    doc.save(filepath)
    return filepath

def generate_html_content():
    """生成HTML格式的微信推送内容"""
    
    html = f'''<div style="font-family:Microsoft YaHei, sans-serif; max-width:600px; line-height:1.6;" deep="3">
<h2 style="color:#0066CC; text-align:center; margin-bottom:5px; font-size:16px;">【3分钟精研】财经早报</h2>
<p style="color:#000000; text-align:center; font-size:14px; margin-top:0;">{REPORT_DATE} {WEEKDAY} | 资深分析师观点</p>
<hr style="border:1px solid #eee; margin:10px 0;">

<h3 style="color:#0066CC; font-size:16px; margin:15px 0 8px 0;">一、全球市场速览与涨跌逻辑</h3>'''
    
    for item in GLOBAL_MARKET:
        html += f'''<div style="background:#{item['bg_color']}; padding:10px; border-left:4px solid #{item['border_color']}; margin:8px 0;">
<b style="color:#333;">{item['name']}</b>
<span style="color:#{item['impact_color']}; font-weight:bold; float:right;">{item['impact']} {item['stars']}</span>
<div style="clear:both;"></div>
<p style="margin:5px 0; font-size:12px; color:#000000;">
<b>数据：</b>{item['data']}<br>
<b>逻辑：</b>{item['logic']}<br>
<b>对A股影响：</b>{item['effect']}
</p></div>'''
    
    html += '<h3 style="color:#0066CC; font-size:16px; margin:15px 0 8px 0;">二、国内政策与事件解读</h3>'
    for item in POLICY_NEWS:
        html += f'''<div style="background:#{item['bg_color']}; padding:10px; border-left:4px solid #{item['border_color']}; margin:8px 0;">
<b style="color:#333;">{item['title']}</b>
<span style="color:#{item['impact_color']}; font-weight:bold; float:right;">{item['impact']} {item['stars']}</span>
<div style="clear:both;"></div>
<p style="margin:5px 0; font-size:12px; color:#000000;">
{item['content']}<br>
<b>影响：</b>{item['effect']}<br>
<b>观点：</b>{item['view']}
</p></div>'''
    
    html += '<h3 style="color:#0066CC; font-size:16px; margin:15px 0 8px 0;">三、A股资金面与情绪分析</h3>'
    html += '<table style="width:100%; font-size:12px; border-collapse:collapse; margin:10px 0;">'
    html += '<tr style="background:#E8F4FD;"><th style="padding:8px; border:1px solid #ddd;">指标</th><th style="padding:8px; border:1px solid #ddd;">数据</th><th style="padding:8px; border:1px solid #ddd;">影响</th><th style="padding:8px; border:1px solid #ddd;">分析师解读</th></tr>'
    
    for item in CAPITAL_DATA:
        impact_color = "DC143C" if "利好" in item['impact'] else "228B22"
        html += f'''<tr>
<td style="padding:8px; border:1px solid #ddd;">{item['indicator']}</td>
<td style="padding:8px; border:1px solid #ddd; color:#DC143C; font-weight:bold;">{item['value']}</td>
<td style="padding:8px; border:1px solid #ddd;"><span style="color:#{impact_color}; font-weight:bold;">{item['impact']}</span></td>
<td style="padding:8px; border:1px solid #ddd; font-size:11px;">{item['analysis']}</td>
</tr>'''
    html += '</table>'
    
    html += '<div style="background:#f5f5f5; padding:10px; border-radius:5px; margin:10px 0;">'
    html += '<b style="color:#333; font-size:12px;">资金流向：</b>'
    for name, val in FUND_FLOW['inflow']:
        html += f'<span style="color:#DC143C; font-size:12px;">↑ {name}({val})</span>&nbsp;'
    html += '<br>'
    for name, val in FUND_FLOW['outflow']:
        html += f'<span style="color:#228B22; font-size:12px;">↓ {name}({val})</span>&nbsp;'
    html += f'<p style="margin:8px 0 0 0; font-size:11px; color:#000000;"><b>分析师观点：</b>{FUND_FLOW["analysis"]}</p></div>'
    
    html += '''<h3 style="color:#DC143C; font-size:17px; margin:15px 0 8px 0;">四、今日股市行情预测与策略</h3>
<div style="background:#FFF5F5; padding:12px; border:2px solid #DC143C; border-radius:5px; margin:10px 0;">
<b style="color:#DC143C; font-size:14px;">大势研判：震荡上行概率大</b>
<span style="color:#DC143C; font-weight:bold; float:right;">↑ 看涨 ★★★★</span>
<div style="clear:both;"></div>
<p style="margin:8px 0; font-size:12px; color:#000000;">
预计今日A股高开震荡，沪指运行区间<b>3350-3385点</b>。隔夜美股全线收涨，国内AI产业政策落地，融资余额持续增加，多重利好支撑开盘。
</p>
<b style="color:#333; font-size:12px;">关键点位：</b>
<span style="color:#228B22; font-size:12px; font-weight:bold;">强支撑3340</span>
<span style="color:#228B22; font-size:12px; margin-left:10px;">支撑3350</span>
<span style="color:#DC143C; font-size:12px; margin-left:15px; font-weight:bold;">压力3385</span>
<span style="color:#DC143C; font-size:12px; margin-left:10px;">强压3400</span>
<p style="margin:10px 0 5px 0; font-size:12px;">
<b>情景分析：</b><br>
<span style="color:#DC143C; font-weight:bold;">情景A(50%)：</span>高开震荡，收于3370附近<br>
<span style="color:#FF8C00; font-weight:bold;">情景B(30%)：</span>放量突破3385，收于3390上方<br>
<span style="color:#228B22; font-weight:bold;">情景C(20%)：</span>冲高回落，收于3360下方
</p>
<div style="background:#DC143C; color:white; padding:8px; text-align:center; border-radius:3px; margin-top:10px;">
<b>操作策略：仓位6-7成 | 进攻：AI算力/黄金/军工 | 防守：高股息红利</b>
</div></div>'''
    
    html += '<h3 style="color:#DC143C; font-size:17px; margin:15px 0 8px 0;">五、重点个股深度分析</h3>'
    
    for stock in KEY_STOCKS:
        factors_html = ""
        for factor in stock['factors']:
            factors_html += f'<span style="color:#{stock["border_color"]}; font-weight:bold;">•</span> {factor}<br>'
        
        html += f'''<div style="border:3px solid #{stock['border_color']}; padding:12px; border-radius:5px; margin:10px 0; background:#{stock['bg_color']};">
<div style="display:flex; justify-content:space-between; align-items:center;">
<b style="color:#{stock['border_color']}; font-size:14px;">{stock['name']} ({stock['code']})</b>
<span style="background:#{stock['tag_bg']}; color:white; padding:3px 8px; border-radius:3px; font-size:11px;">{stock['tag']}</span>
</div>
<div style="margin:8px 0; font-size:12px; color:#000000;">
昨收：{stock['price']} | 目标：{stock['target']} | 止损：{stock['stop']}
</div>
<div style="background:#f9f9f9; padding:10px; border-radius:3px; margin:10px 0;">
<b style="color:#333; font-size:12px;">走势分析：</b>
<p style="margin:5px 0; font-size:11px; color:#555;">{stock['analysis']}</p>
</div>
<div style="font-size:11px; margin:8px 0;">
{factors_html}
</div>
<div style="background:#{stock['border_color']}; color:white; padding:8px; margin-top:10px; border-radius:3px;">
<b>操作建议：</b>{stock['suggestion']}
</div></div>'''
    
    html += '<h3 style="color:#DC143C; font-size:17px; margin:15px 0 8px 0;">六、平台突破金股推荐</h3>'
    html += '<p style="font-size:11px; color:#000000; margin-bottom:10px;">选股标准：平台整理≥10日，振幅≤15%，量能萎缩30-50%，MACD金叉/即将金叉，业绩预增≥30%</p>'
    
    for stock in PLATFORM_STOCKS:
        html += f'''<div style="border:3px solid #{stock['border_color']}; padding:10px; border-radius:5px; margin:10px 0; background:#{stock['bg_color']};">
<div style="display:flex; justify-content:space-between; align-items:center;">
<b style="color:#{stock['border_color']}; font-size:14px;">{stock['name']} ({stock['code']})</b>
<span style="background:#{stock['tag_bg']}; color:white; padding:3px 8px; border-radius:3px; font-size:11px;">{stock['industry']}</span>
</div>
<div style="margin:6px 0; font-size:12px; color:#000000;">
<b>买入：</b>{stock['buy']} | <b>目标：</b>{stock['target']} | <b>止损：</b>{stock['stop']}
</div>
<div style="background:#f9f9f9; padding:8px; border-radius:3px; margin:8px 0;">
<b style="color:#333; font-size:12px;">核心观点：</b>
<p style="margin:3px 0; font-size:11px; color:#555;">{stock['core_view']}</p>
</div>
<div style="font-size:11px; margin:6px 0;">
<b style="color:#{stock['border_color']};">逻辑：</b>{stock['key_logic']}<br>
<b style="color:#DC143C;">风险：</b>{stock['risks']}
</div></div>'''
    
    html += '''<hr style="border:1px solid #eee; margin:15px 0;">
<p style="color:#000000; font-size:10px; text-align:center;">
本报告基于公开信息综合分析，仅供参考，不构成投资建议 | 股市有风险，投资需谨慎
</p></div>'''
    
    return html

def send_pushplus_notification(html_content):
    """发送PushPlus微信推送"""
    data = {
        "token": PUSHPLUS_TOKEN,
        "title": f"【3分钟精研】财经早报 - {REPORT_DATE}",
        "content": html_content,
        "template": "html",
        "channel": "wechat"
    }
    
    try:
        response = requests.post(
            PUSHPLUS_URL,
            json=data,
            timeout=10,
            headers={'Content-Type': 'application/json'}
        )
        result = response.json()
        
        if result.get('code') == 200:
            print("[OK] PushPlus微信推送成功")
            return True
        else:
            print(f"[FAIL] PushPlus推送失败: {result.get('msg', '未知错误')}")
            return False
    except Exception as e:
        print(f"[FAIL] PushPlus推送异常: {e}")
        return False

def main():
    # 更新日期
    global today_info, REPORT_DATE, WEEKDAY, DATE_STR
    today_info = get_today_info()
    REPORT_DATE = today_info['date']
    WEEKDAY = today_info['weekday']
    DATE_STR = today_info['date_str']
    
    print("="*60)
    print("财经早报生成器 - GitHub Actions版")
    print(f"执行时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"报告日期: {REPORT_DATE} {WEEKDAY}")
    print("="*60)
    
    # 1. 生成Word报告
    print("\n[1/2] 正在生成Word报告(色块形式)...")
    try:
        filepath = generate_word_report()
        print(f"[OK] Word报告已保存: {filepath}")
    except Exception as e:
        print(f"[FAIL] Word生成失败: {e}")
        import traceback
        traceback.print_exc()
        return
    
    # 2. 生成HTML并推送
    print("\n[2/2] 正在发送微信推送...")
    html_content = generate_html_content()
    send_pushplus_notification(html_content)
    
    print("\n" + "="*60)
    print("执行完成!")
    print("="*60)

if __name__ == "__main__":
    main()
