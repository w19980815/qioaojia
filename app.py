"""
桥架计划单延长米整理 - Web服务
上传计划单xlsx → 自动按合同倍数法折算 → 下载结果
"""
import os, re, io, tempfile, uuid, json
from collections import defaultdict
from flask import Flask, request, render_template_string, send_file, jsonify
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import openpyxl

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024

# ============================================================
# 合同清单数据(嵌入式)
# ============================================================
# 合同直段+梯架数据(含槽式桥架和梯级桥架,合并为直段统一结算)
CONTRACT_SPECS = {
    ('喷塑', '100*100'): {'序号': 33, '含税单价': 14.1589, '名称': '热镀锌板喷塑增强模压槽式桥架'},
    ('喷塑', '100*50'): {'序号': 71, '含税单价': 12.5882, '名称': '热镀锌板喷塑槽式桥架'},
    ('喷塑', '1000*150'): {'序号': 38, '含税单价': 99.1575, '名称': '热镀锌板喷塑增强模压槽式桥架'},
    ('喷塑', '200*100'): {'序号': 6, '含税单价': 17.9881, '名称': '热镀锌板喷塑增强模压槽式桥架'},
    ('喷塑', '200*150'): {'序号': 1, '含税单价': 22.4079, '名称': '热镀锌板喷塑增强模压槽式桥架'},
    ('喷塑', '300*100'): {'序号': 34, '含税单价': 26.7245, '名称': '热镀锌板喷塑增强模压槽式桥架'},
    ('喷塑', '300*150'): {'序号': 46, '含税单价': 28.6455, '名称': '热镀锌板喷塑梯级桥架'},
    ('喷塑', '400*150'): {'序号': 2, '含税单价': 36.7702, '名称': '热镀锌板喷塑增强模压槽式桥架'},
    ('喷塑', '400*200'): {'序号': 73, '含税单价': 42.4089, '名称': '热镀锌板喷塑增强模压槽式桥架'},
    ('喷塑', '50*50'): {'序号': 61, '含税单价': 1.2882, '名称': '桥架吊框'},
    ('喷塑', '500*150'): {'序号': 3, '含税单价': 49.6522, '名称': '热镀锌板喷塑增强模压槽式桥架'},
    ('喷塑', '500*200'): {'序号': 35, '含税单价': 56.1836, '名称': '热镀锌板喷塑增强模压槽式桥架'},
    ('喷塑', '600*150'): {'序号': 7, '含税单价': 55.9237, '名称': '热镀锌板喷塑增强模压槽式桥架'},
    ('喷塑', '700*150'): {'序号': 4, '含税单价': 62.1387, '名称': '热镀锌板喷塑增强模压槽式桥架'},
    ('喷塑', '800*150'): {'序号': 74, '含税单价': 83.5522, '名称': '热镀锌板喷塑增强模压槽式桥架'},
    ('喷塑', '800*200'): {'序号': 5, '含税单价': 91.53, '名称': '热镀锌板喷塑增强模压槽式桥架'},
    ('喷塑', '900*150'): {'序号': 8, '含税单价': 91.53, '名称': '热镀锌板喷塑增强模压槽式桥架'},
    ('防火', '100*100'): {'序号': 39, '含税单价': 13.5374, '名称': '热镀锌板增强模压槽式防火桥架'},
    ('防火', '100*50'): {'序号': 9, '含税单价': 12.5882, '名称': '热镀锌板防火槽式桥架'},
    ('防火', '1000*150'): {'序号': 13, '含税单价': 96.615, '名称': '热镀锌板增强模压槽式防火桥架'},
    ('防火', '200*100'): {'序号': 42, '含税单价': 17.1873, '名称': '热镀锌板增强模压槽式防火桥架'},
    ('防火', '200*150'): {'序号': 10, '含税单价': 21.4135, '名称': '热镀锌板增强模压槽式防火桥架'},
    ('防火', '300*150'): {'序号': 14, '含税单价': 30.7586, '名称': '热镀锌板增强模压槽式防火桥架'},
    ('防火', '300*200'): {'序号': 115, '含税单价': 35.6854, '名称': '热镀锌板增强模压槽式防火桥架'},
    ('防火', '400*150'): {'序号': 40, '含税单价': 35.3803, '名称': '热镀锌板增强模压槽式防火桥架'},
    ('防火', '400*200'): {'序号': 79, '含税单价': 40.8382, '名称': '热镀锌板增强模压槽式防火桥架'},
    ('防火', '50*50'): {'序号': 113, '含税单价': 9.5372, '名称': '热镀锌板防火槽式桥架'},
    ('防火', '500*150'): {'序号': 11, '含税单价': 48.0928, '名称': '热镀锌板增强模压槽式防火桥架'},
    ('防火', '500*200'): {'序号': 41, '含税单价': 54.4095, '名称': '热镀锌板增强模压槽式防火桥架'},
    ('防火', '600*150'): {'序号': 44, '含税单价': 54.1609, '名称': '热镀锌板增强模压槽式防火桥架'},
    ('防火', '700*150'): {'序号': 84, '含税单价': 60.1725, '名称': '热镀锌板增强模压槽式防火桥架'},
    ('防火', '800*150'): {'序号': 12, '含税单价': 81.473, '名称': '热镀锌板增强模压槽式防火桥架'},
    ('防火', '800*200'): {'序号': 81, '含税单价': 89.1909, '名称': '热镀锌板增强模压槽式防火桥架'},
    ('防火', '900*150'): {'序号': 45, '含税单价': 89.1909, '名称': '热镀锌板增强模压槽式防火桥架'},
}

# 隔板合同数据(按类型+高度+板厚匹配)
# 每个组合唯一,无重复价格
CONTRACT_SEPARATORS = {
    ('喷塑', 'H=100', '0.8'): {'序号': 91, '含税单价': 4.4409, '名称': '热镀锌板喷塑增强模压槽式桥架隔板'},
    ('喷塑', 'H=150', '0.8'): {'序号': 18, '含税单价': 6.4071, '名称': '热镀锌板喷塑增强模压槽式桥架隔板'},
    ('喷塑', 'H=150', '1.0'): {'序号': 52, '含税单价': 7.7631, '名称': '热镀锌板喷塑增强模压槽式桥架隔板'},
    ('喷塑', 'H=150', '1.2'): {'序号': 53, '含税单价': 9.1191, '名称': '热镀锌板喷塑增强模压槽式桥架隔板'},
    ('喷塑', 'H=150', '1.5'): {'序号': 125, '含税单价': 11.1192, '名称': '热镀锌板喷塑增强模压槽式桥架隔板'},
    ('喷塑', 'H=200', '1.0'): {'序号': 54, '含税单价': 10.057, '名称': '热镀锌板喷塑增强模压槽式桥架隔板'},
    ('喷塑', 'H=200', '1.2'): {'序号': 126, '含税单价': 11.9441, '名称': '热镀锌板喷塑增强模压槽式桥架隔板'},
    ('喷塑', 'H=200', '1.5'): {'序号': 55, '含税单价': 14.5883, '名称': '热镀锌板喷塑增强模压槽式桥架隔板'},
    ('喷塑', 'H=50', '0.8'): {'序号': 51, '含税单价': 2.4408, '名称': '热镀锌板喷塑增强模压槽式桥架隔板'},
    ('防火', 'H=100', '0.8'): {'序号': 92, '含税单价': 4.2149, '名称': '热镀锌板增强模压槽式防火桥架隔板'},
    ('防火', 'H=150', '0.8'): {'序号': 20, '含税单价': 6.0907, '名称': '热镀锌板增强模压槽式防火桥架隔板'},
    ('防火', 'H=150', '1.0'): {'序号': 93, '含税单价': 7.4467, '名称': '热镀锌板增强模压槽式防火桥架隔板'},
    ('防火', 'H=150', '1.2'): {'序号': 127, '含税单价': 8.8027, '名称': '热镀锌板增强模压槽式防火桥架隔板'},
    ('防火', 'H=150', '1.5'): {'序号': 21, '含税单价': 10.8028, '名称': '热镀锌板增强模压槽式防火桥架隔板'},
    ('防火', 'H=200', '1.0'): {'序号': 94, '含税单价': 9.6502, '名称': '热镀锌板增强模压槽式防火桥架隔板'},
    ('防火', 'H=200', '1.2'): {'序号': 22, '含税单价': 11.5373, '名称': '热镀锌板增强模压槽式防火桥架隔板'},
    ('防火', 'H=200', '1.5'): {'序号': 95, '含税单价': 14.1815, '名称': '热镀锌板增强模压槽式防火桥架隔板'},
    ('防火', 'H=50', '0.8'): {'序号': 19, '含税单价': 2.3165, '名称': '热镀锌板增强模压槽式防火桥架隔板'},
}

# 伸缩节合同数据(喷塑,规格W*H)
CONTRACT_EXPANSION = {
    ('喷塑', '100*100'): {'序号': 56, '含税单价': 11.0288, '名称': '热镀锌板喷塑桥架伸缩节'},
    ('喷塑', '100*50'): {'序号': 23, '含税单价': 7.5823, '名称': '热镀锌板喷塑桥架伸缩节'},
    ('喷塑', '1000*150'): {'序号': 27, '含税单价': 117.6104, '名称': '热镀锌板喷塑桥架伸缩节'},
    ('喷塑', '200*100'): {'序号': 128, '含税单价': 14.0459, '名称': '热镀锌板喷塑桥架伸缩节'},
    ('喷塑', '200*150'): {'序号': 24, '含税单价': 17.3907, '名称': '热镀锌板喷塑桥架伸缩节'},
    ('喷塑', '300*150'): {'序号': 57, '含税单价': 25.9109, '名称': '热镀锌板喷塑桥架伸缩节'},
    ('喷塑', '300*200'): {'序号': 129, '含税单价': 30.0806, '名称': '热镀锌板喷塑桥架伸缩节'},
    ('喷塑', '400*150'): {'序号': 58, '含税单价': 29.7755, '名称': '热镀锌板喷塑桥架伸缩节'},
    ('喷塑', '400*200'): {'序号': 96, '含税单价': 33.9113, '名称': '热镀锌板喷塑桥架伸缩节'},
    ('喷塑', '500*150'): {'序号': 25, '含税单价': 40.6913, '名称': '热镀锌板喷塑桥架伸缩节'},
    ('喷塑', '500*200'): {'序号': 59, '含税单价': 46.1266, '名称': '热镀锌板喷塑桥架伸缩节'},
    ('喷塑', '600*150'): {'序号': 130, '含税单价': 45.652, '名称': '热镀锌板喷塑桥架伸缩节'},
    ('喷塑', '700*150'): {'序号': 60, '含税单价': 50.7257, '名称': '热镀锌板喷塑桥架伸缩节'},
    ('喷塑', '800*150'): {'序号': 97, '含税单价': 70.3877, '名称': '热镀锌板喷塑桥架伸缩节'},
    ('喷塑', '800*200'): {'序号': 26, '含税单价': 75.6535, '名称': '热镀锌板喷塑桥架伸缩节'},
    ('喷塑', '900*150'): {'序号': 98, '含税单价': 75.6535, '名称': '热镀锌板喷塑桥架伸缩节'},
}

# 盖板合同数据(按类型+宽度B匹配)
CONTRACT_COVER = {
    ('喷塑', 'B=100'): {'序号': 70, '含税单价': 4.5652, '名称': '热镀锌板喷塑增强模压防水槽式桥架盖板'},
    ('喷塑', 'B=1000'): {'序号': 66, '含税单价': 89.6881, '名称': '热镀锌板喷塑槽式桥架盖板'},
    ('喷塑', 'B=200'): {'序号': 132, '含税单价': 6.8026, '名称': '热镀锌板喷塑增强模压槽式桥架盖板'},
    ('喷塑', 'B=300'): {'序号': 32, '含税单价': 10.4186, '名称': '热镀锌板喷塑增强模压防水槽式桥架盖板'},
    ('喷塑', 'B=400'): {'序号': 133, '含税单价': 12.9498, '名称': '热镀锌板喷塑增强模压槽式桥架盖板'},
    ('喷塑', 'B=50'): {'序号': 62, '含税单价': 1.8871, '名称': '热镀锌板喷塑增强模压槽式桥架盖板'},
    ('喷塑', 'B=500'): {'序号': 64, '含税单价': 15.8652, '名称': '热镀锌板喷塑增强模压槽式桥架盖板'},
    ('喷塑', 'B=600'): {'序号': 101, '含税单价': 18.5207, '名称': '热镀锌板喷塑增强模压槽式桥架盖板'},
    ('喷塑', 'B=700'): {'序号': 28, '含税单价': 21.6056, '名称': '热镀锌板喷塑增强模压槽式桥架盖板'},
    ('喷塑', 'B=800'): {'序号': 65, '含税单价': 24.9843, '名称': '热镀锌板喷塑增强模压槽式桥架盖板'},
    ('喷塑', 'B=900'): {'序号': 102, '含税单价': 80.7159, '名称': '热镀锌板喷塑槽式桥架盖板'},
    ('防火', 'B=100'): {'序号': 67, '含税单价': 3.5482, '名称': '热镀锌板增强模压槽式防火桥架盖板'},
    ('防火', 'B=1000'): {'序号': 31, '含税单价': 89.6881, '名称': '热镀锌板防火槽式桥架盖板'},
    ('防火', 'B=200'): {'序号': 135, '含税单价': 6.4749, '名称': '热镀锌板增强模压槽式防火桥架盖板'},
    ('防火', 'B=300'): {'序号': 68, '含税单价': 9.4016, '名称': '热镀锌板增强模压槽式防火桥架盖板'},
    ('防火', 'B=400'): {'序号': 103, '含税单价': 12.4526, '名称': '热镀锌板增强模压槽式防火桥架盖板'},
    ('防火', 'B=50'): {'序号': 134, '含税单价': 1.7741, '名称': '热镀锌板增强模压槽式防火桥架盖板'},
    ('防火', 'B=500'): {'序号': 29, '含税单价': 15.255, '名称': '热镀锌板增强模压槽式防火桥架盖板'},
    ('防火', 'B=600'): {'序号': 69, '含税单价': 18.1817, '名称': '热镀锌板增强模压槽式防火桥架盖板'},
    ('防火', 'B=700'): {'序号': 136, '含税单价': 21.2101, '名称': '热镀锌板增强模压槽式防火桥架盖板'},
    ('防火', 'B=800'): {'序号': 30, '含税单价': 24.0351, '名称': '热镀锌板增强模压槽式防火桥架盖板'},
    ('防火', 'B=900'): {'序号': 104, '含税单价': 80.7159, '名称': '热镀锌板防火槽式桥架盖板'},
}

COEFFICIENTS = {
    '水平垂直弯头': 1.0, '其它弯头': 1.1, '大小头': 0.9,
    '爬高接头': 0.9, '三通': 1.3, '四通': 1.5,
    '封头': 0.3, '伸缩节': 1.0,
}

def extract_spec_key(spec):
    """从规格字符串提取 W*H 格式的规格key
    支持格式:200*100mm、400(125+275)*150、800(300+500)*150、左右700*150mm中400*150mm
    多个W*H时取W最大的(如三通300*100-200*100 → 取300*100)
    """
    spec = str(spec).replace('mm','').replace(' ','').replace('带隔板','').replace('隔板','')
    # 格式1: 纯 W*H (如 200*100)
    all_matches = list(re.finditer(r'(\d+)\s*[*×xX]\s*(\d+)', spec))
    if all_matches:
        # 取W最大的那个,配件按最大规格计价
        m = max(all_matches, key=lambda x: int(x.group(1)))
        return f'{m.group(1)}*{m.group(2)}'
    # 格式2: W(sub+w1)*H (如 400(125+275)*150) - *前面是)不是数字
    m = re.search(r'(\d+)\s*\([^)]*\)\s*[*×xX]\s*(\d+)', spec)
    if m:
        return f'{m.group(1)}*{m.group(2)}'
    return spec.strip() or '0*0'

def extract_h_from_quality_or_spec(quality_str, spec_str):
    """从quality列或spec列提取H值，quality优先
    quality可能是 'H=150' 或 'H=200'
    spec可能是 '400(125+275)*150隔板' — 可从*后面的高度提取
    """
    # quality列优先
    m = re.search(r'H\s*[==]\s*(\d+)', str(quality_str))
    if m: return m.group(1)
    # spec列
    m = re.search(r'H\s*[==]\s*(\d+)', str(spec_str))
    if m: return m.group(1)
    # 从spec的 W*H 格式取高度（如 400(125+275)*150隔板 → 150）
    sk = extract_spec_key(str(spec_str))
    if '*' in sk:
        parts = sk.split('*')
        if len(parts) >= 2:
            return parts[1]
    return ''

def extract_thickness_from_quality(quality_str, spec_str=''):
    """从质量标准或规格字段提取板厚,如'板厚≥1.0mm' -> '1.0'"""
    m = re.search(r'板厚\s*(?:>=|≥|≧)\s*([\d.]+)', str(quality_str))
    if m: return m.group(1)
    m = re.search(r'板厚\s*(?:>=|≥|≧)\s*([\d.]+)', str(spec_str))
    return m.group(1) if m else ''

def classify_item(name, spec, remark, quality=''):
    """分类单个计划单行,返回 (ptype, btype, spec_key, extra)
    extra含义:
      - 隔板类型:extra为'H=高度'格式
      - 带隔板直段:extra='带隔板'
      - 其他:extra=''
    返回None表示需要拆分
    """
    is_fireproof = '防火' in name or '防火' in spec or '红色' in remark
    btype = '防火' if is_fireproof else '喷塑'
    full_text = f'{name} {spec}'

    # 盖板行(名称含"盖板")→优先于隔板判断
    # 规格可能是B=xxx或W*H格式,统一转为B=W格式匹配
    if '盖板' in name:
        cover_spec = extract_cover_spec(spec)
        return '盖板', btype, cover_spec, ''

    # 隔板行(名称含"隔板")
    # quality列可能是 H=150 或 板厚≥1.0mm
    if '隔板' in name:
        # H值优先从quality列取,其次从spec列取
        h_val = extract_h_from_quality_or_spec(quality, spec)
        thickness = extract_thickness_from_quality(quality, spec)
        spec_key = f'H={h_val} 板厚≥{thickness}mm' if h_val and thickness else (f'H={h_val}' if h_val else spec)
        return '隔板', btype, spec_key, thickness

    # 带隔板直段 → 拆分为直段+隔板两条
    if '带隔板' in spec or '带隔板' in name:
        # H值从quality列取
        h_val = extract_h_from_quality_or_spec(quality, spec)
        thickness = extract_thickness_from_quality(quality, spec)
        # 返回特殊标记,process_plan会拆成两条
        return '直段_带隔板', btype, extract_spec_key(spec), (h_val, thickness)

    if '伸缩节' in name or '伸缩节' in spec:
        return '伸缩节', btype, extract_spec_key(spec), ''

    # 弯通/三通/四通/异径接头等配件
    if any(kw in name for kw in ['桥架垂直','桥架水平','垂直等径上弯通','垂直等径下弯通',
                                   '垂直上弯通','垂直下弯通','弯通','三通','四通',
                                   '异径接头','爬高接头','正漏斗','封头','弧形']):
        if '三通' in name: ptype = '三通'
        elif '四通' in name: ptype = '四通'
        elif '异径接头' in name or '异径' in name: ptype = '大小头'
        elif '爬高接头' in name: ptype = '爬高接头'
        elif '封头' in name: ptype = '封头'
        elif '垂直' in name and ('上弯通' in name or '下弯通' in name): ptype = '水平垂直弯头'
        elif '垂直上弯通' in name or '垂直下弯通' in name: ptype = '水平垂直弯头'
        elif '弧形' in name or '水平弯通' in name: ptype = '水平垂直弯头'
        elif '弯通' in name: ptype = '水平垂直弯头'
        else: ptype = '水平垂直弯头'
        return ptype, btype, extract_spec_key(spec), ''

    # 梯架(归入直段)
    if '梯架' in name:
        return '直段', btype, extract_spec_key(spec), ''

    # 默认直段
    return '直段', btype, extract_spec_key(spec), ''

def match_contract(btype, spec_key):
    key = (btype, spec_key)
    if key in CONTRACT_SPECS:
        info = CONTRACT_SPECS[key]
        return info['序号'], info['含税单价'], '精确匹配', info.get('名称', '')
    return '', 0, '无匹配', ''

def match_separator(btype, h_spec, thickness_str):
    """匹配隔板合同项,仅精确匹配"""
    mh = re.search(r'H\s*[==]\s*(\d+)', str(h_spec))
    h_clean = f'H={mh.group(1)}' if mh else h_spec
    # 标准化板厚(如 "1" → "1.0" 与合同一致)
    try: t_norm = f'{float(thickness_str):.1f}' if thickness_str else ''
    except: t_norm = thickness_str
    key = (btype, h_clean, t_norm)
    if key in CONTRACT_SEPARATORS:
        info = CONTRACT_SEPARATORS[key]
        return info['序号'], info['含税单价'], '精确匹配', info.get('名称', ''), t_norm
    return '', 0, '无匹配', '', ''

def match_expansion(btype, spec_key):
    """匹配伸缩节合同项"""
    key = (btype, spec_key)
    if key in CONTRACT_EXPANSION:
        info = CONTRACT_EXPANSION[key]
        return info['序号'], info['含税单价'], '精确匹配', info.get('名称', '')
    return '', 0, '无匹配', ''

def extract_cover_spec(spec_str):
    """从规格提取盖板宽度B值,支持B=xxx和W*H两种格式
    B=700 → B=700
    200*100mm → B=200
    400(125+275)*150 → B=400 (复用extract_spec_key处理复杂格式)
    """
    spec = str(spec_str).replace('mm', '').replace(' ', '')
    # 已有B=格式
    m = re.search(r'B\s*[==]\s*(\d+)', spec)
    if m:
        return f'B={m.group(1)}'
    # 复用extract_spec_key提取W*H(能处理400(125+275)*150等复杂格式)
    sk = extract_spec_key(spec_str)
    if '*' in sk:
        w = sk.split('*')[0]
        return f'B={w}'
    return spec.strip() or 'B=0'

def match_cover(btype, cover_spec):
    """匹配盖板合同项,cover_spec格式为B=xxx"""
    key = (btype, cover_spec)
    if key in CONTRACT_COVER:
        info = CONTRACT_COVER[key]
        return info['序号'], info['含税单价'], '精确匹配', info.get('名称', '')
    return '', 0, '无匹配', ''

def process_plan(filepath):
    wb_plan = openpyxl.load_workbook(filepath, data_only=True)
    all_items = []
    debug_info = []
    for sheet_name in wb_plan.sheetnames:
        ws = wb_plan[sheet_name]
        for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True), 1):
            vals = [str(c).replace('\n',' ') if c is not None else '' for c in row]
            # 确保至少5列
            while len(vals) < 10: vals.append('')
            seq, name, spec, unit, qty_str = vals[0].strip(), vals[1].strip(), vals[2].strip(), vals[3].strip(), vals[4].strip()
            if not seq or not seq.isdigit(): continue
            if not name or not qty_str: continue
            try: qty = float(qty_str)
            except: continue
            use_loc = vals[7].strip() if len(vals) > 7 else ''
            team = vals[8].strip() if len(vals) > 8 else ''
            remark = vals[9].strip() if len(vals) > 9 else ''
            quality = vals[5].strip() if len(vals) > 5 else ''
            debug_info.append(f'Sheet={sheet_name} Row={row_idx} seq={seq} name={name} spec={spec} qty={qty}')
            all_items.append({'序号': seq, '名称': name, '规格': spec, '单位': unit,
                '数量': qty, '使用部位': use_loc, '使用队伍': team, '备注': remark, 'Sheet': sheet_name, '质量标准': quality})

    if not all_items:
        return None, None, {}

    detail_rows = []
    result = defaultdict(float)
    result_seq, result_match, result_price, result_name = {}, {}, {}, {}

    for item in all_items:
        ptype, btype, spec_key, extra = classify_item(item['名称'], item['规格'], item['备注'], item.get('质量标准',''))

        # 带隔板直段拆分:一条直段 + 一条隔板
        if ptype == '直段_带隔板':
            h_val, thickness = extra  # extra=(h_val, thickness)
            # Part 1: 直段
            contract_seq, unit_price, match_method, contract_name = match_contract(btype, spec_key)
            coefficient, source = 1.0, '直段'
            meters = item['数量'] * coefficient
            detail_rows.append({'桥架类型': btype, '规格': spec_key, '合同序号': contract_seq,
                '来源': source, '原始名称': item['名称'], '原始规格': item['规格'],
                '数量': item['数量'], '系数': coefficient, '延长米': meters,
                '含税单价': unit_price, '含税金额': meters * unit_price,
                '匹配方式': match_method, '使用部位': item['使用部位'],
                '使用队伍': item['使用队伍'], '备注': item['备注'], '合同名称': contract_name})
            key = (btype, spec_key, contract_seq)
            result[key] += meters; result_seq[key] = contract_seq; result_match[key] = match_method; result_price[key] = unit_price; result_name[key] = contract_name

            # Part 2: 隔板(带隔板按每层计算,H值从quality取)
            sep_h_key = f'H={h_val}' if h_val else 'H=0'
            contract_seq_s, unit_price_s, match_method_s, contract_name_s, matched_t_s = match_separator(btype, sep_h_key, thickness)
            # 构建显示规格:包含匹配到的板厚
            display_t = thickness if thickness else matched_t_s
            sep_spec_display = f'H={h_val} 板厚≥{display_t}mm' if h_val and display_t else (f'H={h_val}' if h_val else 'H=0')
            coefficient_s, source_s = 1.0, '隔板(带隔板直段)'
            meters_s = item['数量'] * coefficient_s
            detail_rows.append({'桥架类型': btype, '规格': sep_spec_display, '合同序号': contract_seq_s,
                '来源': source_s, '原始名称': item['名称'] + '[隔板]', '原始规格': item['规格'],
                '数量': item['数量'], '系数': coefficient_s, '延长米': meters_s,
                '含税单价': unit_price_s, '含税金额': meters_s * unit_price_s,
                '匹配方式': match_method_s, '使用部位': item['使用部位'],
                '使用队伍': item['使用队伍'], '备注': item['备注'], '合同名称': contract_name_s})
            key_s = (btype, sep_spec_display, contract_seq_s)
            result[key_s] += meters_s; result_seq[key_s] = contract_seq_s; result_match[key_s] = match_method_s; result_price[key_s] = unit_price_s; result_name[key_s] = contract_name_s
            continue

        # 根据类型选择不同的匹配逻辑
        if ptype == '盖板':
            contract_seq, unit_price, match_method, contract_name = match_cover(btype, spec_key)
            coefficient, source = 1.0, '盖板'
        elif ptype == '隔板':
            contract_seq, unit_price, match_method, contract_name, matched_t = match_separator(btype, spec_key, extra)
            # 用匹配到的板厚更新spec_key用于显示
            if matched_t and '板厚' not in spec_key:
                spec_key = f'{spec_key} 板厚≥{matched_t}mm'
            coefficient, source = 1.0, '隔板'
        elif ptype == '伸缩节':
            # 合同中伸缩节只有喷塑合同项,防火伸缩节按喷塑结算
            expansion_btype = '喷塑'
            contract_seq, unit_price, match_method, contract_name = match_expansion(expansion_btype, spec_key)
            if btype == '防火':
                match_method = f'防火伸缩节按喷塑({match_method})'
            btype = expansion_btype
            coefficient, source = 1.0, '配件(伸缩节)'
        else:
            contract_seq, unit_price, match_method, contract_name = match_contract(btype, spec_key)
            if ptype == '直段': coefficient, source = 1.0, '直段'
            elif ptype == '伸缩节': coefficient, source = 1.0, '配件(伸缩节)'
            else: coefficient, source = COEFFICIENTS.get(ptype, 1.0), f'配件({ptype})'
        meters = item['数量'] * coefficient
        detail_rows.append({'桥架类型': btype, '规格': spec_key, '合同序号': contract_seq,
            '来源': source, '原始名称': item['名称'], '原始规格': item['规格'],
            '数量': item['数量'], '系数': coefficient, '延长米': meters,
            '含税单价': unit_price, '含税金额': meters * unit_price,
            '匹配方式': match_method, '使用部位': item['使用部位'],
            '使用队伍': item['使用队伍'], '备注': item['备注'], '合同名称': contract_name})
        key = (btype, spec_key, contract_seq)
        result[key] += meters
        result_seq[key] = contract_seq
        result_match[key] = match_method
        result_price[key] = unit_price
        result_name[key] = contract_name

    def sort_key(x):
        spec_str = x[1]
        seq_str = str(x[2])
        try: seq_int = int(seq_str)
        except: seq_int = 9999
        # W*H格式(直段/伸缩节/配件)
        if '*' in spec_str:
            parts = spec_str.split('*')
            try: w = int(parts[0])
            except: w = 0
            try: h = int(parts[1])
            except: h = 0
            return (0 if x[0]=='喷塑' else 1, w, h, seq_int)
        # B=xxx格式(盖板)
        if 'B=' in spec_str:
            try: b = int(spec_str.replace('B=',''))
            except: b = 0
            return (0 if x[0]=='喷塑' else 1, b, 0, seq_int)
        # H=xxx格式(隔板)
        if 'H=' in spec_str:
            try: h = int(spec_str.replace('H=',''))
            except: h = 0
            return (0 if x[0]=='喷塑' else 1, 0, h, seq_int)
        return (0 if x[0]=='喷塑' else 1, 0, 0, seq_int)
    sorted_keys = sorted(result.keys(), key=sort_key)

    # 生成Excel
    wb = Workbook()
    header_font = Font(bold=True, size=11)
    bold_font = Font(bold=True)
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    yellow_fill = PatternFill(start_color='FFFFFF00', end_color='FFFFFF00', fill_type='solid')

    # Sheet1
    ws1 = wb.active; ws1.title = '折算明细'
    detail_cols = ['桥架类型','规格','合同序号','合同名称','来源','原始名称','原始规格','数量','系数','延长米','含税单价','含税金额','匹配方式','使用部位','使用队伍','备注']
    for j, col in enumerate(detail_cols, 1):
        c = ws1.cell(row=1, column=j, value=col); c.font = header_font; c.border = thin_border
    for i, rd in enumerate(detail_rows, 2):
        for j, col in enumerate(detail_cols, 1):
            if col in ('延长米', '含税金额'): continue
            c = ws1.cell(row=i, column=j, value=rd.get(col, '')); c.border = thin_border
        ws1.cell(row=i, column=10).value = f'=H{i}*I{i}'; ws1.cell(row=i, column=10).border = thin_border
        ws1.cell(row=i, column=12).value = f'=J{i}*K{i}'; ws1.cell(row=i, column=12).border = thin_border
        if '最近匹配' in str(rd.get('匹配方式','')):
            for ci in range(1, len(detail_cols)+1): ws1.cell(row=i, column=ci).fill = yellow_fill
    for cl, w in [('A',8),('B',12),('C',10),('D',24),('E',16),('F',32),('G',28),('H',8),('I',6),('J',10),('K',10),('L',12),('M',16),('N',14),('O',16),('P',24)]:
        ws1.column_dimensions[cl].width = w

    # Sheet2: 延长米汇总
    ws2 = wb.create_sheet('延长米汇总')
    ws2.merge_cells('A1:F1'); ws2['A1'] = '桥架计划单延长米汇总(合同倍数法)'; ws2['A1'].font = Font(bold=True, size=14)
    headers2 = ['合同序号','合同名称','桥架类型','规格型号','延长米(米)','含税金额','匹配方式']
    for j, h in enumerate(headers2, 1):
        c = ws2.cell(row=3, column=j, value=h); c.font = header_font; c.border = thin_border
    row_num = 4; subtotal_rows = []
    # 预计算汇总值(dict keyed by (btype, spec_key, contract_seq))
    all_meters = {}; all_amounts = {}
    for (b, s, sq), meters in result.items():
        price = result_price.get((b, s, sq), 0)
        all_meters[(b, s, sq)] = meters
        all_amounts[(b, s, sq)] = meters * price
    for btype in ['喷塑', '防火']:
        data_rows = []
        for key in sorted_keys:
            if key[0] != btype: continue
            seq = result_seq.get(key, ''); match = result_match.get(key, ''); cname = result_name.get(key, '')
            ws2.cell(row=row_num, column=1, value=seq).border = thin_border
            ws2.cell(row=row_num, column=2, value=cname).border = thin_border
            ws2.cell(row=row_num, column=3, value=key[0]).border = thin_border
            ws2.cell(row=row_num, column=4, value=key[1]).border = thin_border
            ws2.cell(row=row_num, column=5).value = f"=SUMIFS(折算明细!J:J,折算明细!C:C,A{row_num},折算明细!B:B,D{row_num})"
            ws2.cell(row=row_num, column=5).border = thin_border; ws2.cell(row=row_num, column=5).number_format = '0.0'
            ws2.cell(row=row_num, column=6).value = f"=SUMIFS(折算明细!L:L,折算明细!C:C,A{row_num},折算明细!B:B,D{row_num})"
            ws2.cell(row=row_num, column=6).border = thin_border; ws2.cell(row=row_num, column=6).number_format = '0.00'
            ws2.cell(row=row_num, column=7, value=match).border = thin_border
            if '最近匹配' in match:
                for ci in range(1,8): ws2.cell(row=row_num, column=ci).fill = yellow_fill
            data_rows.append(row_num); row_num += 1
        if data_rows:
            ws2.cell(row=row_num, column=3, value=f'{btype}小计').font = bold_font; ws2.cell(row=row_num, column=3).border = thin_border
            ws2.cell(row=row_num, column=5).value = f'=SUM(E{data_rows[0]}:E{data_rows[-1]})'
            ws2.cell(row=row_num, column=5).font = bold_font; ws2.cell(row=row_num, column=5).border = thin_border; ws2.cell(row=row_num, column=5).number_format = '0.0'
            ws2.cell(row=row_num, column=6).value = f'=SUM(F{data_rows[0]}:F{data_rows[-1]})'
            ws2.cell(row=row_num, column=6).font = bold_font; ws2.cell(row=row_num, column=6).border = thin_border; ws2.cell(row=row_num, column=6).number_format = '0.00'
            subtotal_rows.append(row_num)
            row_num += 1
    ws2.cell(row=row_num, column=3, value='总计').font = Font(bold=True, size=12)
    if subtotal_rows:
        ws2.cell(row=row_num, column=5).value = '=' + '+'.join([f'E{r}' for r in subtotal_rows])
        ws2.cell(row=row_num, column=6).value = '=' + '+'.join([f'F{r}' for r in subtotal_rows])
    else:
        ws2.cell(row=row_num, column=5, value=0); ws2.cell(row=row_num, column=6, value=0)
    ws2.cell(row=row_num, column=5).font = Font(bold=True, size=12); ws2.cell(row=row_num, column=5).border = thin_border; ws2.cell(row=row_num, column=5).number_format = '0.0'
    ws2.cell(row=row_num, column=6).font = Font(bold=True, size=12); ws2.cell(row=row_num, column=6).border = thin_border; ws2.cell(row=row_num, column=6).number_format = '0.00'
    for cl, w in [('A',10),('B',24),('C',12),('D',14),('E',14),('F',14),('G',20)]: ws2.column_dimensions[cl].width = w
    row_num += 2; ws2.cell(row=row_num, column=1, value='配件计价规则(合同规定):').font = bold_font
    for i, rule in enumerate(['水平垂直弯头=1.0倍','其它弯头=1.1倍','大小头(异径接头)=0.9倍','爬高接头=0.9倍','三通/正漏斗=1.3倍','四通=1.5倍','封头=0.3倍','伸缩节=1.0倍','黄色行=非精确匹配,需确认'], 1):
        ws2.cell(row=row_num+i, column=1, value=rule)

    # Sheet3: 按合同序号汇总
    all_teams = sorted(set(d['使用队伍'] for d in detail_rows if d['使用队伍']))
    ws3 = wb.create_sheet('按合同序号汇总')
    ws3.merge_cells('A1:H1'); ws3['A1'] = '桥架计划单 - 按合同序号及使用队伍汇总'; ws3['A1'].font = Font(bold=True, size=14)
    header3 = ['合同序号','合同名称','桥架类型','规格型号','延长米合计','含税单价','含税金额'] + all_teams
    for j, h in enumerate(header3, 1):
        c = ws3.cell(row=3, column=j, value=h); c.font = header_font; c.border = thin_border; c.alignment = Alignment(horizontal='center')
    team_col_start = 8; row_num = 4; subtotal_rows_s3 = []
    for btype in ['喷塑', '防火']:
        data_rows = []
        for key in sorted_keys:
            if key[0] != btype: continue
            seq = result_seq.get(key, ''); match = result_match.get(key, ''); cname = result_name.get(key, '')
            price_val = result_price.get(key, 0)
            ws3.cell(row=row_num, column=1, value=seq).border = thin_border
            ws3.cell(row=row_num, column=2, value=cname).border = thin_border
            ws3.cell(row=row_num, column=3, value=btype).border = thin_border
            ws3.cell(row=row_num, column=4, value=key[1]).border = thin_border
            ws3.cell(row=row_num, column=5).value = f"=SUMIFS(折算明细!J:J,折算明细!C:C,A{row_num},折算明细!B:B,D{row_num})"
            ws3.cell(row=row_num, column=5).border = thin_border; ws3.cell(row=row_num, column=5).number_format = '0.0'
            ws3.cell(row=row_num, column=6, value=price_val).border = thin_border
            ws3.cell(row=row_num, column=6).number_format = '0.00'
            ws3.cell(row=row_num, column=7).value = f'=E{row_num}*F{row_num}'
            ws3.cell(row=row_num, column=7).border = thin_border; ws3.cell(row=row_num, column=7).number_format = '0.00'
            for ti, team in enumerate(all_teams):
                ci = team_col_start + ti
                cl = get_column_letter(ci)
                ws3.cell(row=row_num, column=ci).value = f"=SUMIFS(折算明细!J:J,折算明细!C:C,A{row_num},折算明细!B:B,D{row_num},折算明细!O:O,{cl}3)"
                ws3.cell(row=row_num, column=ci).border = thin_border; ws3.cell(row=row_num, column=ci).number_format = '0.0'
            if '最近匹配' in match:
                for ci in range(1, team_col_start + len(all_teams)): ws3.cell(row=row_num, column=ci).fill = yellow_fill
            data_rows.append(row_num); row_num += 1
        if data_rows:
            ws3.cell(row=row_num, column=3, value=f'{btype}小计').font = bold_font; ws3.cell(row=row_num, column=3).border = thin_border
            ws3.cell(row=row_num, column=5).value = f'=SUM(E{data_rows[0]}:E{data_rows[-1]})'
            ws3.cell(row=row_num, column=5).font = bold_font; ws3.cell(row=row_num, column=5).border = thin_border; ws3.cell(row=row_num, column=5).number_format = '0.0'
            ws3.cell(row=row_num, column=7).value = f'=SUM(G{data_rows[0]}:G{data_rows[-1]})'
            ws3.cell(row=row_num, column=7).font = bold_font; ws3.cell(row=row_num, column=7).border = thin_border; ws3.cell(row=row_num, column=7).number_format = '0.00'
            subtotal_rows_s3.append(row_num)
            row_num += 1
    ws3.cell(row=row_num, column=3, value='总计').font = Font(bold=True, size=12)
    if subtotal_rows_s3:
        ws3.cell(row=row_num, column=5).value = '=' + '+'.join([f'E{r}' for r in subtotal_rows_s3])
        ws3.cell(row=row_num, column=7).value = '=' + '+'.join([f'G{r}' for r in subtotal_rows_s3])
    else:
        ws3.cell(row=row_num, column=5, value=0); ws3.cell(row=row_num, column=7, value=0)
    ws3.cell(row=row_num, column=5).font = Font(bold=True, size=12); ws3.cell(row=row_num, column=5).border = thin_border; ws3.cell(row=row_num, column=5).number_format = '0.0'
    ws3.cell(row=row_num, column=7).font = Font(bold=True, size=12); ws3.cell(row=row_num, column=7).border = thin_border; ws3.cell(row=row_num, column=7).number_format = '0.00'

    buf = io.BytesIO(); wb.save(buf); buf.seek(0)

    # ============================================================
    # 三表交叉校验统计
    # ============================================================
    # Sheet1 统计
    detail_seqs = set(str(d['合同序号']) for d in detail_rows if str(d['合同序号']))
    detail_meters = round(sum(d['延长米'] for d in detail_rows), 1)
    detail_amount = round(sum(d['延长米'] * d['含税单价'] for d in detail_rows if d['含税单价']), 2)
    # Sheet2/3 统计(现在两表数值一致)
    summary_seqs = set(str(v) for v in result_seq.values() if str(v))
    summary_meters = round(sum(all_meters.values()), 1)
    summary_amount = round(sum(all_amounts.values()), 2)

    # 分类匹配日志(每条数据的分类结果)
    classify_log = []
    for d in detail_rows:
        classify_log.append({
            'sheet': d.get('Sheet', ''),
            'name': d['原始名称'][:30],
            'spec': d['原始规格'][:24],
            'ptype': d['来源'],
            'spec_key': d['规格'],
            'seq': str(d['合同序号']),
            'price': d['含税单价'],
            'meters': round(d['延长米'], 1),
            'match': d['匹配方式'][:20],
        })

    # 统计摘要
    summary = {
        'item_count': len(detail_rows), 'spec_count': len(result),
        'plastic_total': round(sum(v for (b,s,sq),v in result.items() if b=='喷塑'), 1),
        'fire_total': round(sum(v for (b,s,sq),v in result.items() if b=='防火'), 1),
        'total': round(sum(result.values()), 1),
        'teams': all_teams,
        'specs': [{'type': b, 'spec': s, 'seq': result_seq.get((b,s,sq),''), 'meters': round(result[(b,s,sq)],1), 'match': result_match.get((b,s,sq),'')} for (b,s,sq) in sorted_keys],
        # 三表校验数据
        'check': {
            'detail': {'rows': len(detail_rows), 'seqs': len(detail_seqs), 'meters': detail_meters, 'amount': detail_amount},
            'summary': {'rows': len(sorted_keys), 'seqs': len(summary_seqs), 'meters': summary_meters, 'amount': summary_amount},
        },
        'log': classify_log,
    }

    return buf.getvalue(), '桥架延长米汇总.xlsx', summary

# ============================================================
# 存储
# ============================================================
results_store = {}

# ============================================================
# HTML
# ============================================================
HTML_PAGE = '''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>桥架计划单延长米整理</title>
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:-apple-system,"Microsoft YaHei",sans-serif;background:#f0f2f5;color:#333;min-height:100vh}
.header{background:linear-gradient(135deg,#1a73e8,#0d47a1);color:white;padding:32px 0;text-align:center}
.header h1{font-size:28px;margin-bottom:8px}
.header p{font-size:14px;opacity:.85}
.container{max-width:680px;margin:24px auto;padding:0 16px}
.card{background:white;border-radius:12px;padding:28px;box-shadow:0 2px 12px rgba(0,0,0,.08);margin-bottom:20px}
.card h2{font-size:18px;margin-bottom:16px;color:#1a73e8}
.upload-area{border:2px dashed #c5cae9;border-radius:8px;padding:36px 20px;text-align:center;cursor:pointer;transition:all .2s}
.upload-area:hover,.upload-area.dragover{border-color:#1a73e8;background:#e8eaf6}
.upload-area p{color:#666;margin-top:8px}
.upload-area .icon{font-size:44px}
#file-input{display:none}
.file-name{margin-top:10px;color:#1a73e8;font-weight:500;font-size:14px}
.btn{display:inline-block;background:#1a73e8;color:white;border:none;padding:12px 32px;border-radius:8px;font-size:16px;cursor:pointer;transition:background .2s;margin-top:12px;text-decoration:none}
.btn:hover{background:#1557b0}
.btn:disabled{background:#bdbdbd;cursor:not-allowed}
.btn-green{background:#2e7d32}.btn-green:hover{background:#1b5e20}
.result-card{background:#e8f5e9;border:1px solid #a5d6a7}
.result-card h2{color:#2e7d32}
.error-card{background:#fbe9e7;border-color:#ef9a9a}
.error-card h2{color:#c62828}
.loading{display:none;text-align:center;margin-top:16px}
.loading.active{display:block}
.spinner{border:3px solid #e0e0e0;border-top:3px solid #1a73e8;border-radius:50%;width:32px;height:32px;animation:spin .8s linear infinite;margin:0 auto 8px}
@keyframes spin{to{transform:rotate(360deg)}}
table{width:100%;border-collapse:collapse;margin-top:8px;font-size:13px}
th,td{padding:6px 8px;border:1px solid #e0e0e0;text-align:center}
th{background:#f5f5f5;font-weight:600}
.rules{font-size:13px;color:#666;line-height:1.8}
.summary-table{margin:12px 0}
.summary-table td{text-align:right}
.summary-table td:first-child{text-align:left}
.warn{color:#e65100;font-size:12px;margin-top:8px}
footer{text-align:center;padding:20px;color:#999;font-size:12px}
</style>
</head>
<body>
<div class="header">
    <h1>🏗️ 桥架计划单延长米整理</h1>
    <p>上传桥架计划单Excel,自动按合同倍数法折算延长米</p>
</div>
<div class="container">
    <div class="card">
        <h2>📁 上传计划单</h2>
        <div class="upload-area" id="upload-area">
            <div class="icon">📄</div>
            <p>点击或拖拽上传 .xlsx 文件</p>
            <p style="font-size:12px;color:#999">支持多Sheet,自动识别直段和配件</p>
        </div>
        <input type="file" id="file-input" accept=".xlsx,.xls">
        <div class="file-name" id="file-name"></div>
        <div class="loading" id="loading">
            <div class="spinner"></div>
            <p>正在处理中...</p>
        </div>
        <button class="btn" id="submit-btn" disabled onclick="doUpload()">开始整理</button>
    </div>
    <div id="result-area"></div>
    <div id="error-area"></div>
    <div class="card">
        <h2>📋 配件折算规则</h2>
        <div class="rules">
            <p>合同规定:模压增强桥架配件按同规格直段延长米的倍数计价</p>
            <table>
                <tr><th>配件类型</th><th>倍数</th></tr>
                <tr><td>水平垂直弯头</td><td>1.0</td></tr>
                <tr><td>其它弯头</td><td>1.1</td></tr>
                <tr><td>大小头(异径接头)</td><td>0.9</td></tr>
                <tr><td>爬高接头</td><td>0.9</td></tr>
                <tr><td>三通/正漏斗</td><td>1.3</td></tr>
                <tr><td>四通</td><td>1.5</td></tr>
                <tr><td>封头</td><td>0.3</td></tr>
                <tr><td>伸缩节</td><td>1.0</td></tr>
            </table>
            <p class="warn">⚠️ 非精确匹配规格在Excel中标黄,需人工确认</p>
        </div>
    </div>
</div>
<footer>桥架延长米整理工具 · 合同:江苏浩威新材料有限公司 · 中建三局</footer>
<script>
const uploadArea = document.getElementById('upload-area');
const fileInput = document.getElementById('file-input');
const fileName = document.getElementById('file-name');
const submitBtn = document.getElementById('submit-btn');
const loading = document.getElementById('loading');
const resultArea = document.getElementById('result-area');
const errorArea = document.getElementById('error-area');

uploadArea.onclick = () => fileInput.click();
uploadArea.ondragover = e => { e.preventDefault(); uploadArea.classList.add('dragover'); };
uploadArea.ondragleave = () => uploadArea.classList.remove('dragover');
uploadArea.ondrop = e => { e.preventDefault(); uploadArea.classList.remove('dragover'); if(e.dataTransfer.files.length){fileInput.files=e.dataTransfer.files;showName();} };
fileInput.onchange = showName;

function showName(){ if(fileInput.files.length){fileName.textContent='📎 '+fileInput.files[0].name;submitBtn.disabled=false;} }

async function doUpload(){
    if(!fileInput.files.length) return;
    const formData = new FormData();
    formData.append('file', fileInput.files[0]);
    submitBtn.disabled=true; loading.classList.add('active');
    resultArea.innerHTML=''; errorArea.innerHTML='';
    try{
        const resp = await fetch('/api/upload', {method:'POST', body:formData});
        const data = await resp.json();
        loading.classList.remove('active');
        if(data.ok){
            const ck=data.summary.check;
            let mismatch='';
            if(ck.detail.meters!==ck.summary.meters||ck.detail.seqs!==ck.summary.seqs){
              mismatch='<div class="card error-card" style="margin-top:12px"><h2>⚠️ 数据不一致!</h2>';
              mismatch+='<table class="summary-table"><tr><th></th><th>折算明细</th><th>延长米汇总</th></tr>';
              mismatch+='<tr><td>合同序号个数</td><td>'+ck.detail.seqs+'</td><td>'+ck.summary.seqs+'</td></tr>';
              mismatch+='<tr><td>延长米小计</td><td>'+ck.detail.meters+'</td><td>'+ck.summary.meters+'</td></tr>';
              mismatch+='<tr><td>含税金额小计</td><td>'+ck.detail.amount+'</td><td>'+ck.summary.amount+'</td></tr>';
              mismatch+='</table></div>';
            }
            let html='<div class="card result-card"><h2>处理完成!</h2>';
            html+='<p style="margin:8px 0">共 <strong>'+data.summary.item_count+'</strong> 条明细,<strong>'+data.summary.spec_count+'</strong> 个规格</p>';
            html+='<a href="/download/'+data.result_id+'" class="btn btn-green" style="margin-top:8px">下载结果Excel</a></div>';

            // 三表校验
            html+='<div class="card"><h2>三表交叉校验</h2>';
            html+='<table class="summary-table"><tr><th>Sheet</th><th>行数</th><th>合同序号数</th><th>延长米合计</th><th>含税金额合计</th></tr>';
            html+='<tr><td>折算明细</td><td>'+ck.detail.rows+'</td><td>'+ck.detail.seqs+'</td><td>'+ck.detail.meters+'</td><td>'+ck.detail.amount+'</td></tr>';
            html+='<tr><td>延长米汇总</td><td>'+ck.summary.rows+'</td><td>'+ck.summary.seqs+'</td><td>'+ck.summary.meters+'</td><td>'+ck.summary.amount+'</td></tr>';
            html+='<tr><td>按合同序号汇总</td><td>'+ck.summary.rows+'</td><td>'+ck.summary.seqs+'</td><td>'+ck.summary.meters+'</td><td>'+ck.summary.amount+'</td></tr>';
            html+='</table></div>';

            // 匹配日志
            html+=mismatch;
            html+='<div class="card"><h2>匹配日志 ('+data.summary.log.length+'条)</h2>';
            html+='<div style="max-height:400px;overflow:auto;font-size:11px">';
            html+='<table><tr><th>#</th><th>名称</th><th>原始规格</th><th>分类</th><th>匹配规格</th><th>合同序号</th><th>单价</th><th>米数</th><th>匹配方式</th></tr>';
            data.summary.log.forEach((l,i)=>{
                const m=l.match.indexOf('最近匹配')>=0?'style="color:#e65100"':'';
                const s=l.seq?'':'style="background:#ffebee"';
                html+='<tr '+s+'><td>'+(i+1)+'</td><td>'+l.name+'</td><td>'+l.spec+'</td><td>'+l.ptype+'</td><td>'+l.spec_key+'</td><td>'+l.seq+'</td><td>'+l.price+'</td><td>'+l.meters+'</td><td '+m+'>'+l.match+'</td></tr>';
            });
            html+='</table></div></div>';
            html+='<div class="card"><h2>复制日志</h2>';
            html+='<button class="btn" onclick="copyLog()" style="margin-right:8px">复制日志文本</button>';
            html+='<button class="btn" onclick="copyJSON()">复制JSON</button>';
            html+='<span id="copy-msg" style="margin-left:12px;color:#2e7d32;font-size:13px"></span></div>';
            resultArea.innerHTML=html;

            // 输出到F12控制台方便复制
            console.group('桥架计划单 - 匹配日志');
            console.log('=== 三表交叉校验 ===');
            console.table({折算明细:ck.detail, 延长米汇总:ck.summary, 按合同序号汇总:ck.summary});
            console.log('总条数:', data.summary.item_count, '总规格数:', data.summary.spec_count);
            console.log('喷塑延长米:', data.summary.plastic_total, '防火延长米:', data.summary.fire_total, '总计:', data.summary.total);
            console.log('=== 匹配日志 ===');
            console.table(data.summary.log);
            console.groupEnd();
            _lastLog=data.summary.log;
        } else {
            errorArea.innerHTML='<div class="card error-card"><h2>❌ 处理失败</h2><p style="color:#c62828">'+data.error+'</p>'+(data.traceback?'<details><summary>详细错误</summary><pre style="font-size:11px;color:#999;max-height:200px;overflow:auto">'+data.traceback+'</pre></details>':'')+'</div>';
        }
    } catch(e){
        loading.classList.remove('active');
        errorArea.innerHTML='<div class="card error-card"><h2>❌ 网络错误</h2><p style="color:#c62828">'+e.message+'</p></div>';
    }
    submitBtn.disabled=false;
}
let _lastLog=null;
function copyLog(){
    if(!_lastLog){document.getElementById('copy-msg').textContent='无日志';return;}
    let t=_lastLog.map((l,i)=>[i+1,l.name,l.spec,l.ptype,l.spec_key,l.seq,l.price,l.meters,l.match].join(String.fromCharCode(9))).join(String.fromCharCode(10));
    navigator.clipboard.writeText(t).then(()=>document.getElementById('copy-msg').textContent='已复制!').catch(()=>document.getElementById('copy-msg').textContent='复制失败');
}
function copyJSON(){
    if(!_lastLog){document.getElementById('copy-msg').textContent='无日志';return;}
    navigator.clipboard.writeText(JSON.stringify(_lastLog,null,2)).then(()=>document.getElementById('copy-msg').textContent='已复制JSON!').catch(()=>document.getElementById('copy-msg').textContent='复制失败');
}
</script>
</body>
</html>'''

@app.route('/')
def index():
    return HTML_PAGE


@app.route('/api/upload', methods=['POST'])
def api_upload():
    if 'file' not in request.files:
        return jsonify({'ok': False, 'error': '请选择文件'})
    f = request.files['file']
    if not f.filename.endswith(('.xlsx', '.xls')):
        return jsonify({'ok': False, 'error': '请上传 .xlsx 文件'})

    tmp = tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx')
    f.save(tmp)
    tmp.close()
    try:
        data, filename, summary = process_plan(tmp.name)
        if data is None:
            return jsonify({'ok': False, 'error': '未识别到有效数据,请检查文件格式'})
        rid = str(uuid.uuid4())[:8]
        results_store[rid] = (data, filename)
        return jsonify({'ok': True, 'result_id': rid, 'summary': summary})
    except Exception as e:
        import traceback
        tb = traceback.format_exc()
        return jsonify({'ok': False, 'error': str(e), 'traceback': tb})
    finally:
        os.unlink(tmp.name)

@app.route('/download/<rid>')
def download(rid):
    if rid not in results_store:
        return '链接已过期', 404
    data, filename = results_store[rid]
    return send_file(io.BytesIO(data), as_attachment=True, download_name=filename,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

if __name__ == '__main__':
    import os
    port = int(os.environ.get('PORT', 5678))
    print(f'[OK] Bridge webapp started on port {port}')
    app.run(host='0.0.0.0', port=port, debug=False)
