#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
物流追踪查询系统 v3
使用方法：
1. 把本文件和Excel数据表放在同一个文件夹
2. 双击运行（或命令行执行 python app.py）
3. 浏览器打开 http://localhost:5000
"""

import os
import re
import json
import io
import time
import glob
import requests
import pandas as pd
from flask import Flask, render_template_string, request, jsonify, redirect, send_file, send_from_directory

app = Flask(__name__)
LINGXING_URL = 'https://jeemak.lingxing.com/erp/home'

# ========== 自动查找同目录下的Excel文件 ==========
def find_excel():
    """在当前目录下查找包含'订单信息'的xlsx文件"""
    script_dir = os.path.dirname(os.path.abspath(__file__))
    for f in os.listdir(script_dir):
        if f.endswith(('.xlsx', '.xls')) and '订单信息' in f:
            return os.path.join(script_dir, f)
    # 找不到就列出所有xlsx（排除dingpan_data和template开头的文件）
    for f in os.listdir(script_dir):
        if f.endswith(('.xlsx', '.xls')) and not f.startswith('dingpan_data') and not f.startswith('template') and not f.startswith('lxdata_'):
            return os.path.join(script_dir, f)
    return None

EXCEL_PATH = find_excel()
if not EXCEL_PATH:
    print("=" * 50)
    print("  错误: 未找到Excel数据文件!")
    print("  请把Excel文件和app.py放在同一个文件夹")
    print("=" * 50)
    input("按回车键退出...")
    exit(1)

print(f"数据文件: {os.path.basename(EXCEL_PATH)}")

# ========== 物流商数据存储（必须在load_data之前定义）==========
_carrier_store = {'zd': [], 'jfq': [], 'nc': []}
CARRIER_DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'carrier_data')
os.makedirs(CARRIER_DATA_DIR, exist_ok=True)
# 查找生成文件夹路径
_GENERATE_DIR = None
_script_dir = os.path.dirname(os.path.abspath(__file__))

# 1. 先在同级目录查找
for _d in os.listdir(_script_dir):
    _full = os.path.join(_script_dir, _d)
    if os.path.isdir(_full) and '生成文件' in _d:
        _GENERATE_DIR = _full
        break

# 2. 再在上级目录查找
if not _GENERATE_DIR:
    _parent = os.path.dirname(_script_dir)
    for _d in os.listdir(_parent):
        _full = os.path.join(_parent, _d)
        if os.path.isdir(_full) and '生成文件' in _d:
            _GENERATE_DIR = _full
            break

# 3. 再在同级所有子目录查找
if not _GENERATE_DIR:
    for _root, _dirs, _files in os.walk(_script_dir):
        for _d in _dirs:
            if '生成文件' in _d:
                _GENERATE_DIR = os.path.join(_root, _d)
                break
        if _GENERATE_DIR:
            break

if _GENERATE_DIR:
    print(f'  生成文件目录: {_GENERATE_DIR}')
else:
    print('  警告: 未找到"生成文件"文件夹')
    print(f'  当前搜索目录: {_script_dir}')

# ========== 承运商识别 ==========

def identify_carrier(tracking_no):
    n = tracking_no.strip()
    if not n:
        return None, None
    if n.startswith('1Z'):
        return 'UPS', f'https://www.ups.com/track?tracknum={n}'
    if re.match(r'^\d{12}$', n):
        return 'FEDEX', f'https://www.fedex.com/fedextrack/?trknbr={n}'
    if n.startswith('JJD') or n.startswith('0034') or re.match(r'^\d{10}$', n):
        return 'DHL', f'https://www.dhl.com/cn-zh/home/tracking.html?tracking-id={n}'
    if re.match(r'^\d{14}$', n):
        return 'DPD(UK)', f'https://www.dpd.co.uk/tracking/tracking.do?search={n}'
    if re.match(r'^\d{15}$', n):
        return 'FEDEX', f'https://www.fedex.com/fedextrack/?trknbr={n}'
    if n.startswith('365'):
        return 'FEDEX', f'https://www.fedex.com/fedextrack/?trknbr={n}'
    return '未知', None


def get_17track_url(tracking_no):
    return f'https://t.17track.net/zh-cn#nums={tracking_no.strip()}'


# ========== 数据加载 ==========

DISPLAY_COLUMNS = [
    ('序号', '序号'), ('月份', '月份'), ('分类', '分类'), ('状态', '状态'),
    ('快递单', '快递单'), ('出库日期', '出库日期'), ('创建时间', '创建时间'),
    ('建单人', '建单人'), ('领星单号', '领星单号'), ('FBA号', 'FBA号'),
    ('国家', '国家'), ('地区分类', '地区分类'), ('箱数', '箱数'),
    ('数量', '数量'), ('收件仓库', '收件仓库'), ('运输方式', '运输方式'),
    ('运输方式分类', '运输方式分类'), ('物流商', '物流商'),
    ('签收状态', '签收状态'), ('最新货物状态', '最新货物状态'),
    ('物流单号', '物流单号'), ('FBA签收时间', 'FBA签收时间'),
    ('预估时效(天)', '预估时效(天)'), ('预估到达日期', '预估到达日期'),
    ('签收时效(天)', '签收时效(天)'), ('是否按预估时效到达', '是否按预估时效到达'),
    ('备注', '备注'),
]


def load_pivot_data(sheet_name, header_row=2):
    df = pd.read_excel(EXCEL_PATH, sheet_name=sheet_name, header=None)
    cols = [str(c).strip() for c in df.iloc[header_row].tolist()]
    data_rows = df.iloc[header_row+1:].copy()
    data_rows.columns = cols
    data_rows = data_rows.dropna(how='all')
    groups = []
    current_group = None
    current_sub = None
    for _, row in data_rows.iterrows():
        val0 = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
        val1 = str(row.iloc[1]).strip() if pd.notna(row.iloc[1]) else ''
        val2 = str(row.iloc[2]).strip() if len(row) > 2 and pd.notna(row.iloc[2]) else ''
        val2 = val2.replace('\t', '').strip()
        if val0 and val0 != 'nan':
            if current_group:
                groups.append(current_group)
            current_group = {'name': val0, 'children': []}
            current_sub = None
        if val1 and val1 != 'nan':
            current_sub = {'name': val1, 'items': []}
            if current_group:
                current_group['children'].append(current_sub)
        if val2 and val2 != 'nan':
            if current_sub:
                current_sub['items'].append(val2)
            elif current_group:
                current_group['children'].append({'name': '', 'items': [val2]})
    if current_group:
        groups.append(current_group)
    return groups


def load_data():
    print("正在加载数据...")
    data = {}

    df = pd.read_excel(EXCEL_PATH, sheet_name='2026年订单信息', header=2)
    df.columns = [str(c).strip() for c in df.columns]
    df = df[df['序号'].notna() & (df['序号'] != '序号')].copy()

    for col in ['出库日期', '创建时间', 'FBA签收时间', '预估到达日期']:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors='coerce')

    def extract_tracking(row):
        raw = str(row.get('物流单号', ''))
        if not raw or raw == 'nan':
            return []
        nos = [x.strip() for x in raw.replace('\\n', '\n').split('\n') if x.strip() and x.strip() != 'nan']
        result = []
        for tn in nos:
            carrier, url = identify_carrier(tn)
            result.append({'no': tn, 'carrier': carrier or '未知', 'url': url, 'track17': get_17track_url(tn)})
        return result

    df['_tracking_list'] = df.apply(extract_tracking, axis=1)

    # ========== 用钉盘数据VLOOKUP匹配（通过领星单号） ==========
    dingpan_records, _ = _load_dingpan_data()
    if dingpan_records:
        # 构建领星单号 -> 钉盘数据 的映射
        dp_map = {}
        for dr in dingpan_records:
            lx_no = str(dr.get('领星单号', '')).strip()
            if lx_no and lx_no != 'nan':
                dp_map[lx_no] = dr
        # 确保目标列类型兼容
        for col in ['快递单', '国家', '运输方式', '物流商']:
            if col in df.columns:
                df[col] = df[col].astype(object)
        matched_count = 0
        for idx, row in df.iterrows():
            lx_no = str(row.get('领星单号', '')).strip()
            if lx_no and lx_no in dp_map and lx_no != 'nan':
                dp = dp_map[lx_no]
                # 快递单 <- 运单号.1（后面一列运单号）
                dp_yd = str(dp.get('运单号.1', '')).strip()
                if dp_yd and dp_yd != 'nan' and (not str(row.get('快递单', '')).strip() or str(row.get('快递单', '')).strip() == 'nan'):
                    df.at[idx, '快递单'] = dp_yd
                # 出库日期（处理Excel序列号和普通日期格式）
                dp_date_raw = dp.get('出库日期', '')
                if dp_date_raw is not None and str(dp_date_raw).strip() and str(dp_date_raw).strip() != 'nan':
                    dp_date_str = str(dp_date_raw).strip()
                    try:
                        # 如果是纯数字（Excel序列号），转换为日期
                        if dp_date_str.isdigit():
                            from datetime import datetime, timedelta
                            dp_date_val = datetime(1899, 12, 30) + timedelta(days=int(dp_date_str))
                            df.at[idx, '出库日期'] = dp_date_val
                        else:
                            df.at[idx, '出库日期'] = dp_date_str
                    except:
                        df.at[idx, '出库日期'] = dp_date_str
                # 国家
                dp_country = str(dp.get('国家', '')).strip()
                if dp_country and dp_country != 'nan':
                    df.at[idx, '国家'] = dp_country
                # 箱数 <- 总箱数（转为数字）
                dp_boxes = str(dp.get('总箱数', '')).strip()
                if dp_boxes and dp_boxes != 'nan':
                    try:
                        df.at[idx, '箱数'] = int(float(dp_boxes))
                    except:
                        df.at[idx, '箱数'] = dp_boxes
                # 运输方式 <- 渠道
                dp_channel = str(dp.get('渠道', '')).strip()
                if dp_channel and dp_channel != 'nan':
                    df.at[idx, '运输方式'] = dp_channel
                # 物流商
                dp_carrier = str(dp.get('物流商', '')).strip()
                if dp_carrier and dp_carrier != 'nan':
                    df.at[idx, '物流商'] = dp_carrier
                matched_count += 1
        print(f"  钉盘VLOOKUP匹配: {matched_count}/{len(df)} 条")

    # ========== 加载导入的订单信息并匹配 ==========
    _order_import_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'order_data')
    _order_import_path = os.path.join(_order_import_dir, 'order_import.xlsx')
    if os.path.exists(_order_import_path):
        try:
            _oidf = pd.read_excel(_order_import_path, header=0)
            _oidf.columns = [str(c).strip() for c in _oidf.columns]
            _oidf = _oidf.dropna(how='all')
            _oi_map = {}
            for _, _oirow in _oidf.iterrows():
                _oi_kd = str(_oirow['快递单']).strip().replace('\n','').replace('\t','').replace(' ','')
                if _oi_kd and _oi_kd != 'nan':
                    _oi_map[_oi_kd] = _oirow
            _oi_match = 0
            _oi_update = 0
            for _oi_idx, _oi_order_row in df.iterrows():
                _oi_kd = str(_oi_order_row['快递单']).strip().replace('\n','').replace('\t','').replace(' ','')
                _oi_lx = str(_oi_order_row['领星单号']).strip().replace('\n','').replace('\t','').replace(' ','')
                _oi_imp = None
                if _oi_kd and _oi_kd != 'nan' and _oi_kd in _oi_map:
                    _oi_imp = _oi_map[_oi_kd]
                elif _oi_lx and _oi_lx != 'nan' and _oi_lx in _oi_map:
                    _oi_imp = _oi_map[_oi_lx]
                if _oi_imp is not None:
                    _oi_match += 1
                    for _oi_col in ['物流单号', '签收状态', '最新货物状态', 'FBA签收时间', '出库日期', '国家', '箱数', '数量', '收件仓库', '运输方式', '运输方式分类', '物流商', '备注']:
                        _oi_val = str(_oi_imp[_oi_col]).strip()
                        if _oi_val and _oi_val != 'nan' and _oi_val != 'None':
                            _oi_existing = str(_oi_order_row.get(_oi_col, '')).strip()
                            if not _oi_existing or _oi_existing == 'nan' or _oi_existing == '-' or _oi_existing == 'None':
                                df.at[_oi_idx, _oi_col] = _oi_val
                                _oi_update += 1
            print(f"  导入订单信息匹配: {_oi_match}/{len(df)} 条, 更新{_oi_update}个字段")
        except Exception as _oi_e:
            import traceback
            traceback.print_exc()
            print(f"  导入订单信息匹配失败: {_oi_e}")

    records = []
    for _, row in df.iterrows():
        rec = {}
        for col, label in DISPLAY_COLUMNS:
            val = row.get(col, '')
            if pd.isna(val):
                val = ''
            elif isinstance(val, pd.Timestamp):
                val = val.strftime('%Y-%m-%d') if not pd.isna(val) else ''
            else:
                val = str(val)
            rec[col] = val
        rec['_tracking_list'] = row['_tracking_list']
        records.append(rec)

    data['orders'] = records
    # 按创建时间倒序（最新日期在前）
    data['orders'].sort(key=lambda x: x.get('创建时间', '') or x.get('出库日期', ''), reverse=True)
    print(f"  订单信息: {len(records)} 条")

    creators = sorted(set(r['建单人'] for r in records if r['建单人'] and r['建单人'] != 'nan'))
    data['creators'] = creators

    try:
        data['zd_pivot'] = load_pivot_data('ZD转单号透视', header_row=2)
        print(f"  ZD转单号透视: {len(data['zd_pivot'])} 组")
    except:
        data['zd_pivot'] = []
        print("  ZD转单号透视: 未找到该Sheet")

    try:
        data['jfq_pivot'] = load_pivot_data('JFQ转单号透视', header_row=2)
        print(f"  JFQ转单号透视: {len(data['jfq_pivot'])} 组")
    except:
        data['jfq_pivot'] = []
        print("  JFQ转单号透视: 未找到该Sheet")

    try:
        data['nc_pivot'] = load_pivot_data('NC转单号透视', header_row=2)
        print(f"  NC转单号透视: {len(data['nc_pivot'])} 组")
    except:
        data['nc_pivot'] = []
        print("  NC转单号透视: 未找到该Sheet")

    # 加载物流商明细数据
    for _ctype in ['zd', 'jfq', 'nc']:
        _records = []
        _excel_path = os.path.join(CARRIER_DATA_DIR, f'{_ctype}_data.xlsx')
        if os.path.exists(_excel_path):
            try:
                _df = pd.read_excel(_excel_path, header=0)
                _df.columns = [str(c).strip() for c in _df.columns]
                _df = _df.dropna(how='all')
                for _, _row in _df.iterrows():
                    _rec = {}
                    for _col in _df.columns:
                        _val = _row.get(_col, '')
                        if pd.isna(_val):
                            _val = ''
                        elif isinstance(_val, float) and _val == int(_val):
                            _val = str(int(_val))
                        else:
                            _val = str(_val)
                        _rec[_col] = _val
                    _records.append(_rec)
                print(f'  已加载 {_ctype} 物流单号: {len(_records)} 条')
            except Exception as _e:
                print(f'  加载 {_ctype} 失败: {_e}')
        data['carrier_' + _ctype] = _records
        _carrier_store[_ctype] = _records

    print("数据加载完成!")
    return data


# ========== HTML模板 ==========

HTML_TEMPLATE = r'''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>物流追踪查询系统</title>
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<style>
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC","Microsoft YaHei",sans-serif;background:#f0f2f5;color:#333}
.header{background:linear-gradient(135deg,#1a73e8 0%,#0d47a1 100%);color:#fff;padding:20px 0;box-shadow:0 2px 8px rgba(0,0,0,.15);position:sticky;top:0;z-index:100}
.header h1{text-align:center;font-size:24px;font-weight:600}
.header p{text-align:center;font-size:13px;opacity:.85;margin-top:4px}
.container{max-width:1600px;margin:0 auto;padding:20px 16px}
.toolbar{background:#fff;border-radius:10px;padding:16px 20px;box-shadow:0 2px 8px rgba(0,0,0,.06);margin-bottom:16px;display:flex;gap:12px;align-items:center;flex-wrap:wrap}
.toolbar label{font-size:13px;color:#666;font-weight:500;white-space:nowrap}
.toolbar input,.toolbar select{padding:8px 12px;border:1.5px solid #ddd;border-radius:6px;font-size:14px;outline:none;transition:border .2s}
.toolbar input:focus,.toolbar select:focus{border-color:#1a73e8}
.toolbar input[type=text]{width:240px}
.toolbar input[type=date]{width:150px}
.btn{padding:8px 20px;border:none;border-radius:6px;font-size:14px;cursor:pointer;font-weight:500;transition:all .2s}
.btn-primary{background:#1a73e8;color:#fff}
.btn-primary:hover{background:#1557b0}
.btn-secondary{background:#f0f0f0;color:#333}
.btn-secondary:hover{background:#e0e0e0}
.btn-success{background:#2e7d32;color:#fff}
.btn-success:hover{background:#1b5e20}
.toolbar-right{margin-left:auto;display:flex;gap:8px;align-items:center}
.summary{display:flex;gap:12px;margin-bottom:14px;flex-wrap:wrap}
.summary .badge{padding:5px 12px;border-radius:16px;font-size:12px;font-weight:500}
.badge.total{background:#e3f2fd;color:#1565c0}
.badge.delivered{background:#e8f5e9;color:#2e7d32}
.badge.transit{background:#fff3e0;color:#e65100}
.badge.pending{background:#f3e5f5;color:#6a1b9a}
.badge.other{background:#f5f5f5;color:#666}
.table-wrap{background:#fff;border-radius:10px;box-shadow:0 2px 8px rgba(0,0,0,.06);overflow:hidden}
.table-scroll{overflow-x:auto;max-height:calc(100vh - 240px);overflow-y:auto}
table{width:100%;border-collapse:collapse;font-size:13px;white-space:nowrap}
thead{position:sticky;top:0;z-index:10}
th{background:#f8f9fa;padding:10px 12px;text-align:left;font-weight:600;color:#555;border-bottom:2px solid #e0e0e0;font-size:12px}
td{padding:8px 12px;border-bottom:1px solid #f0f0f0;max-width:200px;overflow:hidden;text-overflow:ellipsis}
tr:hover td{background:#f8fbff}
tr.row-delivered td{background:#f0fff0}
tr.row-transit td{background:#fffdf0}
.s-tag{display:inline-block;padding:2px 8px;border-radius:10px;font-size:11px;font-weight:500}
.s-tag.delivered{background:#c8e6c9;color:#2e7d32}
.s-tag.transit{background:#ffe0b2;color:#e65100}
.s-tag.pending{background:#e1bee7;color:#6a1b9a}
.s-tag.unknown{background:#eee;color:#666}
.s-tag.exception{background:#ffcdd2;color:#c62828}
.tracking-tags{display:flex;flex-wrap:wrap;gap:4px}
.t-tag{display:inline-flex;align-items:center;gap:3px;padding:2px 8px;border-radius:4px;font-size:11px;font-family:monospace;cursor:pointer;text-decoration:none;transition:all .15s;border:1px solid transparent}
.t-tag:hover{transform:translateY(-1px);box-shadow:0 2px 6px rgba(0,0,0,.15)}
.t-tag.ups{background:#fff3e0;color:#644117;border-color:#ffcc80}
.t-tag.fedex{background:#f3e5f5;color:#4d148c;border-color:#ce93d8}
.t-tag.dhl{background:#fffde7;color:#f57f17;border-color:#fff176}
.t-tag.dpd{background:#ffebee;color:#dc0032;border-color:#ef9a9a}
.t-tag.default{background:#e3f2fd;color:#1565c0;border-color:#90caf9}
.t-tag .carrier-name{font-size:9px;font-family:sans-serif;opacity:.7;font-weight:600}
.modal-overlay{display:none;position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(0,0,0,.5);z-index:1000;justify-content:center;align-items:center}
.modal-overlay.active{display:flex}
.modal{background:#fff;border-radius:14px;width:90%;max-width:900px;max-height:85vh;display:flex;flex-direction:column;box-shadow:0 20px 60px rgba(0,0,0,.3);overflow:hidden}
.modal-header{display:flex;justify-content:space-between;align-items:center;padding:16px 20px;border-bottom:1px solid #eee;background:#f8f9fa}
.modal-header h2{font-size:16px;color:#333}
.modal-close{width:32px;height:32px;border:none;background:#eee;border-radius:50%;font-size:18px;cursor:pointer;display:flex;align-items:center;justify-content:center;transition:background .2s}
.modal-close:hover{background:#ddd}
.modal-body{flex:1;overflow-y:auto;padding:20px}
.detail-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(200px,1fr));gap:10px;margin-bottom:20px}
.detail-item{padding:8px 12px;background:#f8f9fa;border-radius:6px}
.detail-item .dl{font-size:11px;color:#888;margin-bottom:2px}
.detail-item .dv{font-size:14px;color:#333;font-weight:500;word-break:break-all}
.tracking-embed-section{margin-top:16px;padding-top:16px;border-top:2px solid #e3f2fd}
.tracking-embed-section h3{font-size:15px;color:#1a73e8;margin-bottom:12px;display:flex;align-items:center;gap:6px}
.track-tabs{display:flex;gap:6px;margin-bottom:12px;flex-wrap:wrap}
.track-tab{padding:6px 14px;border-radius:6px;font-size:12px;cursor:pointer;border:1.5px solid #ddd;background:#fff;transition:all .2s;font-weight:500}
.track-tab.active{background:#1a73e8;color:#fff;border-color:#1a73e8}
.track-tab:hover:not(.active){background:#f0f7ff;border-color:#90caf9}
.track-frame-wrap{border:1px solid #e0e0e0;border-radius:8px;overflow:hidden;background:#fafafa}
.track-frame-wrap iframe{width:100%;height:500px;border:none}
.track-actions{display:flex;gap:8px;margin-top:10px}
.track-actions a{padding:6px 14px;border-radius:6px;font-size:12px;text-decoration:none;font-weight:500;transition:all .2s}
.track-actions a.btn-17t{background:#1a73e8;color:#fff}
.track-actions a.btn-17t:hover{background:#1557b0}
.track-actions a.btn-carrier{background:#f5f5f5;color:#333;border:1px solid #ddd}
.track-actions a.btn-carrier:hover{background:#eee}
.head-leg-section{margin-top:16px;padding-top:16px;border-top:1px solid #eee}
.head-leg-section h3{font-size:14px;color:#555;margin-bottom:8px}
.carrier-btn{display:inline-flex;align-items:center;gap:6px;padding:8px 16px;background:#f0f7ff;border:1px solid #bbdefb;border-radius:8px;color:#1565c0;text-decoration:none;font-size:13px;font-weight:500;transition:all .2s}
.carrier-btn:hover{background:#e3f2fd}
.pagination{display:flex;justify-content:center;align-items:center;gap:8px;padding:16px;background:#fff;border-top:1px solid #eee}
.pagination button{padding:6px 14px;border:1px solid #ddd;border-radius:6px;background:#fff;cursor:pointer;font-size:13px;transition:all .2s}
.pagination button:hover:not(:disabled){background:#e3f2fd;border-color:#90caf9}
.pagination button:disabled{opacity:.4;cursor:not-allowed}
.pagination .page-info{font-size:13px;color:#666}
.note-cell{max-width:150px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;cursor:pointer}
.note-cell:hover{color:#1a73e8}
.note-full{background:#fffde7;border-left:3px solid #ffc107;padding:10px 14px;border-radius:0 6px 6px 0;font-size:13px;margin-top:8px;white-space:pre-wrap;word-break:break-all}
.tab-nav{display:flex;gap:0;background:#fff;border-radius:10px 10px 0 0;box-shadow:0 2px 8px rgba(0,0,0,.06);overflow:hidden;margin-bottom:0}
.tab-btn{padding:12px 24px;border:none;background:#f8f9fa;font-size:14px;font-weight:500;cursor:pointer;transition:all .2s;border-bottom:3px solid transparent;color:#666}
.tab-btn:hover{background:#e3f2fd;color:#1a73e8}
.tab-btn.active{background:#fff;color:#1a73e8;border-bottom-color:#1a73e8;font-weight:600}
.tab-content{display:none}
.tab-content.active{display:block}
.pivot-wrap{background:#fff;border-radius:0 0 10px 10px;box-shadow:0 2px 8px rgba(0,0,0,.06);overflow:hidden}
.pivot-search{padding:12px 20px;border-bottom:1px solid #eee;display:flex;gap:12px;align-items:center}
.pivot-search input{padding:8px 12px;border:1.5px solid #ddd;border-radius:6px;font-size:14px;outline:none;width:300px}
.pivot-search input:focus{border-color:#1a73e8}
.pivot-tree{max-height:calc(100vh - 320px);overflow-y:auto;padding:8px 0}
.pivot-group{margin:0 12px 4px;border:1px solid #e8e8e8;border-radius:8px;overflow:hidden}
.pivot-group-header{display:flex;align-items:center;gap:8px;padding:10px 14px;background:#f8f9fa;cursor:pointer;font-weight:600;font-size:13px;transition:background .15s;user-select:none}
.pivot-group-header:hover{background:#e8f0fe}
.pivot-group-header .arrow{transition:transform .2s;font-size:10px;color:#999}
.pivot-group-header .arrow.open{transform:rotate(90deg)}
.pivot-group-header .g-name{color:#1a73e8}
.pivot-group-header .g-count{font-size:11px;color:#999;font-weight:normal;margin-left:auto}
.pivot-children{display:none}
.pivot-children.open{display:block}
.pivot-sub{display:flex;align-items:center;gap:8px;padding:6px 14px 6px 32px;font-size:12px;color:#555;border-top:1px solid #f0f0f0}
.pivot-sub .s-name{color:#333;font-weight:500}
.pivot-item{display:flex;align-items:center;gap:8px;padding:5px 14px 5px 52px;font-size:12px;font-family:monospace;border-top:1px solid #f8f8f8}
.pivot-item a{color:#333;text-decoration:none;transition:color .15s}
.pivot-item a:hover{color:#1a73e8}
.pivot-item .carrier-badge{font-size:9px;font-family:sans-serif;padding:1px 6px;border-radius:3px;font-weight:600}
.pivot-item .carrier-badge.ups{background:#fff3e0;color:#644117}
.pivot-item .carrier-badge.fedex{background:#f3e5f5;color:#4d148c}
.pivot-item .carrier-badge.dhl{background:#fffde7;color:#f57f17}
.pivot-item .carrier-badge.dpd{background:#ffebee;color:#dc0032}
.pivot-item .carrier-badge.default{background:#e3f2fd;color:#1565c0}
.pivot-item .track-btn{margin-left:auto;font-size:11px;padding:2px 8px;border-radius:4px;background:#1a73e8;color:#fff;text-decoration:none;opacity:0;transition:opacity .15s}
.pivot-item:hover .track-btn{opacity:1}
.pivot-stats{padding:10px 20px;font-size:12px;color:#888}
</style>
</head>
<body>
<div class="header">
    <h1>&#128666; 物流追踪查询系统 <small style="font-size:12px;color:#aaa">v3.0</small></h1>
    <p>2026年订单信息总览 | 输入单号或日期快速定位 | 点击快递单号查看轨迹</p>
</div>
<div class="container">
    <div class="tab-nav">
        <button class="tab-btn active" onclick="switchTab('orders')">&#128203; 订单信息</button>
        <button class="tab-btn" onclick="switchTab('dingpan')">&#128203; 钉盘数据</button>
        <button class="tab-btn" onclick="switchTab('zd')">&#128230; 仲达物流单号明细</button>
        <button class="tab-btn" onclick="switchTab('jfq')">&#128230; 金飞旗物流单号明细</button>
        <button class="tab-btn" onclick="switchTab('nc')">&#128230; 奈川物流单号明细</button>
    </div>
    <div class="tab-content active" id="tab-orders">
    <div class="toolbar">
        <label>单号搜索:</label>
        <input type="text" id="searchInput" placeholder="发货单/快递单/FBA号..." autofocus>
        <label>建单人:</label>
        <select id="creatorFilter"><option value="">全部</option></select>
        <label>出库日期:</label>
        <input type="date" id="dateFrom">
        <span style="color:#999">~</span>
        <input type="date" id="dateTo">
        <label>签收状态:</label>
        <select id="statusFilter">
            <option value="">全部</option>
            <option value="已签收">已签收</option>
            <option value="运输中">运输中</option>
            <option value="查验中">查验中</option>
        </select>
        <label>物流商:</label>
        <select id="carrierFilter"><option value="">全部</option></select>
        <label>签收日期辅助列:</label>
        <input type="text" id="signDateFilter" placeholder="搜索签收日期辅助列..." style="padding:6px 12px;border:1px solid #ccc;border-radius:4px;font-size:13px;width:180px">
        <div class="toolbar-right">
            <button class="btn btn-primary" onclick="applyFilters()">&#128269; 筛选</button>
            <button class="btn btn-secondary" onclick="resetFilters()">&#128260; 重置</button>
            <span id="resultCount" style="font-size:13px;color:#888"></span>
        </div>
    </div>
    <div class="toolbar" style="justify-content:space-between">
        <div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap">
            <div style="position:relative;display:inline-block">
                <button class="btn btn-success" onclick="toggleImportMenu()" id="importBtn" style="font-size:13px;padding:8px 16px">&#128230; 导入订单数据 &#9662;</button>
                <div id="importMenu" style="display:none;position:absolute;top:100%;left:0;background:#fff;border:1px solid #ddd;border-radius:6px;box-shadow:0 4px 12px rgba(0,0,0,.15);z-index:200;min-width:180px;overflow:hidden">
                    <a href="javascript:void(0)" onclick="showImportModal();hideImportMenu()" style="display:block;padding:10px 16px;font-size:13px;color:#333;text-decoration:none;border-bottom:1px solid #f0f0f0">&#128229; 导入领星数据</a>
                    <a href="javascript:void(0)" onclick="showOrderImport();hideImportMenu()" style="display:block;padding:10px 16px;font-size:13px;color:#333;text-decoration:none">&#128229; 导入订单信息</a>
                </div>
            </div>
            <button class="btn" style="background:#ff9800;color:#fff;border-color:#ff9800;font-size:13px;padding:8px 18px" onclick="showAddOrderModal()">&#10133; 新增订单</button>
            <button class="btn btn-secondary" style="font-size:13px;padding:8px 16px" onclick="exportOrders()">&#128228; 导出订单信息</button>
            <span id="importMsg" style="font-size:12px;color:#2e7d32"></span>
        </div>
    </div>
    <div class="summary" id="summary"></div>
    <div class="table-wrap">
        <div class="table-scroll">
            <table><thead><tr id="tableHead"></tr></thead><tbody id="tableBody"></tbody></table>
        </div>
        <div class="pagination" id="pagination"></div>
    </div>
    </div>
    <div class="tab-content" id="tab-zd">
        <div class="pivot-search">
            <input type="text" id="zdSearch" placeholder="搜索客户运单号/物流单号..." oninput="renderCarrierTree('zd')">
            <button class="btn btn-success" style="font-size:13px;padding:8px 16px" onclick="showCarrierImport('zd')">&#128230; 导入仲达数据</button>
            <span id="zdStats" style="font-size:12px;color:#999"></span>
        </div>
        <div class="pivot-tree" id="zdTree"></div>
    </div>
    <div class="tab-content" id="tab-jfq">
        <div class="pivot-search">
            <input type="text" id="jfqSearch" placeholder="搜索客户运单号/物流单号..." oninput="renderCarrierTree('jfq')">
            <button class="btn btn-success" style="font-size:13px;padding:8px 16px" onclick="showCarrierImport('jfq')">&#128230; 导入金飞旗数据</button>
            <span id="jfqStats" style="font-size:12px;color:#999"></span>
        </div>
        <div class="pivot-tree" id="jfqTree"></div>
    </div>
    <div class="tab-content" id="tab-nc">
        <div class="pivot-search">
            <input type="text" id="ncSearch" placeholder="搜索客户运单号/物流单号..." oninput="renderCarrierTree('nc')">
            <button class="btn btn-success" style="font-size:13px;padding:8px 16px" onclick="showCarrierImport('nc')">&#128230; 导入奈川数据</button>
            <span id="ncStats" style="font-size:12px;color:#999"></span>
        </div>
        <div class="pivot-tree" id="ncTree"></div>
    </div>
    <!-- Tab6: 导入出库数据 -->
    <div class="tab-content" id="tab-outbound">
        <div class="toolbar">
            <span style="font-size:14px;font-weight:600;color:#333">&#128230; 物流出库登记表</span>
            <label for="importOutbound2"><span class="btn btn-success" style="font-size:12px;padding:6px 14px;cursor:pointer">&#128230; 导入物流出库登记表</span></label>
            <input type="file" id="importOutbound2" accept=".xlsx,.xls" style="display:none" onchange="importFile(this,'outbound')">
            <a href="/template/outbound" download class="btn btn-secondary" style="font-size:12px;padding:6px 14px;text-decoration:none">&#128196; 下载导入模板</a>
            <span id="outboundImportMsg" style="font-size:12px;color:#2e7d32"></span>
            <span id="outboundCount" style="font-size:13px;color:#888;margin-left:auto"></span>
        </div>
        <div class="table-wrap">
            <div class="table-scroll" style="max-height:calc(100vh - 280px)">
                <table>
                    <thead><tr id="outboundTableHead"><th>#</th></tr></thead>
                    <tbody id="outboundTableBody"><tr><td colspan="20" style="text-align:center;padding:40px;color:#999">暂无导入数据，请点击上方"导入物流出库登记表"按钮</td></tr></tbody>
                </table>
            </div>
        </div>
    </div>
    <!-- 钉盘数据Tab -->
    <div class="tab-content" id="tab-dingpan">
    <div class="toolbar" style="display:flex;align-items:center;gap:12px;flex-wrap:wrap;padding:12px 16px;background:#fff;border-radius:10px;box-shadow:0 2px 8px rgba(0,0,0,.06);margin-bottom:12px">
        <button class="btn btn-success" style="font-size:13px;padding:8px 16px" onclick="showDingpanImportModal()">&#128228; 导入钉盘数据</button>
        <input type="text" id="dingpanSearchInput" placeholder="按领星单号搜索..." style="padding:6px 12px;border:1px solid #ccc;border-radius:4px;font-size:13px;width:180px" oninput="filterDingpanData()">
        <span id="dingpanImportMsg" style="font-size:12px;color:#666"></span>
        <span style="flex:1"></span>
        <span id="dingpanInfo" style="font-size:12px;color:#888"></span>
    </div>
    <div class="table-wrap">
        <div class="table-scroll" style="max-height:calc(100vh - 240px)">
            <table>
                <thead><tr id="dingpanTableHead"><th>#</th></tr></thead>
                <tbody id="dingpanTableBody"><tr><td colspan="20" style="text-align:center;padding:40px;color:#999">暂无数据，请点击上方"导入钉盘Excel"按钮导入2026年数据</td></tr></tbody>
            </table>
        </div>
    </div>
    </div>
</div>
<!-- 导入钉盘数据弹窗 -->
<div class="modal-overlay" id="dingpanImportModal">
    <div class="modal" style="max-width:500px">
        <div class="modal-header">
            <h3>&#128228; 导入钉盘数据</h3>
            <span class="modal-close" onclick="closeDingpanImportModal()">&times;</span>
        </div>
        <div class="modal-body" style="padding:20px">
            <p style="font-size:12px;color:#666;margin-bottom:12px">请按模板格式填写数据后导入，系统自动匹配订单信息。</p>
            <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap">
                <label for="importDingpan"><span class="btn btn-secondary" style="font-size:12px;padding:6px 14px;cursor:pointer">&#128229; 选择文件</span></label>
                <input type="file" id="importDingpan" accept=".xlsx,.xls" style="display:none" onchange="importDingpanFile(this)">
                <a href="/template/dingpan" download class="btn btn-secondary" style="font-size:11px;padding:5px 10px;text-decoration:none;color:#666">&#128196; 下载模板</a>
                <span id="dingpanFileStatus" style="font-size:12px;color:#999">未选择文件</span>
            </div>
        </div>
        <div class="modal-footer" style="padding:12px 20px;border-top:1px solid #eee;text-align:right">
            <button class="btn btn-secondary" onclick="closeDingpanImportModal()">关闭</button>
        </div>
    </div>
</div>
<!-- 新增订单弹窗（单个+批量） -->
<div class="modal-overlay" id="addOrderModal">
    <div class="modal" style="max-width:520px">
        <div class="modal-header">
            <h3>&#10133; 新增订单</h3>
            <span class="modal-close" onclick="closeAddOrderModal()">&times;</span>
        </div>
        <div class="modal-body" style="padding:20px">
            <!-- 单个新增 -->
            <div style="margin-bottom:16px;padding:12px;background:#fffbe6;border:1px solid #ffe0b2;border-radius:6px">
                <div style="font-size:13px;font-weight:600;color:#e65100;margin-bottom:8px">&#128221; 单个新增</div>
                <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap">
                    <label style="font-size:12px;color:#555">领星单号:</label>
                    <input type="text" id="newLxNo" placeholder="输入领星单号后回车..." style="padding:6px 12px;border:1px solid #ccc;border-radius:4px;font-size:13px;width:180px" onkeydown="if(event.key==='Enter'){event.preventDefault();lookupNewRow();}">
                    <button class="btn btn-success" style="font-size:12px;padding:6px 14px" onclick="lookupNewRow()">&#128269; 查询匹配</button>
                    <button class="btn btn-secondary" style="font-size:12px;padding:6px 14px" onclick="addNewRow()">&#10003; 确认添加</button>
                </div>
                <div id="newRowPreview" style="margin-top:8px;font-size:12px;color:#555"></div>
                <span id="newRowMsg" style="font-size:12px;color:#666"></span>
            </div>
            <!-- 批量导入 -->
            <div style="padding:12px;background:#e8f5e9;border:1px solid #c8e6c9;border-radius:6px">
                <div style="font-size:13px;font-weight:600;color:#2e7d32;margin-bottom:8px">&#128230; 批量导入领星单号</div>
                <p style="font-size:12px;color:#666;margin-bottom:8px">Excel每行一个领星单号，系统自动匹配钉盘数据并添加为订单。</p>
                <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap">
                    <label for="lxBatchFile"><span class="btn btn-secondary" style="font-size:12px;padding:6px 14px;cursor:pointer">&#128229; 选择文件</span></label>
                    <input type="file" id="lxBatchFile" accept=".xlsx,.xls" style="display:none" onchange="doLxBatchImport(this)">
                    <a href="/template/lx_batch" download class="btn btn-secondary" style="font-size:11px;padding:5px 10px;text-decoration:none;color:#666">&#128196; 下载模板</a>
                    <span id="lxBatchFileStatus" style="font-size:12px;color:#999">未选择文件</span>
                </div>
            </div>
        </div>
        <div class="modal-footer" style="padding:12px 20px;border-top:1px solid #eee;text-align:right">
            <button class="btn btn-secondary" onclick="closeAddOrderModal()">关闭</button>
        </div>
    </div>
</div>
<!-- 导入领星数据弹窗 -->
<div class="modal-overlay" id="importModal">
    <div class="modal" style="max-width:560px">
        <div class="modal-header">
            <h3>&#128230; 导入领星数据</h3>
            <span class="modal-close" onclick="closeImportModal()">&times;</span>
        </div>
        <div class="modal-body" style="padding:20px">
            <div style="margin-bottom:20px">
                <label style="display:block;font-size:13px;font-weight:600;color:#333;margin-bottom:6px">1. 发货单详情和装箱信息</label>
                <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap">
                    <label for="importFHD"><span class="btn btn-secondary" style="font-size:12px;padding:6px 14px;cursor:pointer">&#128229; 选择文件导入</span></label>
                    <input type="file" id="importFHD" accept=".xlsx,.xls" style="display:none" onchange="importLxData(this,'fhd')">
                    <a href="/template/lx_fhd" download class="btn btn-secondary" style="font-size:11px;padding:5px 10px;text-decoration:none;color:#666">&#128196; 下载模板</a>
                    <span id="fhdStatus" style="font-size:12px;color:#999">未导入</span>
                </div>
            </div>
            <div style="margin-bottom:20px">
                <label style="display:block;font-size:13px;font-weight:600;color:#333;margin-bottom:6px">2. 备货单详情和装箱信息</label>
                <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap">
                    <label for="importBHD"><span class="btn btn-secondary" style="font-size:12px;padding:6px 14px;cursor:pointer">&#128229; 选择文件导入</span></label>
                    <input type="file" id="importBHD" accept=".xlsx,.xls" style="display:none" onchange="importLxData(this,'bhd')">
                    <a href="/template/lx_bhd" download class="btn btn-secondary" style="font-size:11px;padding:5px 10px;text-decoration:none;color:#666">&#128196; 下载模板</a>
                    <span id="bhdStatus" style="font-size:12px;color:#999">未导入</span>
                </div>
            </div>
            <div style="margin-bottom:20px">
                <label style="display:block;font-size:13px;font-weight:600;color:#333;margin-bottom:6px">3. SP长单详情</label>
                <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap">
                    <label for="importSPCD"><span class="btn btn-secondary" style="font-size:12px;padding:6px 14px;cursor:pointer">&#128229; 选择文件导入</span></label>
                    <input type="file" id="importSPCD" accept=".xlsx,.xls" style="display:none" onchange="importLxData(this,'spcd')">
                    <a href="/template/lx_spcd" download class="btn btn-secondary" style="font-size:11px;padding:5px 10px;text-decoration:none;color:#666">&#128196; 下载模板</a>
                    <span id="spcdStatus" style="font-size:12px;color:#999">未导入</span>
                </div>
            </div>
        </div>
        <div class="modal-footer" style="padding:12px 20px;border-top:1px solid #eee;text-align:right">
            <button class="btn btn-secondary" onclick="closeImportModal()">关闭</button>
        </div>
    </div>
</div>
<!-- 批量导入订单弹窗 -->
<div class="modal-overlay" id="batchImportModal">
    <div class="modal" style="max-width:500px">
        <div class="modal-header">
            <h3>&#128230; 批量导入订单</h3>
            <span class="modal-close" onclick="closeBatchImportModal()">&times;</span>
        </div>
        <div class="modal-body" style="padding:20px">
            <p style="font-size:12px;color:#666;margin-bottom:12px">Excel每行一条订单，<strong>领星单号</strong>为必填项，系统自动匹配钉盘和领星数据。</p>
            <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap">
                <label for="batchOrderFile"><span class="btn btn-secondary" style="font-size:12px;padding:6px 14px;cursor:pointer">&#128229; 选择文件</span></label>
                <input type="file" id="batchOrderFile" accept=".xlsx,.xls" style="display:none" onchange="doBatchImport(this)">
                <a href="/template/batch_order" download class="btn btn-secondary" style="font-size:11px;padding:5px 10px;text-decoration:none;color:#666">&#128196; 下载模板</a>
                <span id="batchFileStatus" style="font-size:12px;color:#999">未选择文件</span>
            </div>
        </div>
        <div class="modal-footer" style="padding:12px 20px;border-top:1px solid #eee;text-align:right">
            <button class="btn btn-secondary" onclick="closeBatchImportModal()">关闭</button>
        </div>
    </div>
</div>
<!-- 导入订单信息弹窗 -->
<div class="modal-overlay" id="orderImportModal">
    <div class="modal" style="max-width:480px">
        <div class="modal-header">
            <h3>&#128230; 导入订单信息</h3>
            <span class="modal-close" onclick="document.getElementById('orderImportModal').classList.remove('active')">&times;</span>
        </div>
        <div class="modal-body" style="padding:20px">
            <p style="font-size:12px;color:#666;margin-bottom:12px">导入订单信息（快递单、物流单号、签收状态等），已有数据优先保留，空字段自动匹配钉盘数据</p>
            <div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:15px">
                <label for="orderImportFile"><span class="btn btn-success" style="font-size:12px;padding:6px 14px;cursor:pointer">&#128229; 选择文件导入</span></label>
                <input type="file" id="orderImportFile" accept=".xlsx,.xls,.xlsm" style="display:none" onchange="doOrderImport(this)">
                <a href="/template/order_import" download class="btn btn-secondary" style="font-size:12px;padding:6px 14px;text-decoration:none;color:#666">&#128196; 下载模板</a>
                <span id="orderFileStatus" style="font-size:12px;color:#999">未选择文件</span>
            </div>
        </div>
        <div class="modal-footer" style="padding:12px 20px;border-top:1px solid #eee;text-align:right">
            <button class="btn btn-secondary" onclick="document.getElementById('orderImportModal').classList.remove('active')">关闭</button>
        </div>
    </div>
</div>
<!-- 导入物流单号弹窗 -->
<div class="modal-overlay" id="carrierImportModal">
    <div class="modal" style="max-width:480px">
        <div class="modal-header">
            <h3 id="carrierImportTitle">&#128230; 导入物流单号数据</h3>
            <span class="modal-close" onclick="document.getElementById('carrierImportModal').classList.remove('active')">&times;</span>
        </div>
        <div class="modal-body" style="padding:20px">
            <div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:15px">
                <label for="carrierImportFile"><span class="btn btn-success" style="font-size:12px;padding:6px 14px;cursor:pointer">&#128229; 选择文件导入</span></label>
                <input type="file" id="carrierImportFile" accept=".xlsx,.xls" style="display:none" onchange="doCarrierImport(this)">
                <span id="carrierFileStatus" style="font-size:12px;color:#999">未选择文件</span>
            </div>
            <div style="border-top:1px solid #eee;padding-top:15px">
                <p style="font-size:12px;color:#666;margin-bottom:8px">或下载导入模板，填写后导入：</p>
                <div style="display:flex;gap:10px;flex-wrap:wrap">
                    <a href="/template/carrier_zd" download class="btn btn-secondary" style="font-size:11px;padding:5px 10px;text-decoration:none;color:#666">&#128196; 仲达模板</a>
                    <a href="/template/carrier_jfq" download class="btn btn-secondary" style="font-size:11px;padding:5px 10px;text-decoration:none;color:#666">&#128196; 金飞旗模板</a>
                    <a href="/template/carrier_nc" download class="btn btn-secondary" style="font-size:11px;padding:5px 10px;text-decoration:none;color:#666">&#128196; 奈川模板</a>
                </div>
            </div>
        </div>
        <div class="modal-footer" style="padding:12px 20px;border-top:1px solid #eee;text-align:right">
            <button class="btn btn-secondary" onclick="document.getElementById('carrierImportModal').classList.remove('active')">关闭</button>
        </div>
    </div>
</div>
<!-- 编辑订单弹窗 -->
<div class="modal-overlay" id="editModal">
    <div class="modal" style="max-width:700px;max-height:85vh;overflow-y:auto">
        <div class="modal-header">
            <h3>&#9998; 编辑订单信息</h3>
            <span class="modal-close" onclick="closeEditModal()">&times;</span>
        </div>
        <div class="modal-body" style="padding:15px">
            <div id="editFormFields" style="display:grid;grid-template-columns:1fr 1fr;gap:8px"></div>
        </div>
        <div class="modal-footer" style="padding:12px 20px;border-top:1px solid #eee;text-align:right">
            <button class="btn btn-primary" onclick="saveEditRow()">&#128190; 保存</button>
            <button class="btn btn-secondary" onclick="closeEditModal()">取消</button>
        </div>
    </div>
</div>
<div class="modal-overlay" id="detailModal">
    <div class="modal">
        <div class="modal-header">
            <h2 id="modalTitle">订单详情</h2>
            <button class="modal-close" onclick="closeModal()">&times;</button>
        </div>
        <div class="modal-body" id="modalBody"></div>
    </div>
</div>
<script>
const PAGE_SIZE = 50;
let allData = [];
let filteredData = [];
let currentPage = 1;
let pivotData = {zd:[], jfq:[], nc:[]};

const COLUMNS = [
    {key:'月份',w:'70px'},
    {key:'分类',w:'60px'},
    {key:'快递单',w:'120px',render:v=>`<b style="color:#1a73e8">${esc(v)}</b>`},
    {key:'出库日期',w:'90px'},
    {key:'创建时间',w:'90px'},
    {key:'建单人',w:'60px'},
    {key:'领星单号',w:'120px'},
    {key:'FBA号',w:'130px'},
    {key:'国家',w:'50px'},
    {key:'地区分类',w:'70px'},
    {key:'箱数',w:'45px'},
    {key:'数量',w:'50px'},
    {key:'收件仓库',w:'120px'},
    {key:'运输方式',w:'120px'},
    {key:'运输方式分类',w:'90px'},
    {key:'物流商',w:'50px'},
    {key:'签收状态',w:'70px',render:v=>statusTag(v)},
    {key:'已运输天数参考列',w:'60px'},
    {key:'FBA签收时间',w:'90px',render:(v,row)=>{if(!v||v==='nan')return'-';const s=row['签收状态']||'';if(s.includes('签收')||s.includes('已交仓')||s.includes('妥投'))return`<span style="color:#2e7d32">${esc(v)}</span>`;return`<span style="color:#999">${esc(v)}</span>`;}},
    {key:'签收日期辅助列',w:'90px',render:(v,row)=>{if(!v||v==='nan')return'-';const s=row['签收状态']||'';if(s.includes('签收')||s.includes('已交仓')||s.includes('妥投'))return`<span style="color:#2e7d32">${esc(v)}</span>`;return`<span style="color:#999">${esc(v)}</span>`;}},
    {key:'备注',w:'120px',render:v=>`<span class="note-cell" title="${esc(v)}">${esc(v)}</span>`},
    {key:'最新货物状态',w:'140px'},
    {key:'物流单号',w:'200px',render:(v,row)=>renderTrackingTags(row)},
    {key:'预估时效(天)',w:'60px'},
    {key:'预估到达日期',w:'90px'},
    {key:'签收时效(天)',w:'60px'},
    {key:'是否按预估时效到达',w:'70px'},
    {key:'总毛重',w:'70px'},
    {key:'仓库称重',w:'70px'},
    {key:'收费重量',w:'70px'},
    {key:'承运单价/kg',w:'70px'},
    {key:'预计单价/kg',w:'70px'},
    {key:'附加费',w:'60px'},
    {key:'预估运费/RMB',w:'80px'},
    {key:'实际运费/RMB 25',w:'80px'},
];

function statusTag(s){
    if(!s||s==='nan'||s==='NaN') return '<span class="s-tag unknown">-</span>';
    if(s.includes('签收')||s.includes('已交仓')||s.includes('妥投')) return `<span class="s-tag delivered">${esc(s)}</span>`;
    if(s.includes('运输')||s.includes('派送')||s.includes('清关')||s.includes('提柜')) return `<span class="s-tag transit">${esc(s)}</span>`;
    if(s.includes('待')||s.includes('已发货')) return `<span class="s-tag pending">${esc(s)}</span>`;
    if(s.includes('异常')||s.includes('延误')) return `<span class="s-tag exception">${esc(s)}</span>`;
    return `<span class="s-tag unknown">${esc(s)}</span>`;
}

function carrierClass(c){
    if(!c) return 'default';
    const u=c.toUpperCase();
    if(u.includes('UPS')) return 'ups';
    if(u.includes('FEDEX')) return 'fedex';
    if(u.includes('DHL')) return 'dhl';
    if(u.includes('DPD')) return 'dpd';
    return 'default';
}

function renderTrackingTags(row){
    const tl = row._tracking_list || [];
    if(!tl.length) return '<span style="color:#ccc">-</span>';
    return '<div class="tracking-tags">' + tl.map(t =>
        `<a class="t-tag ${carrierClass(t.carrier)}" onclick="showTracking('${esc(t.no)}','${esc(t.carrier)}','${esc(t.track17)}','${esc(t.url||'')}')" title="点击查看轨迹">
            <span class="carrier-name">${esc(t.carrier)}</span>${esc(t.no.substring(0,Math.min(16,t.no.length)))}...
        </a>`
    ).join('') + '</div>';
}

function esc(s){
    if(s===null||s===undefined) return '';
    return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;').replace(/nan/gi,'-');
}

function renderTable(){
    const start = (currentPage-1)*PAGE_SIZE;
    const pageData = filteredData.slice(start, start+PAGE_SIZE);
    let headHtml = '<th style="width:40px;position:sticky;left:0;z-index:11;background:#f8f9fa">#</th>';
    COLUMNS.forEach(c => { headHtml += `<th style="width:${c.w||'auto'}">${c.key}</th>`; });
    headHtml += '<th style="width:60px">操作</th>';
    document.getElementById('tableHead').innerHTML = headHtml;
    let bodyHtml = '';
    pageData.forEach((row, i) => {
        const status = row['签收状态'] || '';
        let rowClass = '';
        if(status.includes('签收')||status.includes('已交仓')) rowClass = 'row-delivered';
        else if(status.includes('运输')||status.includes('派送')) rowClass = 'row-transit';
        bodyHtml += `<tr class="${rowClass}" style="cursor:pointer" onclick="showDetail(${start+i})">`;
        bodyHtml += `<td style="position:sticky;left:0;background:inherit;z-index:5;font-size:11px;color:#999">${start+i+1}</td>`;
        COLUMNS.forEach(c => {
            const val = row[c.key] || '';
            bodyHtml += `<td>${c.render ? c.render(val, row) : esc(val)}</td>`;
        });
        // 编辑和删除按钮放到最后
        bodyHtml += `<td style="white-space:nowrap">`;
        bodyHtml += `<span style="cursor:pointer;color:#1565c0;font-size:11px" onclick="event.stopPropagation();editRow(${start+i})" title="编辑">✏️</span>`;
        bodyHtml += `<span style="cursor:pointer;color:#c62828;font-size:11px;margin-left:4px" onclick="event.stopPropagation();deleteRow(${start+i})" title="删除">🗑️</span>`;
        bodyHtml += `</td>`;
        bodyHtml += '</tr>';
    });
    document.getElementById('tableBody').innerHTML = bodyHtml || '<tr><td colspan="'+(COLUMNS.length+1)+'" style="text-align:center;padding:40px;color:#999">暂无数据</td></tr>';
    const totalPages = Math.ceil(filteredData.length / PAGE_SIZE);
    let pagHtml = `<span class="page-info">共 ${filteredData.length} 条 | 第 ${currentPage}/${totalPages||1} 页</span>`;
    pagHtml += `<button ${currentPage<=1?'disabled':''} onclick="goPage(1)">首页</button>`;
    pagHtml += `<button ${currentPage<=1?'disabled':''} onclick="goPage(${currentPage-1})">上一页</button>`;
    pagHtml += `<button ${currentPage>=totalPages?'disabled':''} onclick="goPage(${currentPage+1})">下一页</button>`;
    pagHtml += `<button ${currentPage>=totalPages?'disabled':''} onclick="goPage(${totalPages})">末页</button>`;
    document.getElementById('pagination').innerHTML = pagHtml;
}

function renderSummary(){
    const total = filteredData.length;
    let delivered=0, transit=0, pending=0, other=0;
    filteredData.forEach(r => {
        const s = r['签收状态']||'';
        if(s.includes('签收')||s.includes('已交仓')) delivered++;
        else if(s.includes('运输')||s.includes('派送')||s.includes('清关')) transit++;
        else if(s.includes('待')||s.includes('已发货')) pending++;
        else other++;
    });
    document.getElementById('summary').innerHTML = `
        <span class="badge total">共 ${total} 条</span>
        <span class="badge delivered">已签收 ${delivered}</span>
        <span class="badge transit">运输中 ${transit}</span>
        <span class="badge pending">待处理 ${pending}</span>
        <span class="badge other">其他 ${other}</span>`;
    document.getElementById('resultCount').textContent = `显示 ${total} 条`;
}

function applyFilters(){
    const q = document.getElementById('searchInput').value.trim().toUpperCase();
    const creator = document.getElementById('creatorFilter').value;
    const df = document.getElementById('dateFrom').value;
    const dt = document.getElementById('dateTo').value;
    const sf = document.getElementById('statusFilter').value;
    const cf = document.getElementById('carrierFilter').value;
    const sdf = document.getElementById('signDateFilter').value.trim();
    filteredData = allData.filter(r => {
        if(q){
            const searchFields = [r['快递单'],r['领星单号'],r['FBA号'],r['物流单号'],r['收件仓库'],r['建单人'],r['备注']];
            if(!searchFields.some(f => f && f.toUpperCase().includes(q))) return false;
        }
        if(creator && r['建单人'] !== creator) return false;
        if(df && r['出库日期'] && r['出库日期'] < df) return false;
        if(dt && r['出库日期'] && r['出库日期'] > dt) return false;
        if(sf && !(r['签收状态']||'').includes(sf)) return false;
        if(cf && r['物流商'] !== cf) return false;
        // 签收日期辅助列内容搜索
        if(sdf){
            const signVal = (r['签收日期辅助列'] || '').toString();
            if(!signVal.toUpperCase().includes(sdf.toUpperCase())) return false;
        }
        return true;
    });
    currentPage = 1;
    renderSummary();
    renderTable();
}

function resetFilters(){
    document.getElementById('searchInput').value = '';
    document.getElementById('creatorFilter').value = '';
    document.getElementById('dateFrom').value = '';
    document.getElementById('dateTo').value = '';
    document.getElementById('statusFilter').value = '';
    document.getElementById('carrierFilter').value = '';
    document.getElementById('signDateFilter').value = '';
    filteredData = [...allData];
    currentPage = 1;
    renderSummary();
    renderTable();
}

function goPage(p){
    const totalPages = Math.ceil(filteredData.length / PAGE_SIZE);
    currentPage = Math.max(1, Math.min(p, totalPages));
    renderTable();
    document.querySelector('.table-scroll').scrollTop = 0;
}

function showDetail(idx){
    const row = filteredData[idx];
    if(!row) return;
    document.getElementById('modalTitle').textContent = `订单详情 - ${row['快递单'] || row['领星单号']}`;
    const detailFields = [
        ['快递单','发货单号'],['领星单号','领星单号'],['FBA号','FBA号'],
        ['月份','月份'],['分类','分类'],['状态','状态'],
        ['国家','国家'],['地区分类','地区分类'],
        ['运输方式','运输方式'],['运输方式分类','运输方式分类'],
        ['物流商','物流商'],['箱数','箱数'],['数量','数量'],
        ['收件仓库','收件仓库'],['建单人','建单人'],
        ['出库日期','出库日期'],['创建时间','创建时间'],
        ['签收状态','签收状态'],['FBA签收时间','FBA签收时间'],
        ['预估时效(天)','预估时效(天)'],['预估到达日期','预估到达日期'],
        ['签收时效(天)','签收时效(天)'],['是否按预估时效到达','是否按预估时效到达'],
    ];
    let html = '<div class="detail-grid">';
    detailFields.forEach(([key,label]) => {
        const val = row[key];
        if(val && val !== 'nan' && val !== 'NaN')
            html += `<div class="detail-item"><div class="dl">${esc(label)}</div><div class="dv">${esc(val)}</div></div>`;
    });
    html += '</div>';
    if(row['备注'] && row['备注'] !== 'nan')
        html += `<div class="note-full"><b>&#128221; 备注:</b> ${esc(row['备注'])}</div>`;
    if(row['最新货物状态'] && row['最新货物状态'] !== 'nan')
        html += `<div class="note-full" style="background:#e3f2fd;border-left-color:#1a73e8"><b>&#128205; 最新状态:</b> ${esc(row['最新货物状态'])}</div>`;
    const tl = row._tracking_list || [];
    if(tl.length > 0){
        html += '<div class="tracking-embed-section"><h3>&#128230; 尾程快递追踪</h3>';
        html += '<div class="track-tabs">';
        tl.forEach((t, i) => {
            html += `<div class="track-tab ${i===0?'active':''}" onclick="switchTrackTab(this,${idx},${i})">${esc(t.carrier)}: ${esc(t.no.length>18?t.no.substring(0,18)+'...':t.no)}</div>`;
        });
        html += '</div><div id="trackFrameArea">';
        html += `<div class="track-frame-wrap"><iframe id="trackIframe" src="${esc(tl[0].track17)}" sandbox="allow-same-origin allow-scripts allow-popups allow-forms" loading="lazy"></iframe></div>`;
        html += `<div class="track-actions">`;
        html += `<a href="${esc(tl[0].track17)}" target="_blank" class="btn-17t">&#128279; 在17track新窗口打开</a>`;
        if(tl[0].url) html += `<a href="${esc(tl[0].url)}" target="_blank" class="btn-carrier">&#127760; ${esc(tl[0].carrier)}官网查询</a>`;
        html += '</div></div></div>';
    }
    const carrier = row['物流商'];
    const carrierSites = {
        'ZD':{name:'ZD物流'},
        'JFQ':{name:'金飞旗物流'},
        'NC':{name:'南创物流',url:'https://www.nclogistics.com/'},
        'MT':{name:'美通物流',url:'#'},
        'HX':{name:'华星物流',url:'#'},
        'HJ':{name:'汇捷物流',url:'#'},
        'ZWY':{name:'中伟业物流',url:'#'},
        'NP':{name:'NP物流',url:'#'},
        'SM':{name:'橙联物流',url:'https://www.orangeconnex.com/'},
    };
    const cs = carrierSites[carrier];
    // ZD和JFQ不显示官网链接，其他物流商显示
    if(cs && cs.url && carrier !== 'ZD' && carrier !== 'JFQ'){
        html += '<div class="head-leg-section"><h3>&#127760; 头程物流商</h3>';
        html += `<a href="${cs.url}" target="_blank" class="carrier-btn">&#128279; ${esc(cs.name)}</a></div>`;
    }
    // 仲达路由（ZD物流商时显示）- 浏览器直接请求仲达API
    if(carrier === 'ZD'){
        const wbNo = row['快递单'] || row['物流单号'] || '';
        html += '<div class="head-leg-section"><h3>&#128230; 头程轨迹信息（仲达）</h3>';
        html += '<p style="font-size:12px;color:#888;margin-bottom:8px">快递单号：' + esc(wbNo) + '</p>';
        html += '<div id="zdRoutesResult" style="margin-top:8px"><span style="color:#1565c0">正在查询仲达系统...</span></div>';
        html += '</div>';
    }
    // 金飞旗轨迹（JFQ物流商时显示）- 提示暂不支持自动查询
    if(carrier === 'JFQ'){
        const wbNo = row['快递单'] || row['物流单号'] || '';
        html += '<div class="head-leg-section"><h3>&#128230; 头程轨迹信息（金飞旗）</h3>';
        html += '<p style="font-size:12px;color:#888;margin-bottom:8px">快递单号：' + esc(wbNo) + '</p>';
        html += '<p style="font-size:12px;color:#c62828">金飞旗系统暂不支持自动查询，请手动登录金飞旗系统查看轨迹信息</p>';
        html += '</div>';
    }
    document.getElementById('modalBody').innerHTML = html;
    document.getElementById('detailModal').classList.add('active');
    // ZD自动加载仲达路由（通过后端API）
    if(carrier === 'ZD'){
        const wbNo2 = row['快递单'] || row['物流单号'] || '';
        if(wbNo2) loadZdRoutesBackend(wbNo2);
    }
}

function switchTrackTab(el, rowIdx, trackIdx){
    document.querySelectorAll('.track-tab').forEach(t => t.classList.remove('active'));
    el.classList.add('active');
    const t = filteredData[rowIdx]._tracking_list[trackIdx];
    if(t){
        document.getElementById('trackIframe').src = t.track17;
        const actions = document.querySelector('.track-actions');
        if(actions){
            let aHtml = `<a href="${esc(t.track17)}" target="_blank" class="btn-17t">&#128279; 在17track新窗口打开</a>`;
            if(t.url) aHtml += `<a href="${esc(t.url)}" target="_blank" class="btn-carrier">&#127760; ${esc(t.carrier)}官网查询</a>`;
            actions.innerHTML = aHtml;
        }
    }
}

function showTracking(no, carrier, track17, carrierUrl){
    const idx = filteredData.findIndex(r => (r._tracking_list||[]).some(t => t.no === no));
    if(idx >= 0){
        showDetail(idx);
        const ti = filteredData[idx]._tracking_list.findIndex(t => t.no === no);
        if(ti > 0){
            const tabs = document.querySelectorAll('.track-tab');
            if(tabs[ti]) switchTrackTab(tabs[ti], idx, ti);
        }
    }
}

function closeModal(){
    document.getElementById('detailModal').classList.remove('active');
    document.getElementById('trackIframe').src = 'about:blank';
}

// 仲达路由查询 - 通过后端API获取（后端使用Playwright自动化登录仲达系统）
function loadZdRoutesBackend(trackingNo){
    const el = document.getElementById('zdRoutesResult');
    if(!el) return;
    el.innerHTML = '<span style="color:#1565c0">正在查询仲达系统（首次查询需要登录，请耐心等待）...</span>';

    fetch('/api/zd/routes/' + encodeURIComponent(trackingNo))
    .then(r => r.json())
    .then(data => {
        if(data.success && data.routes && data.routes.length > 0){
            const routes = data.routes;
            const lastRoute = routes[0]; // 第一条是最新的
            let html = '<div style="background:#f0f7ff;border:1px solid #bbdefb;border-radius:8px;padding:12px">';
            html += '<div style="font-size:13px;font-weight:600;color:#1a73e8;margin-bottom:8px">&#128205; 完整路由 (' + routes.length + '条)</div>';
            routes.forEach(r => {
                const time = r.routeTime || '';
                const info = r.routeInfo || '';
                html += '<div style="display:flex;gap:8px;padding:5px 0;border-bottom:1px solid #e3f2fd;font-size:12px">';
                html += '<span style="color:#666;white-space:nowrap;min-width:130px">' + esc(time) + '</span>';
                html += '<span style="color:#333">' + esc(info) + '</span>';
                html += '</div>';
            });
            html += '</div>';
            el.innerHTML = html;
            // 更新最新货物状态
            const lastInfo = routes[0].routeInfo || '';
            if(lastInfo){
                updateRouteStatus(trackingNo, lastInfo);
            }
        } else {
            const msg = data.error || '未查询到仲达路由信息';
            el.innerHTML = '<div style="color:#c62828;font-size:12px">' + esc(msg) + '</div>';
        }
    })
    .catch(err => {
        el.innerHTML = '<div style="color:#c62828;font-size:12px">查询仲达系统失败: ' + esc(err.message) + '</div>';
    });
}

// 更新表格中的最新货物状态
function updateRouteStatus(waybillNo, routeText){
    // 更新filteredData
    filteredData.forEach(r => {
        if(r['快递单'] === waybillNo || (r['物流单号'] && r['物流单号'].includes(waybillNo))){
            r['最新货物状态'] = routeText;
        }
    });
    // 更新allData
    allData.forEach(r => {
        if(r['快递单'] === waybillNo || (r['物流单号'] && r['物流单号'].includes(waybillNo))){
            r['最新货物状态'] = routeText;
        }
    });
    // 刷新表格当前页
    renderTable();
}

document.getElementById('detailModal').addEventListener('click', function(e){ if(e.target === this) closeModal(); });
document.addEventListener('keydown', function(e){ if(e.key === 'Escape') closeModal(); });
document.getElementById('searchInput').addEventListener('keydown', function(e){ if(e.key === 'Enter') applyFilters(); });

function importFile(input, type){
    const file = input.files[0];
    if(!file) return;
    const msgEl = document.getElementById('importMsg');
    const tabMsgEl = type === 'tracking' ? document.getElementById('trackingImportMsg') : document.getElementById('outboundImportMsg');
    if(file.size > 10 * 1024 * 1024){
        msgEl.textContent = tabMsgEl.textContent = '文件过大，请控制在10MB以内';
        msgEl.style.color = tabMsgEl.style.color = '#c62828';
        return;
    }
    msgEl.innerHTML = tabMsgEl.innerHTML = '<span style="color:#1565c0">正在上传导入...</span>';
    const formData = new FormData();
    formData.append('file', file);
    formData.append('type', type);
    fetch('/api/import', {method:'POST', body:formData})
        .then(r=>r.json())
        .then(data=>{
            if(data.success){
                msgEl.textContent = tabMsgEl.textContent = data.message;
                msgEl.style.color = tabMsgEl.style.color = '#2e7d32';
                if(data.type === 'tracking'){
                    importedTrackingData = data.records || [];
                    switchTab('tracking');
                    renderImportedTable('tracking');
                }
                if(data.type === 'outbound'){
                    importedOutboundData = data.records || [];
                    switchTab('outbound');
                    renderImportedTable('outbound');
                }
                setTimeout(()=>{ msgEl.textContent=''; tabMsgEl.textContent=''; }, 8000);
            } else {
                msgEl.textContent = tabMsgEl.textContent = '导入失败: ' + data.error;
                msgEl.style.color = tabMsgEl.style.color = '#c62828';
            }
        })
        .catch(err=>{
            msgEl.textContent = tabMsgEl.textContent = '导入出错: ' + err.message;
            msgEl.style.color = tabMsgEl.style.color = '#c62828';
        });
    input.value = '';
}

// 导入数据存储
let importedTrackingData = [];
let importedOutboundData = [];
let importedDingpanData = [];
let dingpanLastUpdate = '';

// ========== 导入钉盘数据弹窗 ==========
function showDingpanImportModal(){
    document.getElementById('dingpanImportModal').classList.add('active');
    document.getElementById('dingpanFileStatus').textContent = '未选择文件';
}
function closeDingpanImportModal(){
    document.getElementById('dingpanImportModal').classList.remove('active');
}

// 导入钉盘Excel文件
function importDingpanFile(input){
    const file = input.files[0];
    if(!file) return;
    const msgEl = document.getElementById('dingpanImportMsg');
    if(file.size > 20 * 1024 * 1024){
        msgEl.textContent = '文件过大，请控制在20MB以内';
        msgEl.style.color = '#c62828';
        return;
    }
    msgEl.innerHTML = '<span style="color:#1565c0">正在导入钉盘数据...</span>';
    const formData = new FormData();
    formData.append('file', file);
    fetch('/api/dingpan/import', {method:'POST', body:formData})
        .then(r=>r.json())
        .then(data=>{
            if(data.success){
                importedDingpanData = data.records || [];
                dingpanLastUpdate = data.update_time || '';
                const count = importedDingpanData.length;
                msgEl.textContent = '导入成功！共 ' + count + ' 条数据';
                msgEl.style.color = '#2e7d32';
                document.getElementById('dingpanInfo').textContent = '最近更新: ' + dingpanLastUpdate;
                renderDingpanTable();
                setTimeout(()=>{ msgEl.textContent=''; }, 8000);
            } else {
                msgEl.textContent = '导入失败: ' + data.error;
                msgEl.style.color = '#c62828';
            }
        })
        .catch(err=>{
            msgEl.textContent = '导入出错: ' + err.message;
            msgEl.style.color = '#c62828';
        });
    input.value = '';
}

// 渲染钉盘数据表格
let filteredDingpanData = [];
function formatExcelDate(val){
    // Excel日期序列号转日期字符串
    if(!val) return '';
    const num = parseFloat(val);
    if(!isNaN(num) && num > 10000 && num < 100000){
        // Excel序列号转日期 (从1900-01-01起算的天数)
        const date = new Date((num - 25569) * 86400 * 1000);
        if(!isNaN(date.getTime())){
            return date.toISOString().slice(0, 10);
        }
    }
    // 已经是日期格式
    if(typeof val === 'string' && val.includes('-')){
        return val.slice(0, 10);
    }
    return String(val);
}
function renderDingpanTable(){
    const data = filteredDingpanData.length > 0 ? filteredDingpanData : importedDingpanData;
    if(!data || data.length === 0){
        document.getElementById('dingpanTableHead').innerHTML = '<th>#</th>';
        document.getElementById('dingpanTableBody').innerHTML = '<tr><td colspan="20" style="text-align:center;padding:40px;color:#999">暂无数据</td></tr>';
        document.getElementById('dingpanInfo').textContent = '';
        return;
    }
    // 固定列顺序（与Excel原始顺序一致，共23列）
    const fixedCols = ['日期','领星单号','运单号','运单号.1','国家','渠道','仓库代码','物流商','是否已打印','是否已发货','出库日期','总箱数','是否带电','是否报关','备注1','备注2','重量KG','是否单独报价','是否申请索赔','索赔结果','装箱','装箱3','装箱4'];
    // 如果数据有额外列，追加到后面
    const dataCols = Object.keys(data[0]);
    const extraCols = dataCols.filter(c => !fixedCols.includes(c));
    const cols = [...fixedCols, ...extraCols];
    let headHtml = '<th style="width:40px;position:sticky;left:0;z-index:11;background:#f8f9fa">#</th>';
    cols.forEach(c => { headHtml += '<th>' + esc(c) + '</th>'; });
    document.getElementById('dingpanTableHead').innerHTML = headHtml;
    // 表体
    let bodyHtml = '';
    data.forEach((row, i) => {
        bodyHtml += '<tr>';
        bodyHtml += '<td style="position:sticky;left:0;background:#fff;z-index:5;font-size:12px;color:#999">' + (i+1) + '</td>';
        cols.forEach(c => {
            let val = row[c] !== undefined && row[c] !== null ? String(row[c]) : '';
            // 日期列格式化
            if(c === '出库日期' || c === '日期'){
                val = formatExcelDate(val);
            }
            // 高亮报关列
            if(val && (val.includes('报关') || val.includes('合并报关'))){
                bodyHtml += '<td style="background:#e8f5e9;font-weight:500">' + esc(val) + '</td>';
            } else if(val && (val.includes('加急') || val.includes('紧急'))){
                bodyHtml += '<td style="color:#c62828;font-weight:500">' + esc(val) + '</td>';
            } else {
                bodyHtml += '<td>' + esc(val) + '</td>';
            }
        });
        bodyHtml += '</tr>';
    });
    document.getElementById('dingpanTableBody').innerHTML = bodyHtml;
    document.getElementById('dingpanInfo').textContent = '共 ' + data.length + ' 条';
}
function filterDingpanData(){
    const kw = document.getElementById('dingpanSearchInput').value.trim().toUpperCase();
    if(!kw){
        filteredDingpanData = [...importedDingpanData];
    } else {
        filteredDingpanData = importedDingpanData.filter(r => {
            return (r['领星单号']||'').toUpperCase().includes(kw) || (r['运单号']||'').toUpperCase().includes(kw);
        });
    }
    renderDingpanTable();
}

// ========== 导出订单信息 ==========
function exportOrders(){
    const cols = ['月份','分类','状态','判断','快递单','出库日期','创建时间','建单人','领星单号','FBA号','国家','地区分类','箱数','数量','收件仓库','运输方式','运输方式分类','物流商','签收状态','已运输天数参考列','FBA签收时间','签收日期辅助列','备注','最新货物状态','物流单号','预估时效(天)','预估到达日期','签收时效(天)','是否按预估时效到达','总毛重','仓库称重','收费重量','承运单价/kg','预计单价/kg','附加费','预估运费/RMB','实际运费/RMB 25'];
    let csv = '\uFEFF' + cols.join(',') + '\n';
    filteredData.forEach(row => {
        csv += cols.map(c => {
            let v = String(row[c] || '');
            if(v.includes(',') || v.includes('"') || v.includes('\n')) v = '"' + v.replace(/"/g,'""') + '"';
            return v;
        }).join(',') + '\n';
    });
    const blob = new Blob([csv], {type:'text/csv;charset=utf-8'});
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = '订单信息_' + new Date().toISOString().slice(0,10) + '.csv';
    a.click();
    URL.revokeObjectURL(url);
}

// ========== 新增订单弹窗 ==========
function showAddOrderModal(){
    document.getElementById('addOrderModal').classList.add('active');
    document.getElementById('newLxNo').value = '';
    document.getElementById('newRowPreview').innerHTML = '';
    document.getElementById('newRowMsg').textContent = '';
    document.getElementById('lxBatchFileStatus').textContent = '未选择文件';
    setTimeout(()=>document.getElementById('newLxNo').focus(), 100);
}
function closeAddOrderModal(){
    document.getElementById('addOrderModal').classList.remove('active');
}

// ========== 批量导入领星单号 ==========
function doLxBatchImport(input){
    const file = input.files[0];
    if(!file) return;
    const statusEl = document.getElementById('lxBatchFileStatus');
    statusEl.textContent = '导入中...';
    statusEl.style.color = '#1565c0';
    const formData = new FormData();
    formData.append('file', file);
    fetch('/api/lxno/batch_import', {method:'POST', body:formData})
        .then(r=>r.json())
        .then(data=>{
            if(data.success){
                statusEl.textContent = '✅ ' + data.message;
                statusEl.style.color = '#2e7d32';
                document.getElementById('importMsg').textContent = '✅ ' + data.message;
                fetch('/api/data').then(r=>r.json()).then(d=>{
                    allData = d.orders;
                    filteredData = [...allData];
                    currentPage = 1;
                    renderTable();
                    updateSummary();
                });
            } else {
                statusEl.textContent = '❌ ' + data.error;
                statusEl.style.color = '#c62828';
            }
        })
        .catch(err=>{ statusEl.textContent = '❌ 导入出错'; statusEl.style.color = '#c62828'; });
    input.value = '';
}

// ========== 导入领星数据弹窗 ==========
const lxImportTypes = {
    fhd: {name: '发货单详情和装箱信息', statusId: 'fhdStatus'},
    bhd: {name: '备货单详情和装箱信息', statusId: 'bhdStatus'},
    spcd: {name: 'SP长单详情', statusId: 'spcdStatus'}
};

function showImportModal(){
    document.getElementById('importModal').classList.add('active');
}

function closeImportModal(){
    document.getElementById('importModal').classList.remove('active');
}

function importLxData(input, type){
    const file = input.files[0];
    if(!file) return;
    const info = lxImportTypes[type];
    const statusEl = document.getElementById(info.statusId);
    statusEl.textContent = '导入中...';
    statusEl.style.color = '#1565c0';
    const formData = new FormData();
    formData.append('file', file);
    formData.append('type', type);
    fetch('/api/lxdata/import', {method:'POST', body:formData})
        .then(r=>r.json())
        .then(data=>{
            if(data.success){
                statusEl.textContent = '✅ ' + data.message;
                statusEl.style.color = '#2e7d32';
                // 导入成功后自动刷新订单数据（触发领星VLOOKUP匹配）
                refreshAfterImport();
            } else {
                statusEl.textContent = '❌ ' + data.error;
                statusEl.style.color = '#c62828';
            }
        })
        .catch(err=>{
            statusEl.textContent = '❌ 导入出错';
            statusEl.style.color = '#c62828';
        });
    input.value = '';
}

function refreshAfterImport(){
    // 重新加载订单数据，触发后端VLOOKUP匹配
    fetch('/api/data')
        .then(r=>r.json())
        .then(data=>{
            if(data.orders){
                allData = data.orders;
                filteredData = [...allData];
                renderTable();
                updateSummary();
            }
        });
}

// ========== 新增订单功能 ==========
let newRowData = null;

// ========== 批量导入订单 ==========
function showBatchImportModal(){
    document.getElementById('batchImportModal').classList.add('active');
    document.getElementById('batchFileStatus').textContent = '未选择文件';
}
function closeBatchImportModal(){
    document.getElementById('batchImportModal').classList.remove('active');
}
function doBatchImport(input){
    const file = input.files[0];
    if(!file) return;
    const statusEl = document.getElementById('batchFileStatus');
    statusEl.textContent = '导入中...';
    statusEl.style.color = '#1565c0';
    const formData = new FormData();
    formData.append('file', file);
    fetch('/api/orders/batch_import', {method:'POST', body:formData})
        .then(r=>r.json())
        .then(data=>{
            if(data.success){
                statusEl.textContent = '✅ ' + data.message;
                statusEl.style.color = '#2e7d32';
                document.getElementById('batchImportMsg').textContent = '✅ ' + data.message;
                // 刷新数据
                fetch('/api/data').then(r=>r.json()).then(d=>{
                    allData = d.orders;
                    filteredData = [...allData];
                    currentPage = 1;
                    renderTable();
                    updateSummary();
                });
            } else {
                statusEl.textContent = '❌ ' + data.error;
                statusEl.style.color = '#c62828';
            }
        })
        .catch(err=>{ statusEl.textContent = '❌ 导入出错'; statusEl.style.color = '#c62828'; });
    input.value = '';
}

function showAddRow(){
    showAddOrderModal();
}

function cancelNewRow(){
    document.getElementById('newLxNo').value = '';
    document.getElementById('newRowPreview').innerHTML = '';
    document.getElementById('newRowMsg').textContent = '';
    newRowData = null;
}

function lookupNewRow(){
    const lxNo = document.getElementById('newLxNo').value.trim();
    if(!lxNo){
        document.getElementById('newRowMsg').textContent = '请输入领星单号';
        document.getElementById('newRowMsg').style.color = '#c62828';
        return;
    }
    document.getElementById('newRowMsg').textContent = '查询中...';
    document.getElementById('newRowMsg').style.color = '#1565c0';
    document.getElementById('newRowPreview').innerHTML = '';
    // 同时查询钉盘数据和领星数据
    Promise.all([
        fetch('/api/dingpan/lookup/' + encodeURIComponent(lxNo)).then(r=>r.json()),
        fetch('/api/lxdata/lookup/' + encodeURIComponent(lxNo)).then(r=>r.json())
    ]).then(([dpResult, lxResult]) => {
        const d = dpResult.success ? dpResult.data : {};
        const lx = lxResult.success ? lxResult.data : {};
        newRowData = {...d, ...lx};
        // 计算出库日期
        let dpDate = d.出库日期 || '';
        if(dpDate && String(dpDate).length > 7){
            if(/^\d+$/.test(String(dpDate))){
                const dt2 = new Date(1899, 11, 30);
                dt2.setDate(dt2.getDate() + parseInt(dpDate));
                dpDate = dt2.getFullYear() + '-' + String(dt2.getMonth()+1).padStart(2,'0') + '-' + String(dt2.getDate()).padStart(2,'0');
            } else {
                dpDate = String(dpDate).substring(0, 10);
            }
        }
        const month = dpDate ? dpDate.substring(0, 7) : '';
        const lxNo2 = d.领星单号 || lxNo;
        let category = lx.category || '发货单';
        if(lxNo2.substring(0, 2) === 'OW') category = '备货单';
        else if(lxNo2.length === 17) category = '长单';

        newRowData._month = month;
        newRowData._category = category;
        newRowData._outDate = dpDate;

        // 运输方式分类
        const ysmc = d.渠道 || '';
        let ysmcCat = '快递';
        if(ysmc.includes('海')) ysmcCat = '海运';
        else if(ysmc.includes('空')) ysmcCat = '空运';
        else if(ysmc.includes('铁')) ysmcCat = '铁路';
        else if(ysmc.includes('卡航')) ysmcCat = '卡航';
        newRowData._ysmcCat = ysmcCat;

        // 预估时效
        let estDays = 0;
        if(ysmc.includes('DHL') || ysmc.includes('UPS红单')) estDays = 7;
        else if(ysmcCat === '空运') estDays = 15;
        else if(ysmcCat === '海运') estDays = 35;
        else if(ysmcCat === '铁路') estDays = 25;
        else if(ysmcCat === '卡航') estDays = 20;
        else estDays = 10;
        newRowData._estDays = estDays;

        if(dpResult.success || lxResult.success){
            document.getElementById('newRowPreview').innerHTML =
                '<span style="color:#2e7d32;font-weight:600">&#10003; 匹配成功</span> | ' +
                '分类: <b>' + esc(category) + '</b> | ' +
                '月份: <b>' + esc(month) + '</b> | ' +
                '运单号: <b>' + esc(d.运单号||'') + '</b> | ' +
                '国家: <b>' + esc(d.国家||'') + '</b> | ' +
                '渠道: <b>' + esc(d.渠道||'') + '</b> | ' +
                '运输方式分类: <b>' + esc(ysmcCat) + '</b> | ' +
                '预估时效: <b>' + (newRowData._estDays || '') + '天</b> | ' +
                '物流商: <b>' + esc(d.物流商||'') + '</b> | ' +
                '总箱数: <b>' + esc(d.总箱数||'') + '</b> | ' +
                '出库日期: <b>' + esc(dpDate||'') + '</b> | ' +
                '建单人: <b>' + esc(lx.建单人||'') + '</b> | ' +
                '收件仓库: <b>' + esc(lx.收件仓库||'') + '</b> | ' +
                'FBA号: <b>' + esc(lx.FBA号||'') + '</b> | ' +
                '状态: <b>' + esc(lx.状态||'') + '</b> | ' +
                '数量: <b>' + esc(lx.数量||'') + '</b> | ' +
                '总毛重: <b>' + esc(lx.总毛重||'') + '</b>';
            document.getElementById('newRowMsg').textContent = '';
        } else {
            newRowData = null;
            document.getElementById('newRowMsg').textContent = '未找到匹配数据';
            document.getElementById('newRowMsg').style.color = '#c62828';
        }
    })
    .catch(err=>{
        document.getElementById('newRowMsg').textContent = '查询出错: ' + err.message;
        document.getElementById('newRowMsg').style.color = '#c62828';
    });
}

function addNewRow(){
    if(!newRowData){
        document.getElementById('newRowMsg').textContent = '请先输入领星单号并查询匹配';
        document.getElementById('newRowMsg').style.color = '#c62828';
        return;
    }
    const d = newRowData;
    const ysmc = d.渠道 || '';
    // 运输方式分类 = IF(SEARCH("海",运输方式),"海运", IF(SEARCH("空",运输方式),"空运", IF(SEARCH("铁",运输方式),"铁路", IF(SEARCH("卡航",运输方式),"卡航","快递"))))
    let ysmcCat = '快递';
    if(ysmc.includes('海')) ysmcCat = '海运';
    else if(ysmc.includes('空')) ysmcCat = '空运';
    else if(ysmc.includes('铁')) ysmcCat = '铁路';
    else if(ysmc.includes('卡航')) ysmcCat = '卡航';
    // 预估时效(天) - 简化版：DHL/UPS红单=7天，其他根据运输方式分类估算
    let estDays = 0;
    if(ysmc.includes('DHL') || ysmc.includes('UPS红单')) estDays = 7;
    else if(ysmcCat === '空运') estDays = 15;
    else if(ysmcCat === '海运') estDays = 35;
    else if(ysmcCat === '铁路') estDays = 25;
    else if(ysmcCat === '卡航') estDays = 20;
    else estDays = 10;
    // 预估到达日期 = 出库日期 + 预估时效
    const outDate = d._outDate || '';
    let estArrival = '';
    if(outDate && estDays > 0){
        const dt = new Date(outDate);
        dt.setDate(dt.getDate() + estDays);
        estArrival = dt.getFullYear() + '-' + String(dt.getMonth()+1).padStart(2,'0') + '-' + String(dt.getDate()).padStart(2,'0');
    }
    const newRec = {
        '序号': '', '月份': d._month || '', '分类': d._category || '', '状态': d.状态 || '',
        '快递单': d['运单号.1'] || '', '出库日期': outDate, '创建时间': (d.创建时间 || '').substring(0, 10),
        '建单人': d.建单人 || '', '领星单号': d.领星单号 || '', 'FBA号': d.FBA号 || '',
        '国家': d.国家 || '', '地区分类': '', '箱数': d.总箱数 || '',
        '数量': d.数量 || '', '收件仓库': d.收件仓库 || '', '运输方式': ysmc,
        '运输方式分类': ysmcCat, '物流商': d.物流商 || '',
        '签收状态': '', '最新货物状态': '', '物流单号': d['运单号.1'] || '',
        'FBA签收时间': '', '预估时效(天)': estDays, '预估到达日期': estArrival,
        '签收时效(天)': '', '是否按预估时效到达': '', '备注': '', '总毛重': d.总毛重 || '',
        '_isNew': true,
        '_tracking_list': []
    };
    allData.unshift(newRec);
    filteredData = [...allData];
    currentPage = 1;
    renderTable();
    updateSummary();
    cancelNewRow();
}

function deleteRow(idx){
    if(!confirm('确定要删除这条记录吗？')) return;
    // 找到在allData中的实际索引
    const item = filteredData[idx];
    const realIdx = allData.indexOf(item);
    if(realIdx > -1) allData.splice(realIdx, 1);
    filteredData = [...allData];
    renderTable();
    updateSummary();
}

let _editIdx = -1;
const EDIT_COLS = ['月份','分类','状态','判断','快递单','出库日期','创建时间','建单人','领星单号','FBA号','国家','地区分类','箱数','数量','收件仓库','运输方式','运输方式分类','物流商','签收状态','已运输天数参考列','FBA签收时间','签收日期辅助列','备注','最新货物状态','物流单号','预估时效(天)','预估到达日期','签收时效(天)','是否按预估时效到达','总毛重','仓库称重','收费重量','承运单价/kg','预计单价/kg','附加费','预估运费/RMB','实际运费/RMB 25'];

function editRow(idx){
    _editIdx = idx;
    const item = filteredData[idx];
    if(!item) return;
    const container = document.getElementById('editFormFields');
    let html = '';
    EDIT_COLS.forEach(key => {
        const val = item[key] || '';
        const displayVal = (val === 'nan' || val === 'NaN' || val === 'None') ? '' : val;
        html += `<div style="display:flex;align-items:center;gap:4px">
            <label style="font-size:11px;color:#666;min-width:100px;white-space:nowrap">${key}:</label>
            <input type="text" id="edit_${key.replace(/[^a-zA-Z0-9\u4e00-\u9fff]/g,'_')}" value="${esc(String(displayVal))}" style="flex:1;padding:4px 8px;border:1px solid #ddd;border-radius:3px;font-size:12px">
        </div>`;
    });
    container.innerHTML = html;
    document.getElementById('editModal').classList.add('active');
}
function closeEditModal(){
    document.getElementById('editModal').classList.remove('active');
    _editIdx = -1;
}
function saveEditRow(){
    if(_editIdx < 0) return;
    const item = filteredData[_editIdx];
    EDIT_COLS.forEach(key => {
        const inputId = 'edit_' + key.replace(/[^a-zA-Z0-9\u4e00-\u9fff]/g,'_');
        const el = document.getElementById(inputId);
        if(el) item[key] = el.value;
    });
    closeEditModal();
    renderTable();
    renderSummary();
}

// 自动加载钉盘数据
function loadDingpanData(){
    fetch('/api/dingpan/data')
    .then(r=>r.json())
    .then(data=>{
        if(data.success && data.records && data.records.length > 0){
            importedDingpanData = data.records;
            dingpanLastUpdate = data.update_time || '';
            document.getElementById('dingpanInfo').textContent = '最近更新: ' + dingpanLastUpdate + ' | 共 ' + data.records.length + ' 条';
            renderDingpanTable();
        }
    })
    .catch(err=>{ console.log('加载钉盘数据失败:', err); });
}

// ========== 导入订单信息 ==========
function toggleImportMenu(){
    const m = document.getElementById('importMenu');
    m.style.display = m.style.display === 'none' ? 'block' : 'none';
}
function hideImportMenu(){
    document.getElementById('importMenu').style.display = 'none';
}
// 点击其他地方关闭菜单
document.addEventListener('click', function(e){
    const btn = document.getElementById('importBtn');
    const menu = document.getElementById('importMenu');
    if(btn && menu && !btn.contains(e.target) && !menu.contains(e.target)){
        menu.style.display = 'none';
    }
});
function showOrderImport(){
    document.getElementById('orderFileStatus').textContent = '未选择文件';
    document.getElementById('orderFileStatus').style.color = '#999';
    document.getElementById('orderImportModal').classList.add('active');
}
function doOrderImport(input){
    const file = input.files[0];
    if(!file) return;
    const statusEl = document.getElementById('orderFileStatus');
    statusEl.textContent = '导入中...';
    statusEl.style.color = '#1565c0';
    const formData = new FormData();
    formData.append('file', file);
    fetch('/api/order/import', {method:'POST', body:formData})
        .then(r=>r.json())
        .then(data=>{
            if(data.success){
                statusEl.textContent = '\u2705 ' + data.message;
                statusEl.style.color = '#2e7d32';
                // 重新加载页面数据
                setTimeout(()=>{ location.reload(); }, 1500);
            } else {
                statusEl.textContent = '\u274C ' + data.error;
                statusEl.style.color = '#c62828';
            }
        })
        .catch(err=>{ statusEl.textContent = '\u274C 导入出错'; statusEl.style.color = '#c62828'; });
    input.value = '';
}

// 渲染导入的轨迹数据表格
function renderImportedTable(type){
    let data, headId, bodyId;
    if(type === 'tracking'){
        data = importedTrackingData;
        headId = 'trackingTableHead';
        bodyId = 'trackingTableBody';
    } else {
        data = importedOutboundData;
        headId = 'outboundTableHead';
        bodyId = 'outboundTableBody';
    }
    if(!data || data.length === 0){
        document.getElementById(headId).innerHTML = '<th>#</th>';
        document.getElementById(bodyId).innerHTML = '<tr><td colspan="20" style="text-align:center;padding:40px;color:#999">暂无导入数据，请点击上方"导入"按钮</td></tr>';
        return;
    }
    const keys = Object.keys(data[0]);
    // 表头
    let headHtml = '<th style="width:40px;position:sticky;left:0;z-index:11;background:#f8f9fa">#</th>';
    keys.forEach(k => { headHtml += `<th>${esc(k)}</th>`; });
    document.getElementById(headId).innerHTML = headHtml;
    // 条数显示
    const countEl = type === 'tracking' ? document.getElementById('trackingCount') : document.getElementById('outboundCount');
    if(countEl) countEl.textContent = `共 ${data.length} 条`;
    // 表体
    let html = '';
    data.forEach((row, i) => {
        html += '<tr>';
        html += `<td style="position:sticky;left:0;background:inherit;z-index:5;font-size:11px;color:#999">${i+1}</td>`;
        keys.forEach(k => {
            let val = row[k] || '';
            if(k === '转单号' || k === '运单号' || k === '扩展运单号'){
                const info = getCarrierUrl(val);
                if(info && info.url && val && val !== 'nan' && val !== 'None'){
                    html += `<td><span class="carrier-badge ${info.carrier}" style="font-size:9px;padding:1px 6px;border-radius:3px;font-weight:600">${info.name}</span> <a href="${info.url}" target="_blank" style="color:#1a73e8;text-decoration:none;font-family:monospace;font-size:12px">${esc(val)}</a> <a href="${info.url}" target="_blank" style="font-size:11px;color:#fff;background:#1a73e8;padding:1px 6px;border-radius:4px;text-decoration:none;margin-left:4px">查轨迹</a></td>`;
                } else {
                    html += `<td>${esc(val)}</td>`;
                }
            } else {
                html += `<td>${esc(val)}</td>`;
            }
        });
        html += '</tr>';
    });
    document.getElementById(bodyId).innerHTML = html;
}

// Tab切换（更新版，支持导入数据Tab）
function switchTab(tab){
    const tabs = ['orders','dingpan','zd','jfq','nc'];
    document.querySelectorAll('.tab-btn').forEach((b,i)=>{ b.classList.toggle('active', tabs[i]===tab); });
    document.querySelectorAll('.tab-content').forEach(c=>c.classList.remove('active'));
    const el = document.getElementById('tab-'+tab);
    if(el) el.classList.add('active');
    if(tab === 'dingpan' && importedDingpanData.length === 0) loadDingpanData();
    if(tab === 'zd' || tab === 'jfq' || tab === 'nc') renderCarrierTree(tab);
}

fetch('/api/data').then(r=>r.json()).then(data=>{
    try { allData = data.orders; filteredData = [...allData]; } catch(e) { console.error('1',e); }
    try { pivotData.zd = data.zd_pivot; pivotData.jfq = data.jfq_pivot; pivotData.nc = data.nc_pivot; } catch(e) { console.error('2',e); }
    try {
    (data.creators||[]).forEach(c => {
        const opt = document.createElement('option');
        opt.value = c; opt.textContent = c;
        document.getElementById('creatorFilter').appendChild(opt);
    });
    } catch(e) { console.error('3 creators',e); }
    try {
    [...new Set(allData.map(r=>r['物流商']).filter(Boolean))].sort().forEach(c => {
        const opt = document.createElement('option');
        opt.value = c; opt.textContent = c;
        document.getElementById('carrierFilter').appendChild(opt);
    });
    } catch(e) { console.error('4 carrierFilter',e); }
    try { renderSummary(); } catch(e) { console.error('5 renderSummary',e); }
    try { renderTable(); } catch(e) { console.error('6 renderTable',e); }
    try { renderPivotTree('zd'); } catch(e) { console.error('7 pivot zd',e); }
    try { renderPivotTree('jfq'); } catch(e) { console.error('8 pivot jfq',e); }
    try { renderPivotTree('nc'); } catch(e) { console.error('9 pivot nc',e); }
    // 加载物流单号明细
    CARRIER_DATA['zd'] = data.carrier_zd || [];
    CARRIER_DATA['jfq'] = data.carrier_jfq || [];
    CARRIER_DATA['nc'] = data.carrier_nc || [];
    console.log('carrier_zd:', CARRIER_DATA['zd'].length, '条');
    console.log('carrier_jfq:', CARRIER_DATA['jfq'].length, '条');
    console.log('carrier_nc:', CARRIER_DATA['nc'].length, '条');
});

function getCarrierUrl(no){
    if(!no) return {carrier:'default', url:'', name:'未知'};
    if(no.startsWith('1Z')) return {carrier:'ups', url:`https://www.ups.com/track?tracknum=${no}`, name:'UPS'};
    if(/^\d{12}$/.test(no)||/^\d{15}$/.test(no)||no.startsWith('365')) return {carrier:'fedex', url:`https://www.fedex.com/fedextrack/?trknbr=${no}`, name:'FEDEX'};
    if(no.startsWith('JJD')||no.startsWith('0034')) return {carrier:'dhl', url:`https://www.dhl.com/cn-zh/home/tracking.html?tracking-id=${no}`, name:'DHL'};
    if(/^\d{14}$/.test(no)) return {carrier:'dpd', url:`https://www.dpd.co.uk/tracking/tracking.do?search=${no}`, name:'DPD'};
    return {carrier:'default', url:`https://t.17track.net/zh-cn#nums=${encodeURIComponent(no)}`, name:'17track'};
}

function countItems(group){ let c=0; (group.children||[]).forEach(sub=>{c+=(sub.items||[]).length;}); return c; }

// ========== 物流单号明细 ==========
const CARRIER_DATA = {zd:[], jfq:[], nc:[]};
let _carrierImportType = '';
const CARRIER_NAMES = {zd:'仲达', jfq:'金飞旗', nc:'奈川'};

function showCarrierImport(type){
    _carrierImportType = type;
    document.getElementById('carrierImportTitle').textContent = '\uD83D\uDCE6 导入' + CARRIER_NAMES[type] + '物流单号数据';
    document.getElementById('carrierFileStatus').textContent = '未选择文件';
    document.getElementById('carrierImportModal').classList.add('active');
}
function doCarrierImport(input){
    const file = input.files[0];
    if(!file) return;
    const statusEl = document.getElementById('carrierFileStatus');
    statusEl.textContent = '导入中...';
    statusEl.style.color = '#1565c0';
    const formData = new FormData();
    formData.append('file', file);
    formData.append('type', _carrierImportType);
    fetch('/api/carrier/import', {method:'POST', body:formData})
        .then(r=>r.json())
        .then(data=>{
            if(data.success){
                statusEl.textContent = '\u2705 ' + data.message;
                statusEl.style.color = '#2e7d32';
                // 重新加载
                fetch('/api/carrier/data/' + _carrierImportType).then(r=>r.json()).then(d=>{
                    if(d.success){
                        CARRIER_DATA[_carrierImportType] = d.records;
                        renderCarrierTree(_carrierImportType);
                    }
                });
            } else {
                statusEl.textContent = '\u274C ' + data.error;
                statusEl.style.color = '#c62828';
            }
        })
        .catch(err=>{ statusEl.textContent = '\u274C 导入出错'; statusEl.style.color = '#c62828'; });
    input.value = '';
}
function renderCarrierTree(type){
    const q = (document.getElementById(type + 'Search') || {}).value || '';
    const qUpper = q.trim().toUpperCase();
    const data = CARRIER_DATA[type] || [];
    const container = document.getElementById(type + 'Tree');
    const statsEl = document.getElementById(type + 'Stats');
    if(!container || !statsEl) return;

    // 按客户运单号分组
    const groups = {};
    data.forEach(r => {
        const key = r['\u5BA2\u6237\u8FD0\u5355\u53F7'] || '\u672A\u77E5';
        if(!groups[key]) groups[key] = [];
        groups[key].push(r);
    });

    const groupKeys = Object.keys(groups).sort();
    let totalItems = 0;
    let visibleCount = 0;

    let html = '';
    groupKeys.forEach((gk, gi) => {
        const items = groups[gk];
        totalItems += items.length;
        // 搜索过滤
        let filteredItems = items;
        if(qUpper){
            filteredItems = items.filter(r =>
                gk.toUpperCase().includes(qUpper) ||
                (r['\u7269\u6D41\u5355\u53F7']||'').toUpperCase().includes(qUpper)
            );
        }
        if(qUpper && filteredItems.length === 0) return;
        visibleCount++;
        const cnt = filteredItems.length;

        html += '<div class="pivot-group" data-gi="' + gi + '">';
        html += '<div class="pivot-group-header" onclick="togglePivotGroup(this)">';
        html += '<span class="arrow">&#9654;</span>';
        html += '<span class="g-name">' + esc(gk) + '</span>';
        html += '<span class="g-count">' + cnt + ' \u4E2A\u5355\u53F7</span>';
        // 查轨迹按钮
        const trackNos = filteredItems.filter(r => r['\u7269\u6D41\u5355\u53F7']).map(r => r['\u7269\u6D41\u5355\u53F7']).join(',');
        if(trackNos){
            html += '<a href="https://t.17track.net/zh-cn#nums=' + encodeURIComponent(trackNos) + '" target="_blank" class="carrier-btn" style="margin-left:auto;font-size:11px;padding:4px 10px" onclick="event.stopPropagation()">&#128269; \u67E5\u8F68\u8FF9</a>';
        }
        html += '</div>';
        html += '<div class="pivot-children">';
        filteredItems.forEach(r => {
            const no = r['\u7269\u6D41\u5355\u53F7'] || '';
            const info = no ? getCarrierUrl(no) : {carrier:'default', url:'', name:'\u672A\u77E5'};
            html += '<div class="pivot-sub">';
            if(no){
                html += '<span class="s-name"><a href="' + info.url + '" target="_blank">' + esc(no) + '</a></span>';
                html += '<span style="font-size:11px;color:#999;margin-left:auto"><span class="carrier-badge ' + info.carrier + '">' + info.name + '</span></span>';
            } else {
                html += '<span class="s-name" style="color:#ccc">\u65E0\u7269\u6D41\u5355\u53F7</span>';
            }
            html += '</div>';
        });
        html += '</div></div>';
    });

    if(!html) html = '<div style="text-align:center;padding:40px;color:#999">\u6682\u65E0\u6570\u636E\uFF0C\u8BF7\u70B9\u51FB\u5BFC\u5165\u6309\u94AE\u5BFC\u5165\u6570\u636E</div>';
    container.innerHTML = html;
    statsEl.textContent = qUpper ? '\u7B5B\u9009\u663E\u793A ' + visibleCount + '/' + groupKeys.length + ' \u7EC4' : '\u5171 ' + groupKeys.length + ' \u7EC4, ' + totalItems + ' \u4E2A\u5355\u53F7';
}

function renderPivotTree(type){
    const data = pivotData[type] || [];
    const container = document.getElementById(type+'Tree');
    const statsEl = document.getElementById(type+'Stats');
    let totalItems = 0;
    data.forEach(g => { totalItems += countItems(g); });
    statsEl.textContent = `共 ${data.length} 组, ${totalItems} 个单号`;
    let html = '';
    data.forEach((group, gi) => {
        const cnt = countItems(group);
        html += `<div class="pivot-group" data-gi="${gi}"><div class="pivot-group-header" onclick="togglePivotGroup(this)">`;
        html += `<span class="arrow">&#9654;</span><span class="g-name">${esc(group.name)}</span><span class="g-count">${cnt} 个单号</span></div>`;
        html += '<div class="pivot-children">';
        (group.children||[]).forEach(sub => {
            if(sub.name) html += `<div class="pivot-sub"><span class="s-name">${esc(sub.name)}</span><span style="font-size:11px;color:#999;margin-left:auto">${(sub.items||[]).length}个</span></div>`;
            (sub.items||[]).forEach(item => {
                const info = getCarrierUrl(item);
                html += `<div class="pivot-item"><span class="carrier-badge ${info.carrier}">${info.name}</span>`;
                html += `<a href="${info.url}" target="_blank" title="在${info.name}查询">${esc(item)}</a>`;
                html += `<a href="${info.url}" target="_blank" class="track-btn">&#128269; ${info.name}查轨迹</a></div>`;
            });
        });
        html += '</div></div>';
    });
    container.innerHTML = html || '<div style="text-align:center;padding:40px;color:#999">暂无数据</div>';
}

function togglePivotGroup(el){
    el.nextElementSibling.classList.toggle('open');
    el.querySelector('.arrow').classList.toggle('open');
}

function filterPivot(type){
    const q = document.getElementById(type+'SearchInput').value.trim().toUpperCase();
    const groups = document.querySelectorAll(`#tab-${type} .pivot-group`);
    let visibleCount = 0;
    groups.forEach(g => {
        const match = !q || g.textContent.toUpperCase().includes(q);
        g.style.display = match ? '' : 'none';
        if(match){
            visibleCount++;
            if(q){ g.querySelector('.pivot-children').classList.add('open'); g.querySelector('.arrow').classList.add('open'); }
        }
    });
    const total = pivotData[type] ? pivotData[type].length : 0;
    document.getElementById(type+'Stats').textContent = q ? `筛选显示 ${visibleCount}/${total} 组` : `共 ${total} 组`;
}
</script>
</body>
</html>'''


# ========== 仲达系统API对接（使用Playwright自动化） ==========

ZD_BASE_URL = 'https://szzdgj.nextsls.com'
ZD_USERNAME = '劲麦'
ZD_PASSWORD = '123456'
zd_login_time = 0
ZD_SESSION_TIMEOUT = 3600  # 1小时过期
zd_lock = None  # 并发锁，防止同时查询冲突


def _get_zd_lock():
    """获取线程锁"""
    global zd_lock
    if zd_lock is None:
        import threading
        zd_lock = threading.Lock()
    return zd_lock


def _zd_ensure_browser_sync():
    """确保仲达浏览器实例可用（同步版本，使用playwright.sync_api）"""
    global zd_login_time
    if zd_login_time > 0 and (time.time() - zd_login_time < ZD_SESSION_TIMEOUT):
        return True  # 登录还有效，搜索时会重新打开页面
    try:
        from playwright.sync_api import sync_playwright
        pw = sync_playwright().start()
        browser = pw.chromium.launch(headless=True, args=['--no-sandbox'])
        context = browser.new_context(
            user_agent='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36',
            viewport={'width': 1920, 'height': 1080}
        )
        page = context.new_page()
        # 登录
        page.goto(f'{ZD_BASE_URL}/tms/wos/login', wait_until='networkidle', timeout=30000)
        page.wait_for_timeout(2000)
        username_input = page.locator('input[type="text"], input[name="username"], input[placeholder*="用户"]').first
        password_input = page.locator('input[type="password"]').first
        username_input.fill(ZD_USERNAME)
        password_input.fill(ZD_PASSWORD)
        login_btn = page.locator('button[type="submit"], button:has-text("登录")').first
        login_btn.click()
        page.wait_for_url('**/home**', timeout=15000)
        page.wait_for_timeout(3000)
        zd_login_time = time.time()
        page.close()
        context.close()
        browser.close()
        pw.stop()
        print("[仲达] Playwright登录成功")
        return True
    except Exception as e:
        print(f"[仲达] Playwright登录失败: {e}")
        zd_login_time = 0
        return False


def _zd_search_sync(tracking_no):
    """用Playwright同步API在仲达系统搜索运单，获取路由信息"""
    global zd_login_time
    if not _zd_ensure_browser_sync():
        return []

    try:
        from playwright.sync_api import sync_playwright
        pw = sync_playwright().start()
        browser = pw.chromium.launch(headless=True, args=['--no-sandbox'])
        context = browser.new_context(
            user_agent='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36',
            viewport={'width': 1920, 'height': 1080}
        )
        page = context.new_page()

        # 用cookie方式登录（比UI登录快很多）
        # 先访问登录页获取cookie
        page.goto(f'{ZD_BASE_URL}/tms/wos/login', wait_until='networkidle', timeout=30000)
        page.wait_for_timeout(1000)
        # 通过API登录
        login_result = page.evaluate('''async () => {
            const r = await fetch('/rest/tms/wos/auth/login', {
                method: 'POST',
                headers: {'Content-Type': 'application/json'},
                body: JSON.stringify({username: '劲麦', password: '123456'})
            });
            return await r.json();
        }''')

        if not login_result or login_result.get('success') != 1:
            print(f"[仲达] API登录失败: {login_result}")
            page.close()
            context.close()
            browser.close()
            pw.stop()
            return []

        token = login_result['data']['token']
        # 存储token到localStorage
        page.evaluate(f'localStorage.setItem("token", "{token}")')
        zd_login_time = time.time()
        print("[仲达] 登录成功")

        # 导航到运单页面
        page.goto(f'{ZD_BASE_URL}/tms/wos/shipment?activeTab=all', wait_until='networkidle', timeout=30000)
        page.wait_for_timeout(3000)

        # 拦截API响应
        list_data = {}
        view_data = {}

        def handle_response(response):
            url = response.url
            if 'shipment/lists' in url and response.request.method == 'POST':
                try:
                    data = response.json()
                    list_data['data'] = data
                except:
                    pass
            elif 'shipment/view' in url:
                try:
                    data = response.json()
                    view_data['data'] = data
                except:
                    pass

        page.on('response', handle_response)

        # 搜索
        search_input = page.locator('input[placeholder*="输入单号"]').first
        search_input.fill(tracking_no)
        page.wait_for_timeout(500)
        search_button = page.locator('button:has-text("搜 索"), button:has-text("搜索")').first
        search_button.click()
        page.wait_for_timeout(5000)

        # 检查列表结果
        if not list_data.get('data'):
            print(f"[仲达] 未获取到列表数据")
            page.close()
            context.close()
            browser.close()
            pw.stop()
            return []

        ld = list_data['data']
        if ld.get('success') != 1:
            print(f"[仲达] 列表查询失败: {ld.get('info', '')}")
            page.close()
            context.close()
            browser.close()
            pw.stop()
            return []

        # 从组件中提取数据
        components = ld.get('data', {}).get('components', {})
        table = components.get('gridView', {}).get('table', {})
        ds = table.get('dataSource', [])

        if not ds:
            print(f"[仲达] 快递单号 {tracking_no} 未找到匹配运单")
            page.close()
            context.close()
            browser.close()
            pw.stop()
            return []

        first_row = ds[0]
        shipment_number = first_row.get('shipment_number', '')
        last_tracking = first_row.get('last_tracking', '')
        last_tracking_clean = last_tracking.replace('<br/>', ' ').replace('<br>', ' ').strip()
        print(f"[仲达] 找到运单: {shipment_number}, 最新路由: {last_tracking_clean[:80]}")

        # 点击运单号获取详情（含完整路由）
        waybill_link = page.locator('.btn-slidepanel-open').first
        if waybill_link.count() > 0:
            waybill_link.click()
            page.wait_for_timeout(8000)

        # 提取路由信息
        routes = []
        if view_data.get('data'):
            vd = view_data['data']
            if vd.get('success') == 1:
                try:
                    rows = vd.get('data', {}).get('rows', [])
                    for row in rows:
                        comps = row.get('components', [])
                        if isinstance(comps, list):
                            for comp in comps:
                                if isinstance(comp, dict) and comp.get('comKey') == 'tms-csos-shipment-tracking':
                                    tracking_comp = comp.get('data', {}).get('body', {}).get('components', [])
                                    for tc in tracking_comp:
                                        if isinstance(tc, dict):
                                            ds_routes = tc.get('data', {}).get('dataSource', [])
                                            if ds_routes:
                                                for r in ds_routes:
                                                    routes.append({
                                                        'routeTime': r.get('title', ''),
                                                        'routeInfo': r.get('info', ''),
                                                    })
                except Exception as e:
                    print(f"[仲达] 解析路由数据异常: {e}")

        # 如果没有找到详细路由，至少返回最后路由
        if not routes and last_tracking_clean:
            routes.append({
                'routeTime': '',
                'routeInfo': last_tracking_clean,
            })

        print(f"[仲达] 获取到 {len(routes)} 条路由信息")
        page.close()
        context.close()
        browser.close()
        pw.stop()
        return routes

    except Exception as e:
        print(f"[仲达] 搜索异常: {e}")
        zd_login_time = 0
        return []


def zd_get_routes(tracking_no):
    """用快递单号在仲达系统搜索运单，获取路由信息"""
    if not tracking_no or not tracking_no.strip():
        return []
    lock = _get_zd_lock()
    lock.acquire()
    try:
        return _zd_search_sync(tracking_no.strip())
    finally:
        lock.release()


# ========== Flask路由 ==========

@app.route('/')
def index():
    return render_template_string(HTML_TEMPLATE)


def _load_carrier_from_file(ctype):
    """从carrier_data文件夹读取物流单号数据"""
    try:
        _excel_path = os.path.join(CARRIER_DATA_DIR, f'{ctype}_data.xlsx')
        if not os.path.exists(_excel_path):
            return []
        _df = pd.read_excel(_excel_path, header=0)
        _df.columns = [str(c).strip() for c in _df.columns]
        _df = _df.dropna(how='all')
        records = []
        for _, row in _df.iterrows():
            rec = {}
            for col in _df.columns:
                val = row.get(col, '')
                if pd.isna(val):
                    val = ''
                elif isinstance(val, float) and val == int(val):
                    val = str(int(val))
                else:
                    val = str(val)
                rec[col] = val
            records.append(rec)
        return records
    except:
        return []

@app.route('/api/data')
def api_data():
    d = app.config['DATA']
    orders = d['orders']

    # ========== 领星数据VLOOKUP匹配（导入后自动生效）==========
    if _lx_data_store.get('fhd') or _lx_data_store.get('bhd') or _lx_data_store.get('spcd'):
        lx_matched = 0
        for order in orders:
            lx_no = str(order.get('领星单号', '')).strip()
            if not lx_no or lx_no == 'nan' or lx_no == 'None':
                continue
            # 判断分类
            category = '发货单'
            if lx_no.startswith('OW'):
                category = '备货单'
            elif len(lx_no) == 17:
                category = '长单'

            # 匹配建单人、创建时间、状态、FBA号、收件仓库、数量、总毛重
            if category == '备货单':
                for r in _lx_data_store.get('bhd', []):
                    if str(r.get('备货单号', '')).strip() == lx_no:
                        if not order.get('建单人'): order['建单人'] = r.get('创建人', '')
                        if not order.get('创建时间'): order['创建时间'] = (r.get('创建时间', '') or '')[:10]
                        if not order.get('状态'): order['状态'] = r.get('单据状态', '')
                        if not order.get('收件仓库'): order['收件仓库'] = r.get('收货仓库', '')
                        lx_matched += 1
                        break
                # Sheet2匹配数量（系统备货数量）
                bhd_qty = _lx_data_store.get('bhd_qty', {})
                if lx_no in bhd_qty:
                    if not order.get('数量'): order['数量'] = bhd_qty[lx_no]
                # Sheet1匹配总毛重
                pivot = _lx_data_store.get('bhd_pivot', {})
                if lx_no in pivot:
                    if not order.get('总毛重'): order['总毛重'] = pivot[lx_no]
            elif category == '发货单':
                for r in _lx_data_store.get('fhd', []):
                    if str(r.get('发货单号', '')).strip() == lx_no:
                        if not order.get('建单人'): order['建单人'] = r.get('创建人', '')
                        if not order.get('创建时间'): order['创建时间'] = (r.get('创建时间', '') or '')[:10]
                        if not order.get('状态'): order['状态'] = r.get('发货单状态', '')
                        lx_matched += 1
                        break
                # 装箱信息匹配FBA号和收件仓库（店铺）
                for r in _lx_data_store.get('fhzx', []):
                    if str(r.get('发货单号', '')).strip() == lx_no:
                        if not order.get('FBA号'): order['FBA号'] = r.get('货件单号', '')
                        if not order.get('收件仓库'): order['收件仓库'] = r.get('店铺', '')
                        break
                # Sheet1匹配数量（发货量）
                fhd_qty = _lx_data_store.get('fhd_qty', {})
                if lx_no in fhd_qty:
                    if not order.get('数量'): order['数量'] = fhd_qty[lx_no]
                # Sheet2匹配总毛重
                pivot = _lx_data_store.get('fhd_pivot', {})
                if lx_no in pivot:
                    if not order.get('总毛重'): order['总毛重'] = pivot[lx_no]
            elif category == '长单':
                for r in _lx_data_store.get('spcd', []):
                    no1 = str(r.get('发货单号', '')).strip()
                    no2 = str(r.get(list(r.keys())[2], '')).strip() if len(r.keys()) > 2 else ''
                    if no1 == lx_no or no2 == lx_no:
                        if not order.get('建单人'): order['建单人'] = r.get('创建人', '')
                        if not order.get('创建时间'): order['创建时间'] = (r.get('创建时间', '') or '')[:10]
                        if not order.get('状态'): order['状态'] = r.get('发货单状态', '')
                        if not order.get('收件仓库'): order['收件仓库'] = r.get('店铺', '')
                        lx_matched += 1
                        break
                # Sheet1匹配发货量和总毛重
                pivot = _lx_data_store.get('spcd_pivot', {})
                if lx_no in pivot:
                    if not order.get('数量'): order['数量'] = pivot[lx_no].get('发货量', '')
                    if not order.get('总毛重'): order['总毛重'] = pivot[lx_no].get('总毛重', '')

        if lx_matched > 0:
            print(f"  领星VLOOKUP匹配: {lx_matched} 条")

    result = {
        'orders': d['orders'],
        'creators': d['creators'],
        'zd_pivot': d['zd_pivot'],
        'jfq_pivot': d['jfq_pivot'],
        'nc_pivot': d['nc_pivot'],
        'imported_tracking': d.get('imported_tracking', []),
        'imported_outbound': d.get('imported_outbound', []),
        'carrier_zd': _load_carrier_from_file('zd'),
        'carrier_jfq': _load_carrier_from_file('jfq'),
        'carrier_nc': _load_carrier_from_file('nc'),
    }
    return jsonify(result)


# ========== 批量导入订单API ==========
@app.route('/api/orders/batch_import', methods=['POST'])
def api_orders_batch_import():
    """批量导入订单Excel"""
    if 'file' not in request.files:
        return jsonify({'success': False, 'error': '未选择文件'})
    f = request.files['file']
    save_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), f'batch_import_{int(time.time())}.xlsx')
    f.save(save_path)
    try:
        df = pd.read_excel(save_path, header=0)
        df.columns = [str(c).strip() for c in df.columns]
        df = df.dropna(how='all')

        # 加载钉盘数据用于匹配
        dingpan_records, _ = _load_dingpan_data()
        dp_map = {}
        if dingpan_records:
            for dp in dingpan_records:
                lx = str(dp.get('领星单号', '')).strip()
                if lx:
                    dp_map[lx] = dp

        added = 0
        d = app.config.get('DATA', {})
        orders = d.get('orders', [])

        for _, row in df.iterrows():
            lx_no = str(row.get('领星单号', '')).strip()
            if not lx_no or lx_no == 'nan':
                continue

            # 判断分类
            category = '发货单'
            if lx_no.startswith('OW'):
                category = '备货单'
            elif len(lx_no) == 17:
                category = '长单'

            # 从钉盘匹配
            dp = dp_map.get(lx_no, {})
            ysmc = str(dp.get('渠道', '') or row.get('运输方式', '')).strip()

            # 运输方式分类
            ysmcCat = '快递'
            if '海' in ysmc: ysmcCat = '海运'
            elif '空' in ysmc: ysmcCat = '空运'
            elif '铁' in ysmc: ysmcCat = '铁路'
            elif '卡航' in ysmc: ysmcCat = '卡航'

            # 预估时效
            estDays = 10
            if 'DHL' in ysmc or 'UPS红单' in ysmc: estDays = 7
            elif ysmcCat == '空运': estDays = 15
            elif ysmcCat == '海运': estDays = 35
            elif ysmcCat == '铁路': estDays = 25
            elif ysmcCat == '卡航': estDays = 20

            out_date = str(row.get('出库日期', '') or dp.get('出库日期', '')).strip()
            if out_date and len(out_date) > 10:
                out_date = out_date[:10]

            # 预估到达日期
            estArrival = ''
            if out_date and estDays > 0:
                try:
                    dt = pd.to_datetime(out_date) + pd.Timedelta(days=estDays)
                    estArrival = dt.strftime('%Y-%m-%d')
                except:
                    pass

            new_rec = {
                '序号': '', '月份': str(row.get('月份', '')).strip(), '分类': str(row.get('分类', '')).strip() or category,
                '状态': str(row.get('状态', '')).strip(), '快递单': str(row.get('快递单', '')).strip() or str(dp.get('运单号.1', '')).strip(),
                '出库日期': out_date, '创建时间': str(row.get('创建时间', '')).strip()[:10],
                '建单人': str(row.get('建单人', '')).strip(), '领星单号': lx_no,
                'FBA号': str(row.get('FBA号', '')).strip(), '国家': str(row.get('国家', '')).strip() or str(dp.get('国家', '')).strip(),
                '地区分类': str(row.get('地区分类', '')).strip(), '箱数': str(row.get('箱数', '')).strip() or str(dp.get('总箱数', '')).strip(),
                '数量': str(row.get('数量', '')).strip(), '收件仓库': str(row.get('收件仓库', '')).strip(),
                '运输方式': ysmc, '运输方式分类': ysmcCat,
                '物流商': str(row.get('物流商', '')).strip() or str(dp.get('物流商', '')).strip(),
                '签收状态': str(row.get('签收状态', '')).strip(),
                '最新货物状态': '', '物流单号': str(row.get('快递单', '')).strip() or str(dp.get('运单号.1', '')).strip(),
                'FBA签收时间': '', '预估时效(天)': estDays, '预估到达日期': estArrival,
                '签收时效(天)': '', '是否按预估时效到达': '', '备注': str(row.get('备注', '')).strip(),
                '总毛重': str(row.get('总毛重', '')).strip(),
                '_isNew': True, '_tracking_list': []
            }
            orders.insert(0, new_rec)
            added += 1

        return jsonify({'success': True, 'message': f'成功导入{added}条订单', 'count': added})
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'success': False, 'error': str(e)})


# ========== 钉盘数据预加载 ==========
# 嵌入的2026年原始数据（压缩存储）
import gzip, base64 as _b64
try:
    with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'dingpan_embed.py'), 'r', encoding='utf-8') as _ef:
        exec(_ef.read())
    _DINGPAN_BUILTIN = json.loads(gzip.decompress(_b64.b64decode(DINGPAN_DATA_B64)).decode('utf-8'))
    print(f"[钉盘] 内置数据加载成功: {len(_DINGPAN_BUILTIN)} 条")
except Exception as _e:
    _DINGPAN_BUILTIN = []
    print(f"[钉盘] 内置数据加载失败: {_e}")

def _load_dingpan_data():
    """加载钉盘2026年数据（优先内置数据，其次JSON文件）"""
    # 优先使用内置数据
    if _DINGPAN_BUILTIN:
        return _DINGPAN_BUILTIN, '2026年原始数据（内置）'
    # 其次尝试JSON文件
    base_dir = os.path.dirname(os.path.abspath(__file__))
    json_file = os.path.join(base_dir, 'dingpan_data.json')
    if os.path.exists(json_file):
        try:
            with open(json_file, 'r', encoding='utf-8') as fp:
                records = json.load(fp)
            mtime = os.path.getmtime(json_file)
            update_time = time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(mtime))
            return records, update_time
        except Exception as e:
            print(f"[钉盘] JSON加载失败: {e}")
    return [], ''



@app.route('/api/dingpan/data')
def api_dingpan_data():
    """获取钉盘数据"""
    records, update_time = _load_dingpan_data()
    return jsonify({
        'success': True,
        'count': len(records),
        'update_time': update_time,
        'records': records
    })


@app.route('/api/order/import', methods=['POST'])
def api_order_import():
    if 'file' not in request.files:
        return jsonify({'success': False, 'error': '未选择文件'})
    f = request.files['file']
    if not f.filename:
        return jsonify({'success': False, 'error': '未选择文件'})
    try:
        df = pd.read_excel(f, header=0)
        df.columns = [str(c).strip() for c in df.columns]
        df = df.dropna(how='all')
        
        # 标准化列名映射
        TARGET_COLS = ['月份','分类','状态','判断','快递单','出库日期','创建时间','建单人','领星单号','FBA号','国家','地区分类','箱数','数量','收件仓库','运输方式','运输方式分类','物流商','签收状态','已运输天数参考列','FBA签收时间','签收日期辅助列','备注','最新货物状态','物流单号','预估时效(天)','预估到达日期','签收时效(天)','是否按预估时效到达','总毛重','仓库称重','收费重量','承运单价/kg','预计单价/kg','附加费','预估运费/RMB','实际运费/RMB 25']
        
        # 简单映射：直接按列名包含关系匹配
        rename_map = {}
        for c in df.columns:
            if c in TARGET_COLS:
                rename_map[c] = c
                continue
            for t in TARGET_COLS:
                if t in c or c in t:
                    rename_map[c] = t
                    break
        df = df.rename(columns=rename_map)
        
        # 只保留目标列
        for col in TARGET_COLS:
            if col not in df.columns:
                df[col] = ''
        
        # 保存到 order_data/ 文件夹
        import_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'order_data')
        os.makedirs(import_dir, exist_ok=True)
        save_path = os.path.join(import_dir, 'order_import.xlsx')
        
        # 保存标准化数据
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = '订单信息'
        ws.append(TARGET_COLS)
        for _, row in df.iterrows():
            vals = []
            for col in TARGET_COLS:
                val = row[col]
                if pd.isna(val):
                    vals.append('')
                elif isinstance(val, float) and val == int(val):
                    vals.append(str(int(val)))
                else:
                    vals.append(str(val))
            ws.append(vals)
        wb.save(save_path)
        
        # 匹配到现有订单（通过快递单号或领星单号），只更新不新增
        data = app.config.get('DATA', {})
        orders = data.get('orders', [])
        match_count = 0
        update_count = 0
        
        # 构建导入数据的映射（按快递单号）
        import_map = {}
        for _, row in df.iterrows():
            kd = str(row['快递单']).strip().replace('\n','').replace('\t','').replace(' ','')
            if kd and kd != 'nan':
                import_map[kd] = row
        
        # 匹配已有订单并更新（快递单号和领星单号都尝试匹配）
        for order in orders:
            kd = str(order.get('快递单', '')).strip().replace('\n','').replace('\t','').replace(' ','')
            lx = str(order.get('领星单号', '')).strip().replace('\n','').replace('\t','').replace(' ','')
            imp_row = None
            if kd and kd in import_map:
                imp_row = import_map[kd]
            elif lx and lx in import_map:
                imp_row = import_map[lx]
            if imp_row is not None:
                match_count += 1
                # 导入数据优先，只更新空字段
                for col in ['物流单号', '签收状态', '最新货物状态', 'FBA签收时间', '出库日期', '国家', '箱数', '数量', '收件仓库', '运输方式', '运输方式分类', '物流商', '备注']:
                    imp_val = str(imp_row[col]).strip()
                    if imp_val and imp_val != 'nan' and imp_val != 'None':
                        existing = str(order.get(col, '')).strip()
                        if not existing or existing == 'nan' or existing == '-' or existing == 'None':
                            order[col] = imp_val
                            update_count += 1
        
        return jsonify({'success': True, 'message': f'导入{len(df)}条，匹配{match_count}条订单，更新{update_count}个字段', 'count': len(df), 'match_count': match_count, 'update_count': update_count})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})


@app.route('/api/carrier/import', methods=['POST'])
def api_carrier_import():
    if 'file' not in request.files:
        return jsonify({'success': False, 'error': '未选择文件'})
    f = request.files['file']
    ctype = request.form.get('type', '')
    if ctype not in _carrier_store:
        return jsonify({'success': False, 'error': '未知类型'})
    save_path = os.path.join(CARRIER_DATA_DIR, f'{ctype}_data.xlsx')
    f.save(save_path)
    try:
        df = pd.read_excel(save_path, header=0)
        df.columns = [str(c).strip() for c in df.columns]
        df = df.dropna(how='all')
        # 统一列名映射
        col_map = {}
        for c in df.columns:
            cl = c.lower()
            if '客户订单号' in c or '客户运单号' in c or '参考号' in c:
                col_map[c] = '客户运单号'
            elif '扩展箱号' in c or '扩展单号' in c or '箱号' in c:
                col_map[c] = '扩展单号'
            elif '转单号' in c or '子单跟踪号' in c or '物流单号' in c:
                col_map[c] = '物流单号'
        df = df.rename(columns=col_map)
        # 确保只有3列
        for col in ['客户运单号', '扩展单号', '物流单号']:
            if col not in df.columns:
                df[col] = ''
        df = df[['客户运单号', '扩展单号', '物流单号']]
        # 转换为records
        new_records = []
        for _, row in df.iterrows():
            rec = {}
            for col in ['客户运单号', '扩展单号', '物流单号']:
                val = row.get(col, '')
                if pd.isna(val):
                    val = ''
                elif isinstance(val, float) and val == int(val):
                    val = str(int(val))
                else:
                    val = str(val)
                rec[col] = val
            new_records.append(rec)
        # 合并：按客户运单号+物流单号去重覆盖
        existing = list(_carrier_store.get(ctype, []))
        existing_map = {}
        for r in existing:
            key = (r.get('客户运单号', ''), r.get('物流单号', ''))
            existing_map[key] = r
        new_count = 0
        for r in new_records:
            key = (r.get('客户运单号', ''), r.get('物流单号', ''))
            if key not in existing_map:
                new_count += 1
            existing_map[key] = r
        final_records = list(existing_map.values())
        _carrier_store[ctype] = final_records
        app.config['DATA']['carrier_' + ctype] = final_records
        # 保存到Excel
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = '物流单号明细'
        ws.append(['客户运单号', '扩展单号', '物流单号'])
        for r in final_records:
            ws.append([r.get('客户运单号', ''), r.get('扩展单号', ''), r.get('物流单号', '')])
        wb.save(save_path)
        return jsonify({'success': True, 'message': f'导入成功，新增{new_count}条，共{len(final_records)}条', 'count': len(final_records)})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})


@app.route('/api/carrier/data/<ctype>')
def api_carrier_data(ctype):
    """获取物流商数据"""
    if ctype in _carrier_store:
        return jsonify({'success': True, 'records': _carrier_store[ctype]})
    return jsonify({'success': False, 'error': '未知类型'})


@app.route('/api/dingpan/lookup/<lx_no>')
def api_dingpan_lookup(lx_no):
    """根据领星单号查询钉盘数据"""
    records, _ = _load_dingpan_data()
    for r in records:
        if str(r.get('领星单号', '')).strip() == lx_no.strip():
            return jsonify({'success': True, 'data': r})
    return jsonify({'success': False, 'error': '未找到匹配的领星单号'})


# ========== 领星数据导入 ==========
LX_DATA_CONFIG = {
    'fhd': {
        'name': '发货单详情',
        'key_col': '发货单号',       # B列 - 匹配键
        'cols_map': {
            '发货单号': '发货单号',    # B列
            '创建时间': '创建时间',    # G列(7)
            '建单人': '建单人',        # F列(6)
            '状态': '状态',            # O列(14)
            'FBA号': 'FBA号',          # H列(7,从装箱信息)
            '数量': '数量',            # 从透视表
            '收件仓库': '收件仓库',    # J列(9,从装箱信息)
            '系统重量': '系统重量',    # 从装箱透视
        }
    },
    'bhd': {
        'name': '备货单详情',
        'key_col': '备货单号',       # A列 - 匹配键
        'cols_map': {
            '备货单号': '备货单号',    # A列
            '创建时间': '创建时间',    # C列(3)
            '建单人': '建单人',        # D列(4)
            '状态': '状态',            # B列(2)
            'FBA号': 'FBA号',          # 从海外仓单号信息
            '数量': '数量',            # 从透视表
            '收件仓库': '收件仓库',    # L列(12)
            '系统重量': '系统重量',    # 从装箱透视
        }
    },
    'spcd': {
        'name': 'SP长单详情',
        'key_col': 'SP单号',          # C列 - 匹配键
        'cols_map': {
            'SP单号': 'SP单号',        # C列
            '创建时间': '创建时间',    # K列(9)
            '建单人': '建单人',        # D列(2)
            '状态': '状态',            # F列(4)
            'FBA号': 'FBA号',          # X列(22)
            '数量': '数量',            # 从透视表
            '收件仓库': '收件仓库',    # W列(21)
            '系统重量': '系统重量',    # 从透视表
        }
    },
}

# 存储导入的领星数据（内存中）
_lx_data_store = {'fhd': [], 'fhzx': [], 'bhd': [], 'bhzx': [], 'spcd': [], 'fhd_pivot': {}, 'bhd_pivot': {}, 'spcd_pivot': {}, 'bhd_qty': {}, 'fhd_qty': {}}


def _parse_excel_records(file_path, header_row=0, sheet_name=None):
    """解析Excel文件为记录列表"""
    df = pd.read_excel(file_path, header=header_row, sheet_name=sheet_name if sheet_name else 0)
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how='all')
    records = []
    for _, row in df.iterrows():
        rec = {}
        for col in df.columns:
            val = row.get(col, '')
            if pd.isna(val):
                val = ''
            elif isinstance(val, pd.Timestamp):
                val = val.strftime('%Y-%m-%d %H:%M:%S') if not pd.isna(val) else ''
            elif isinstance(val, float) and val == int(val):
                val = str(int(val))
            else:
                val = str(val)
            rec[col] = val
        if any(v.strip() for v in rec.values()):
            records.append(rec)
    return records


@app.route('/api/lxdata/import', methods=['POST'])
def api_lxdata_import():
    """导入领星数据（一个文件包含详情+装箱信息）"""
    if 'file' not in request.files:
        return jsonify({'success': False, 'error': '未选择文件'})
    f = request.files['file']
    dtype = request.form.get('type', '')
    if dtype not in ['fhd', 'bhd', 'spcd']:
        return jsonify({'success': False, 'error': '未知导入类型'})

    save_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), f'lxdata_{dtype}_{int(time.time())}.xlsx')
    f.save(save_path)
    try:
        count = 0
        if dtype == 'fhd':
            # 发货单：读取"发货单详情"(header=0)和"装箱信息"(header=0)
            _lx_data_store['fhd'] = _parse_excel_records(save_path, header_row=0)
            count += len(_lx_data_store['fhd'])
            # 尝试读取装箱信息工作表
            try:
                xls = pd.ExcelFile(save_path)
                if '装箱信息' in xls.sheet_names:
                    _lx_data_store['fhzx'] = _parse_excel_records(save_path, sheet_name='装箱信息', header_row=0)
                    count += len(_lx_data_store['fhzx'])
                # 读取Sheet1：发货单号 -> 发货量
                if 'Sheet1' in xls.sheet_names:
                    df_p = pd.read_excel(save_path, sheet_name='Sheet1', header=2)
                    df_p.columns = [str(c).strip() for c in df_p.columns]
                    qty_map = {}
                    for _, row in df_p.iterrows():
                        no = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
                        qty = str(row.iloc[1]).strip() if len(row) > 1 and pd.notna(row.iloc[1]) else ''
                        if no and no != '总计' and qty:
                            qty_map[no] = qty
                    _lx_data_store['fhd_qty'] = qty_map
                # 读取Sheet2：发货单号 -> 总重量
                if 'Sheet2' in xls.sheet_names:
                    df_p2 = pd.read_excel(save_path, sheet_name='Sheet2', header=2)
                    df_p2.columns = [str(c).strip() for c in df_p2.columns]
                    pivot = {}
                    for _, row in df_p2.iterrows():
                        no = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
                        wt = str(row.iloc[1]).strip() if len(row) > 1 and pd.notna(row.iloc[1]) else ''
                        if no and no != '总计' and wt:
                            pivot[no] = wt
                    _lx_data_store['fhd_pivot'] = pivot
            except:
                pass
        elif dtype == 'bhd':
            # 备货单：读取"备货单详情"(header=0)和"装箱信息"(header=0)
            _lx_data_store['bhd'] = _parse_excel_records(save_path, header_row=0)
            count += len(_lx_data_store['bhd'])
            try:
                xls = pd.ExcelFile(save_path)
                if '装箱信息' in xls.sheet_names:
                    _lx_data_store['bhzx'] = _parse_excel_records(save_path, sheet_name='装箱信息', header_row=0)
                    count += len(_lx_data_store['bhzx'])
                # 读取Sheet2：备货单号 -> 系统备货数量
                if 'Sheet2' in xls.sheet_names:
                    df_q = pd.read_excel(save_path, sheet_name='Sheet2', header=2)
                    df_q.columns = [str(c).strip() for c in df_q.columns]
                    qty_map = {}
                    for _, row in df_q.iterrows():
                        no = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
                        qty = str(row.iloc[1]).strip() if len(row) > 1 and pd.notna(row.iloc[1]) else ''
                        if no and no != '总计' and qty:
                            qty_map[no] = qty
                    _lx_data_store['bhd_qty'] = qty_map
                # 读取Sheet1：备货单号 -> 总重量
                if 'Sheet1' in xls.sheet_names:
                    df_p = pd.read_excel(save_path, sheet_name='Sheet1', header=2)
                    df_p.columns = [str(c).strip() for c in df_p.columns]
                    pivot = {}
                    for _, row in df_p.iterrows():
                        no = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
                        wt = str(row.iloc[1]).strip() if len(row) > 1 and pd.notna(row.iloc[1]) else ''
                        if no and no != '总计' and wt:
                            pivot[no] = wt
                    _lx_data_store['bhd_pivot'] = pivot
            except:
                pass
        elif dtype == 'spcd':
            # SP长单：读取"发货单详情"(header=0)
            _lx_data_store['spcd'] = _parse_excel_records(save_path, header_row=0)
            count += len(_lx_data_store['spcd'])
            try:
                xls = pd.ExcelFile(save_path)
                # 读取透视表(Sheet1)：发货单号 -> 发货量 + 总毛重
                if 'Sheet1' in xls.sheet_names:
                    df_p = pd.read_excel(save_path, sheet_name='Sheet1', header=2)
                    df_p.columns = [str(c).strip() for c in df_p.columns]
                    pivot = {}
                    for _, row in df_p.iterrows():
                        no = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
                        qty = str(row.iloc[1]).strip() if len(row) > 1 and pd.notna(row.iloc[1]) else ''
                        wt = str(row.iloc[2]).strip() if len(row) > 2 and pd.notna(row.iloc[2]) else ''
                        if no and no != '总计':
                            pivot[no] = {'发货量': qty, '总毛重': wt}
                    _lx_data_store['spcd_pivot'] = pivot
            except:
                pass

        config = LX_DATA_CONFIG.get(dtype, {})
        name = config.get('name', dtype)
        return jsonify({
            'success': True,
            'message': f'{name}导入成功，共{count}条',
            'count': count,
            'type': dtype
        })
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})


@app.route('/template/lx_fhd')
def template_lx_fhd():
    from openpyxl import Workbook
    wb = Workbook()
    # 子表1: 发货单详情
    ws1 = wb.active
    ws1.title = '发货单详情'
    ws1.append(['发货单号','发货单号','发货仓库（单据）','发货方','工厂直发','物流中心编码','创建人','创建时间','计划发货时间','发货人','发货时间','实际发货时间','负责人','备注(单据)','发货单状态','打印状态','运输方式','物流商','物流渠道','总毛重','总净重','货件单号','发货量'])
    ws1.append(['SP260408014','SP260408014','深圳科创仓','否','HEA2','蔡丽情','2026-04-08 16:03:45','2026-04-08','蔡丽情','待发货','已打印','海派','94.61','0','FBA19B6VY5B5','210'])
    # 子表2: 装箱信息
    ws2 = wb.create_sheet('装箱信息')
    ws2.append(['发货单号','发货单号','装箱方式','总箱数','总重量(kg)','总体积（m³）','总体积重（kg）','货件单号','发货计划','店铺','国家','MSKU','FNSKU','品名','SKU','第三方仓产品名','第三方仓产品编码','发货数量','箱子','单箱数量','箱数','箱子毛重（kg）','箱子长度（cm）','箱子宽度（cm）','箱子高度（cm）','CBM（m³）-箱子','总重量（kg）-箱子','总体积（m³）-箱子','总体积重（kg）-箱子','箱号'])
    ws2.append(['SP260408014','SP260408014','每箱一款SKU','7','102.97','0.49','0','FBA19B6VY5B5','R260408006','锚楚-郁金香-US','美国','NV02XCX-US-YJX','X004ZHWCE7','品名','NV02XCXXXX','210','1-7','30','7','14.71','39','39','46','0.07','102.97','0.49','-','-'])
    # 子表3: 发货量汇总
    ws3 = wb.create_sheet('Sheet1')
    ws3.append(['发货单号','求和项:发货量'])
    ws3.append(['SP260408014','210'])
    # 子表4: 总重量汇总
    ws4 = wb.create_sheet('Sheet2')
    ws4.append(['发货单号','求和项:总重量(kg)'])
    ws4.append(['SP260408014','102.97'])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name='发货单详情和装箱信息导入模板.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/template/lx_bhd')
def template_lx_bhd():
    from openpyxl import Workbook
    wb = Workbook()
    # 子表1: 备货单详情
    ws1 = wb.active
    ws1.title = '备货单详情'
    ws1.append(['备货单号','备货单号','单据状态','创建时间','创建人','审批时间','审批人','发货时间','发货人','收货时间','收货人','发货仓库（单据）','收货仓库','工厂直发','运输方式','物流方式','分摊方式','实际发货时间','实际到货时间','预计到货时间','单据备注','打印状态','系统备货数量','装箱数','收货数量'])
    ws1.append(['OWS260403004','OWS260403004','待收货','2026-04-03 14:10:53','张艳丽','2026-04-03 14:52:20','李梅','2026-04-08 16:01:30','安婷容','','深圳科创仓','美国TKFBT--雪兔-FC16_ORD3','否','海派','美森正班(CLX)/6000','计费重','2026-04-08','','2026-05-08','','未打印','72','72','0'])
    # 子表2: 装箱信息
    ws2 = wb.create_sheet('装箱信息')
    ws2.append(['备货单号','备货单号','装箱方式','总箱数','总重量(kg)','总体积（m³）','总体积重（kg）','店铺','国家','FNSKU','品名','SKU','第三方仓产品名','第三方仓产品编码','备货数量','箱子','单箱数量','箱数','箱子毛重（kg）','箱子长度（cm）','箱子宽度（cm）','箱子高度（cm）','CBM（m³）-箱子','总重量（kg）-箱子','总体积（m³）-箱子','总体积重（kg）-箱子'])
    ws2.append(['OWS260403004','OWS260403004','每箱1款SKU','6','78','0.34','57.27','雪兔太原tiktok-LAMTTO','US','标配AHD','RC30XBXDXX','72','1-6','12','6','13','50.5','40.5','28','0.06','78','0.34','57.27'])
    # 子表3: 总重量汇总
    ws3 = wb.create_sheet('Sheet1')
    ws3.append(['备货单号','求和项:总重量(kg)'])
    ws3.append(['OWS260403004','78'])
    # 子表4: 系统备货数量
    ws4 = wb.create_sheet('Sheet2')
    ws4.append(['备货单号','求和项:系统备货数量'])
    ws4.append(['OWS260403004','72'])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name='备货单详情和装箱信息导入模板.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/template/lx_spcd')
def template_lx_spcd():
    from openpyxl import Workbook
    wb = Workbook()
    # 子表1: 发货单详情
    ws1 = wb.active
    ws1.title = '发货单详情'
    ws1.append(['发货单号','发货单号','创建人','发货人','发货单状态','发货时间','物流商','物流渠道','发货仓库','创建时间','到货时间','备注(单据)','分摊方式','开船时间','预计到港时间','实际发货时间','物流中心编码','实际妥投时间','订单物流状态','平台','国家','店铺','货件单号','MSKU','商品条码','品名','SKU','单箱数量','箱数','箱规'])
    ws1.append(['SP202601290011628','SP202601290011628','曾瑜','安婷容','已发货','2026-01-30 18:58','深圳市仲达供应链有限公司','国内-美国盐田普船卡派','深圳科创仓','2026-01-29 18:26','2026-01-29','海卡，时效25-35天','按计费重','2026-02-28','LAX2T','Walmart','美国','沃尔玛-美瑞欧-US','5643523WFA','SC17AXXUS/MRO-US','00712109874597','标配500GB','SC17AXXUS','3','1','39.00x33.50x54.50'])
    # 子表2: 发货量/总毛重汇总
    ws2 = wb.create_sheet('Sheet1')
    ws2.append(['发货单号','求和项:发货量','求和项:总毛重'])
    ws2.append(['SP202601290011628','100','30.0'])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name='SP长单详情导入模板.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/template/order_import')
def template_order_import():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = '导入订单信息模板'
    headers = ['月份','分类','状态','判断','快递单','出库日期','创建时间','建单人','领星单号','FBA号','国家','地区分类','箱数','数量','收件仓库','运输方式','运输方式分类','物流商','签收状态','已运输天数参考列','FBA签收时间','签收日期辅助列','备注','最新货物状态','物流单号','预估时效(天)','预估到达日期','签收时效(天)','是否按预估时效到达','总毛重','仓库称重','收费重量','承运单价/kg','预计单价/kg','附加费','预估运费/RMB','实际运费/RMB 25']
    ws.append(headers)
    ws.append(['','','','','SP251231024','','','','','','美国','','7','','美森海派','','鸿捷','已签收','','','1-8已签收','1ZA6D6320428301913','','','','','','','','','','','',''])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name='导入订单信息模板.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/template/carrier_zd')
def template_carrier_zd():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = '物流单号明细'
    ws.append(['客户运单号', '扩展单号', '物流单号'])
    ws.append(['OWS260104001', 'OWS260104001', '1Z80957A0306074113'])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name='仲达物流单号明细模板.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/template/carrier_jfq')
def template_carrier_jfq():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = '物流单号明细'
    ws.append(['客户运单号', '扩展单号', '物流单号'])
    ws.append(['OWS251225004', '', '15505471285431'])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name='金飞旗物流单号明细模板.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/template/carrier_nc')
def template_carrier_nc():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = '物流单号明细'
    ws.append(['客户运单号', '扩展单号', '物流单号'])
    ws.append(['OWS260106001', 'OWS260106001', '1ZHF34022004262122'])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name='奈川物流单号明细模板.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

# 生成批量导入订单模板
@app.route('/template/batch_order')
def template_batch_order():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = '批量导入订单'
    ws.append(['领星单号', '月份', '分类', '状态', '快递单', '出库日期', '建单人', 'FBA号', '国家', '地区分类', '箱数', '数量', '收件仓库', '运输方式', '运输方式分类', '物流商', '签收状态', '备注', '总毛重'])
    # 示例行
    ws.append(['OWS260403004', '2026-04', '发货单', '已发货', '', '', '', '', '', '', '', '', '', '', '', '', '', '', ''])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name='批量导入订单模板.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

# 生成钉盘导入模板
@app.route('/template/dingpan')
def template_dingpan():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = '钉盘数据'
    headers = ['日期','领星单号','运单号','运单号.1','国家','渠道','仓库代码','物流商','是否已打印','是否已发货','出库日期','总箱数','是否带电','是否报关','备注1','备注2','重量KG','是否单独报价','是否申请索赔','索赔结果','装箱','装箱3','装箱4']
    ws.append(headers)
    ws.append(['2026-01-04','SP251231024','SP251231024','','美国','UPS红单','HLI2','鸿捷','是','是','2026-01-04','3','否','否','','','24.5','否','否','','','',''])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name='导入钉盘数据模板.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

# 生成批量导入领星单号模板
@app.route('/template/lx_batch')
def template_lx_batch():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = '批量导入领星单号'
    ws.append(['领星单号'])
    ws.append(['OWS260403004'])
    ws.append(['SP260401013'])
    ws.append(['OWS241226002'])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name='批量导入领星单号模板.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


# ========== 批量导入领星单号API ==========
@app.route('/api/lxno/batch_import', methods=['POST'])
def api_lxno_batch_import():
    """批量导入领星单号，自动匹配钉盘数据并添加为订单"""
    if 'file' not in request.files:
        return jsonify({'success': False, 'error': '未选择文件'})
    f = request.files['file']
    save_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), f'lx_batch_{int(time.time())}.xlsx')
    f.save(save_path)
    try:
        df = pd.read_excel(save_path, header=0)
        df.columns = [str(c).strip() for c in df.columns]
        df = df.dropna(how='all')

        # 加载钉盘数据
        dingpan_records, _ = _load_dingpan_data()
        dp_map = {}
        if dingpan_records:
            for dp in dingpan_records:
                lx = str(dp.get('领星单号', '')).strip()
                if lx:
                    dp_map[lx] = dp

        added = 0
        skipped = 0
        d = app.config.get('DATA', {})
        orders = d.get('orders', [])

        for _, row in df.iterrows():
            lx_no = str(row.get('领星单号', '')).strip()
            if not lx_no or lx_no == 'nan':
                skipped += 1
                continue

            # 判断分类
            category = '发货单'
            if lx_no.startswith('OW'):
                category = '备货单'
            elif len(lx_no) == 17:
                category = '长单'

            # 从钉盘匹配
            dp = dp_map.get(lx_no, {})
            ysmc = str(dp.get('渠道', '')).strip()

            # 运输方式分类
            ysmcCat = '快递'
            if '海' in ysmc: ysmcCat = '海运'
            elif '空' in ysmc: ysmcCat = '空运'
            elif '铁' in ysmc: ysmcCat = '铁路'
            elif '卡航' in ysmc: ysmcCat = '卡航'

            # 预估时效
            estDays = 10
            if 'DHL' in ysmc or 'UPS红单' in ysmc: estDays = 7
            elif ysmcCat == '空运': estDays = 15
            elif ysmcCat == '海运': estDays = 35
            elif ysmcCat == '铁路': estDays = 25
            elif ysmcCat == '卡航': estDays = 20

            out_date = str(dp.get('出库日期', '')).strip()
            if out_date and len(out_date) > 10:
                out_date = out_date[:10]

            estArrival = ''
            if out_date and estDays > 0:
                try:
                    dt = pd.to_datetime(out_date) + pd.Timedelta(days=estDays)
                    estArrival = dt.strftime('%Y-%m-%d')
                except:
                    pass

            # 提取月份
            month = ''
            if out_date and len(out_date) >= 7:
                month = out_date[:7]

            new_rec = {
                '序号': '', '月份': month, '分类': category,
                '状态': '', '快递单': str(dp.get('运单号.1', '')).strip(),
                '出库日期': out_date, '创建时间': '',
                '建单人': str(dp.get('建单人', '')).strip(),
                '领星单号': lx_no, 'FBA号': str(dp.get('FBA号', '')).strip(),
                '国家': str(dp.get('国家', '')).strip(),
                '地区分类': '', '箱数': str(dp.get('总箱数', '')).strip(),
                '数量': str(dp.get('数量', '')).strip(),
                '收件仓库': str(dp.get('收件仓库', '')).strip(),
                '运输方式': ysmc, '运输方式分类': ysmcCat,
                '物流商': str(dp.get('物流商', '')).strip(),
                '签收状态': '', '最新货物状态': '',
                '物流单号': str(dp.get('运单号.1', '')).strip(),
                'FBA签收时间': '', '预估时效(天)': estDays,
                '预估到达日期': estArrival, '签收时效(天)': '',
                '是否按预估时效到达': '', '备注': '',
                '总毛重': str(dp.get('总毛重', '')).strip(),
                '_isNew': True, '_tracking_list': []
            }
            orders.insert(0, new_rec)
            added += 1

        msg = f'成功导入{added}条订单'
        if skipped > 0:
            msg += f'，跳过{skipped}条无效数据'
        return jsonify({'success': True, 'message': msg, 'count': added})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})


@app.route('/api/lxdata/lookup/<lx_no>')
def api_lxdata_lookup(lx_no):
    """根据领星单号查询所有领星数据（模拟VLOOKUP）"""
    lx_no = lx_no.strip()
    category = '发货单'
    if lx_no.startswith('OW'):
        category = '备货单'
    elif len(lx_no) == 17:
        category = '长单'

    result = {'category': category}

    if category == '备货单':
        # 从备货单详情匹配（列名：备货单号, 单据状态, 创建时间, 创建人, 收货仓库）
        for r in _lx_data_store.get('bhd', []):
            if str(r.get('备货单号', '')).strip() == lx_no:
                result['创建时间'] = r.get('创建时间', '')
                result['建单人'] = r.get('创建人', '')
                result['状态'] = r.get('单据状态', '')
                result['收件仓库'] = r.get('收货仓库', '')
                break
        # 从备货单装箱信息匹配数量（总箱数D列）和重量（总重量E列）
        for r in _lx_data_store.get('bhzx', []):
            if str(r.get('备货单号', '')).strip() == lx_no:
                result['数量'] = r.get('备货数量', '') or ''
                break
        # 从透视表匹配总毛重
        pivot = _lx_data_store.get('bhd_pivot', {})
        if lx_no in pivot:
            result['总毛重'] = pivot[lx_no]
    elif category == '发货单':
        # 从发货单详情匹配（列名：发货单号, 创建人, 创建时间, 发货单状态）
        for r in _lx_data_store.get('fhd', []):
            if str(r.get('发货单号', '')).strip() == lx_no:
                result['创建时间'] = r.get('创建时间', '')
                result['建单人'] = r.get('创建人', '')
                result['状态'] = r.get('发货单状态', '')
                break
        # 从发货单装箱信息匹配FBA号（货件单号H列）和收件仓库
        for r in _lx_data_store.get('fhzx', []):
            if str(r.get('发货单号', '')).strip() == lx_no:
                result['FBA号'] = r.get('货件单号', '') or ''
                break
        # 从透视表匹配总毛重
        pivot = _lx_data_store.get('fhd_pivot', {})
        if lx_no in pivot:
            result['总毛重'] = pivot[lx_no]
    elif category == '长单':
        # 从SP长单详情匹配（列名：发货单号C列, 创建人D列, 创建时间K列, 发货单状态F列）
        for r in _lx_data_store.get('spcd', []):
            # SP长单可能有两列发货单号（B和C），都检查
            no1 = str(r.get('发货单号', '')).strip()
            # 也检查第二列（可能叫"发货单号.1"或重复名）
            no2 = str(r.get(list(r.keys())[2], '')).strip() if len(r.keys()) > 2 else ''
            if no1 == lx_no or no2 == lx_no:
                result['创建时间'] = r.get('创建时间', '')
                result['建单人'] = r.get('创建人', '')
                result['状态'] = r.get('发货单状态', '')
                break
        # 从透视表匹配发货量和总毛重
        pivot = _lx_data_store.get('spcd_pivot', {})
        if lx_no in pivot:
            result['数量'] = pivot[lx_no].get('发货量', '')
            result['总毛重'] = pivot[lx_no].get('总毛重', '')

    return jsonify({'success': True, 'data': result})


@app.route('/api/import', methods=['POST'])
def api_import():
    if 'file' not in request.files:
        return jsonify({'success': False, 'error': '未选择文件'})
    f = request.files['file']
    if not f.filename:
        return jsonify({'success': False, 'error': '文件名为空'})
    import_type = request.form.get('type', 'outbound')
    fname = f"import_{import_type}_{int(time.time())}.xlsx"
    save_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), fname)
    f.save(save_path)
    try:
        if import_type == 'outbound':
            df = pd.read_excel(save_path, header=1)
            df.columns = [str(c).strip() for c in df.columns]
            records = []
            for _, row in df.iterrows():
                rec = {}
                for col in df.columns:
                    val = row.get(col, '')
                    if pd.isna(val): val = ''
                    elif isinstance(val, pd.Timestamp): val = val.strftime('%Y-%m-%d') if not pd.isna(val) else ''
                    else: val = str(val)
                    rec[col] = val
                records.append(rec)
            app.config['DATA']['imported_outbound'] = records
            return jsonify({'success': True, 'message': f'出库登记表导入成功，共 {len(records)} 条，已更新到系统', 'count': len(records), 'type': 'outbound', 'records': records})
        elif import_type == 'tracking':
            df = pd.read_excel(save_path, header=0)
            df.columns = [str(c).strip() for c in df.columns]
            records = []
            for _, row in df.iterrows():
                rec = {}
                for col in df.columns:
                    val = row.get(col, '')
                    if pd.isna(val): val = ''
                    elif isinstance(val, pd.Timestamp): val = val.strftime('%Y-%m-%d %H:%M:%S') if not pd.isna(val) else ''
                    else: val = str(val)
                    rec[col] = val
                records.append(rec)
            app.config['DATA']['imported_tracking'] = records
            return jsonify({'success': True, 'message': f'轨迹信息导入成功，共 {len(records)} 条，已更新到系统', 'count': len(records), 'type': 'tracking', 'records': records})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})
    return jsonify({'success': False, 'error': '未知导入类型'})


@app.route('/api/dingpan/import', methods=['POST'])
def api_dingpan_import():
    """导入钉盘Excel数据（2026年工作表）"""
    if 'file' not in request.files:
        return jsonify({'success': False, 'error': '未选择文件'})
    f = request.files['file']
    if not f.filename:
        return jsonify({'success': False, 'error': '文件名为空'})
    fname = f"dingpan_{int(time.time())}.xlsx"
    save_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), fname)
    f.save(save_path)
    # 同时保存为预置数据文件，下次启动自动加载
    dp_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'dingpan_data.xlsx')
    f.save(dp_path)
    try:
        # 尝试读取"2026年"工作表，如果没有则读取第一个工作表
        xls = pd.ExcelFile(save_path)
        sheet_name = None
        for name in xls.sheet_names:
            if '2026' in str(name):
                sheet_name = name
                break
        if sheet_name is None:
            sheet_name = xls.sheet_names[0] if xls.sheet_names else 0

        df = pd.read_excel(save_path, sheet_name=sheet_name, header=0)
        df.columns = [str(c).strip() for c in df.columns]

        # 清理数据：去除全空行
        df = df.dropna(how='all')

        records = []
        for _, row in df.iterrows():
            rec = {}
            for col in df.columns:
                val = row.get(col, '')
                if pd.isna(val):
                    val = ''
                elif isinstance(val, pd.Timestamp):
                    val = val.strftime('%Y-%m-%d') if not pd.isna(val) else ''
                elif isinstance(val, float) and val == int(val):
                    val = str(int(val))
                else:
                    val = str(val)
                rec[col] = val
            # 跳过完全空的行
            if any(v.strip() for v in rec.values()):
                records.append(rec)

        update_time = time.strftime('%Y-%m-%d %H:%M:%S')
        app.config['DATA']['dingpan'] = records
        app.config['DATA']['dingpan_update'] = update_time
        # 同时保存为JSON文件，下次启动更快加载
        json_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'dingpan_data.json')
        with open(json_path, 'w', encoding='utf-8') as fp:
            json.dump(records, fp, ensure_ascii=False)

        # 自动匹配：按领星单号把钉盘运单号填入订单的快递单列
        dp_map = {}
        for rec in records:
            lx = str(rec.get('领星单号', '')).strip()
            if lx and lx != 'nan':
                dp_map[lx] = rec

        orders = app.config['DATA'].get('orders', [])
        dp_matched = 0
        for order in orders:
            lx_no = str(order.get('领星单号', '')).strip()
            if not lx_no or lx_no == 'nan':
                continue
            if lx_no in dp_map:
                dp = dp_map[lx_no]
                # 快递单 ← 运单号.1（后面一列运单号）
                yd_no = str(dp.get('运单号.1', '')).strip()
                if yd_no and yd_no != 'nan':
                    order['快递单'] = yd_no
                # 出库日期
                out_date = str(dp.get('出库日期', '')).strip()
                if out_date and out_date != 'nan' and len(out_date) >= 10:
                    order['出库日期'] = out_date[:10]
                # 国家
                country = str(dp.get('国家', '')).strip()
                if country and country != 'nan':
                    order['国家'] = country
                # 渠道 → 运输方式
                channel = str(dp.get('渠道', '')).strip()
                if channel and channel != 'nan':
                    order['运输方式'] = channel
                # 物流商
                logistics = str(dp.get('物流商', '')).strip()
                if logistics and logistics != 'nan':
                    order['物流商'] = logistics
                # 总箱数
                boxes = str(dp.get('总箱数', '')).strip()
                if boxes and boxes != 'nan':
                    order['箱数'] = boxes
                # 仓库代码 → 收件仓库
                warehouse = str(dp.get('仓库代码', '')).strip()
                if warehouse and warehouse != 'nan':
                    order['收件仓库'] = warehouse
                dp_matched += 1

        return jsonify({
            'success': True,
            'message': f'钉盘数据导入成功，共 {len(records)} 条（工作表: {sheet_name}），匹配更新 {dp_matched} 条订单',
            'count': len(records),
            'update_time': update_time,
            'records': records
        })
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})


@app.route('/lingxing')
def lingxing():
    return redirect(LINGXING_URL)


@app.route('/api/zd/routes/<waybill_no>')
def api_zd_routes(waybill_no):
    """根据快递单号获取仲达路由信息"""
    try:
        routes = zd_get_routes(waybill_no)
        if routes:
            return jsonify({
                'success': True,
                'waybill_no': waybill_no,
                'routes': routes
            })
        else:
            return jsonify({
                'success': False,
                'error': '未查询到仲达路由信息',
                'waybill_no': waybill_no,
                'routes': []
            })
    except Exception as e:
        print(f"[仲达] API异常: {e}")
        return jsonify({
            'success': False,
            'error': f'查询仲达系统出错: {str(e)[:100]}',
            'waybill_no': waybill_no,
            'routes': []
        })


@app.route('/api/zd/search')
def api_zd_search():
    """搜索仲达运单"""
    keyword = request.args.get('keyword', '')
    routes = zd_get_routes(keyword)
    return jsonify({
        'success': len(routes) > 0,
        'routes': routes
    })


@app.route('/api/zd/sync_all')
def api_zd_sync_all():
    """同步所有仲达运单的最后路由"""
    # 获取所有ZD物流商的快递单号
    d = app.config.get('DATA', {})
    orders = d.get('orders', [])
    zd_tracking_nos = []
    for order in orders:
        carrier = identify_carrier(order.get('快递单', '') or order.get('物流单号', ''))[0]
        if carrier == 'ZD':
            wb = order.get('快递单', '') or order.get('物流单号', '')
            if wb and wb not in zd_tracking_nos:
                zd_tracking_nos.append(wb)

    if not zd_tracking_nos:
        return jsonify({'success': False, 'error': '未找到ZD物流商的快递单号'})

    synced = []
    for wb_no in zd_tracking_nos[:20]:  # 最多同步20条
        routes = zd_get_routes(wb_no)
        last_route = ''
        if routes:
            last = routes[0] if isinstance(routes, list) else routes
            if isinstance(last, dict):
                last_route = last.get('routeInfo', '')
        synced.append({
            'waybill_no': wb_no,
            'last_route': last_route,
            'routes': routes
        })

    return jsonify({'success': True, 'count': len(synced), 'data': synced})


# ========== 启动 ==========

if __name__ == '__main__':
    app.config['DATA'] = load_data()
    print("\n" + "=" * 50)
    print("  物流追踪查询系统 v3 已启动!")
    print("  请在浏览器中打开: http://localhost:5000")
    print("  按 Ctrl+C 停止服务")
    print("=" * 50 + "\n")
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False, threaded=True)
