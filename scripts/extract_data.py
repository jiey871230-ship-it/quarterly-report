"""
从已生成的 Excel 报表提取结构化数据到 extracted_data.json。

独立脚本，无 Databank 项目依赖。

用法:
    python3 extract_data.py --excel-dir ~/Desktop/Databank/output --output ~/Desktop/quarterly-report/
    python3 extract_data.py  # 默认 excel-dir=~/Desktop/Databank/output, output=.
"""
import argparse
import json
import logging
import sys
from pathlib import Path

import openpyxl

logger = logging.getLogger(__name__)


def setup_logging(level=logging.INFO):
    logging.basicConfig(
        level=level,
        format="%(message)s",
        stream=sys.stderr,
    )


def _cell_val(cell):
    if cell is None:
        return None
    v = cell.value
    return v


def _int_or_val(v):
    if v is None:
        return 0
    if isinstance(v, (int, float)):
        return int(v)
    try:
        return int(str(v).replace(',', ''))
    except ValueError:
        return v


def _read_sheet(wb, sheet_name):
    if sheet_name not in wb.sheetnames:
        logger.warning("Sheet '%s' not found", sheet_name)
        return []
    ws = wb[sheet_name]
    rows = []
    for row in ws.iter_rows(values_only=True):
        rows.append(list(row))
    return rows


def _header_map(row):
    return {str(c): i for i, c in enumerate(row) if c}


# ─── 周期辅助函数 ─────────────────────────────────────────────

_QUARTER_MAP = {(1, 3): 'Q1', (4, 6): 'Q2', (7, 9): 'Q3', (10, 12): 'Q4'}


def _period_months(start: int, end: int) -> range:
    return range(start, end + 1)


def _period_label(start: int, end: int) -> str:
    return _QUARTER_MAP.get((start, end), f'{start}-{end}月')


def _quarter_col(year: int, start: int, end: int):
    q = _QUARTER_MAP.get((start, end))
    return f'{year}{q}' if q else None


def _task_sheet_names(start: int, end: int) -> list:
    sheets = []
    for (qs, qe), qname in _QUARTER_MAP.items():
        if start <= qe and end >= qs:
            sheets.append(f'{qname}完成率')
    return sheets


def _detect_monthly_cols(hdr):
    """从表头中检测月度份额列（如 '1月', '2月'），返回 {col_name: month_num}"""
    result = {}
    for c in hdr:
        if not c:
            continue
        s = str(c).strip()
        if s.endswith('月') and len(s) <= 3:
            try:
                m = int(s[:-1])
                if 1 <= m <= 12:
                    result[s] = m
            except ValueError:
                pass
    return result


# ─── 容量报表 ───────────────────────────────────────────────

def extract_cap_yoy(wb):
    rows = _read_sheet(wb, '燃油容量走势（同比）')
    if not rows:
        return {}
    hdr = rows[0]
    result = {}
    for row in rows[1:]:
        name = str(row[0]) if row[0] else None
        if not name:
            continue
        idx = _header_map(hdr)
        d = {}
        for m in range(1, 13):
            k26 = f'26年{m}月'
            k25 = f'25年{m}月'
            kyoy = f'{m}月同比'
            if k26 in idx:
                d[f'26_{m}'] = _int_or_val(row[idx[k26]])
            if k25 in idx:
                d[f'25_{m}'] = _int_or_val(row[idx[k25]])
            if kyoy in idx:
                d[f'{m}yoy'] = row[idx[kyoy]]
        if '26年合计' in idx:
            d['26_total'] = _int_or_val(row[idx['26年合计']])
        if '25年合计' in idx:
            d['25_total'] = _int_or_val(row[idx['25年合计']])
        if '同比' in idx:
            d['yoy'] = row[idx['同比']]
        result[name] = d
    return result


def extract_cap_dealer(wb, start_month=1, end_month=3):
    rows = _read_sheet(wb, '燃油容量走势（经销商）')
    if not rows:
        return {}
    hdr = rows[0]
    idx = _header_map(hdr)
    result = {}
    months = _period_months(start_month, end_month)
    for row in rows[1:]:
        name = str(row[0]) if row[0] else None
        if not name:
            continue
        d = {}
        for m in range(1, 13):
            for prefix in ('25', '26'):
                k = f'{prefix}年{m}月'
                if k in idx:
                    d[f'{prefix}_{m}'] = _int_or_val(row[idx[k]])
        for prefix in ('25', '26'):
            k = f'{prefix}年合计'
            if k in idx:
                d[f'{prefix}_total'] = _int_or_val(row[idx[k]])
        d['25_q1'] = sum(d.get(f'25_{m}', 0) for m in range(1, 4))
        d['26_q1'] = sum(d.get(f'26_{m}', 0) for m in range(1, 4))
        d['25_period'] = sum(d.get(f'25_{m}', 0) for m in months)
        d['26_period'] = sum(d.get(f'26_{m}', 0) for m in months)
        result[name] = d
    return result


def extract_nev(wb):
    rows = _read_sheet(wb, '新能源渗透率')
    if not rows:
        return {}
    hdr = rows[0]
    idx = _header_map(hdr)
    result = {}
    for row in rows[1:]:
        name = str(row[0]) if row[0] else None
        if not name:
            continue
        d = {}
        for m in range(1, 13):
            for prefix in ('25', '26'):
                k = f'{prefix}年{m}月'
                if k in idx:
                    d[f'{prefix}_{m}'] = row[idx[k]]
        result[name] = d
    return result


# ─── 份额报表 ───────────────────────────────────────────────

def _extract_share_table(wb, sheet_name):
    rows = _read_sheet(wb, sheet_name)
    if not rows:
        return {}
    hdr = rows[0]
    idx = _header_map(hdr)
    periods = [c for c in hdr if c and ('Q' in str(c) or '年合计' in str(c))]
    monthly_cols = _detect_monthly_cols(hdr)
    result = {}
    for row in rows[1:]:
        label = str(row[0]) if row[0] else None
        if not label:
            continue
        d = {}
        for p in periods:
            if p in idx:
                d[str(p)] = row[idx[p]]
        for col_name, m in monthly_cols.items():
            if col_name in idx:
                d[f'_{m}月'] = row[idx[col_name]]
        result[label] = d
    return result


def extract_brand_share(wb):
    return _extract_share_table(wb, '燃油份额（品牌）')


def extract_dealer_share(wb):
    return _extract_share_table(wb, '燃油份额（代理商）')


def extract_price_share(wb):
    rows = _read_sheet(wb, '燃油份额（价格段）')
    if not rows:
        return {}
    hdr = rows[0]
    idx = _header_map(hdr)
    periods = ['25Q1', '25Q2', '25Q3', '25Q4', '25年合计', '26Q1', '26Q2', '26年合计']
    result = {}
    current_seg = None
    for row in rows[1:]:
        label = str(row[0]) if row[0] else None
        if not label:
            continue
        if label.startswith('【'):
            current_seg = label
            d = {}
            for p in periods:
                if p in idx:
                    d[p] = _int_or_val(row[idx[p]])
            result[current_seg] = {'total': d}
        elif current_seg:
            d = {}
            for p in periods:
                if p in idx:
                    d[p] = row[idx[p]]
            result[current_seg][label] = d
    return result


def extract_model_share(wb):
    rows = _read_sheet(wb, '燃油份额（车型）')
    if not rows:
        return {}
    hdr = rows[0]
    idx = _header_map(hdr)
    periods = ['25Q1', '25Q2', '25Q3', '25Q4', '25年合计', '26Q1', '26Q2', '26年合计']
    result = {}
    current_seg = None
    for row in rows[1:]:
        label = str(row[0]) if row[0] else None
        if not label:
            continue
        if label.startswith('【'):
            current_seg = label
            d = {}
            for p in periods:
                if p in idx:
                    d[p] = _int_or_val(row[idx[p]])
            result[current_seg] = {'total': d}
        elif current_seg:
            d = {}
            for p in periods:
                if p in idx:
                    d[p] = row[idx[p]]
            result[current_seg][label] = d
    return result


# ─── 品牌份额（分代理商） ──────────────────────────────────

def extract_brand_local(wb):
    result = {}
    for name in wb.sheetnames:
        if name == '汇总':
            continue
        rows = _read_sheet(wb, name)
        if not rows:
            continue
        hdr = rows[0]
        idx = _header_map(hdr)
        periods = [c for c in hdr if c and ('Q' in str(c) or '年合计' in str(c))]
        monthly_cols = _detect_monthly_cols(hdr)
        brands = {}
        for row in rows[1:]:
            brand = str(row[0]) if row[0] else None
            if not brand:
                continue
            d = {}
            for p in periods:
                if p in idx:
                    d[str(p)] = row[idx[p]]
            for col_name, m in monthly_cols.items():
                if col_name in idx:
                    d[f'_{m}月'] = row[idx[col_name]]
            brands[brand] = d
        result[name] = brands
    return result


# ─── 代理商价格段 ──────────────────────────────────────────

def extract_price_local(wb):
    result = {}
    for name in wb.sheetnames:
        parts = name.rsplit('-', 1)
        if len(parts) != 2:
            continue
        dealer, tier = parts
        rows = _read_sheet(wb, name)
        if not rows:
            continue
        hdr = rows[0]
        idx = _header_map(hdr)
        periods = [c for c in hdr if c and ('Q' in str(c) or '年合计' in str(c))]
        monthly_cols = _detect_monthly_cols(hdr)
        brands = {}
        for row in rows[1:]:
            brand = str(row[0]) if row[0] else None
            if not brand:
                continue
            d = {}
            for p in periods:
                if p in idx:
                    d[str(p)] = row[idx[p]]
            for col_name, m in monthly_cols.items():
                if col_name in idx:
                    d[f'_{m}月'] = row[idx[col_name]]
            brands[brand] = d
        if dealer not in result:
            result[dealer] = {}
        result[dealer][tier] = brands
    return result


# ─── 任务报表 ───────────────────────────────────────────────

def _extract_task_sheet(wb, sheet_name):
    rows = _read_sheet(wb, sheet_name)
    if not rows:
        return {}
    hdr = rows[0]
    idx = _header_map(hdr)
    result = {}
    for row in rows[1:]:
        dealer = str(row[0]) if row[0] else None
        if not dealer:
            continue
        task_col = [c for c in hdr if c and '任务' in str(c)]
        sales_col = [c for c in hdr if c and '销量' in str(c)]
        rate_col = [c for c in hdr if c and '完成率' in str(c)]
        d = {}
        if task_col and task_col[0] in idx:
            d['task'] = _int_or_val(row[idx[task_col[0]]])
        if sales_col and sales_col[0] in idx:
            d['sales'] = _int_or_val(row[idx[sales_col[0]]])
        if rate_col and rate_col[0] in idx:
            d['rate'] = row[idx[rate_col[0]]]
        result[dealer] = d
    return result


def extract_q1_task(wb):
    return _extract_task_sheet(wb, 'Q1完成率')


def extract_annual_task(wb):
    return _extract_task_sheet(wb, '年度完成率')


def extract_q2_task(wb):
    return _extract_task_sheet(wb, 'Q2完成率')


def extract_period_task(wb, start_month: int, end_month: int) -> dict:
    """提取指定周期的任务完成率。标准季度读单个 sheet，跨季度合并多个 sheet。"""
    sheets = _task_sheet_names(start_month, end_month)
    if not sheets:
        return {}
    merged = {}
    for sheet_name in sheets:
        data = _extract_task_sheet(wb, sheet_name)
        for dealer, d in data.items():
            if dealer not in merged:
                merged[dealer] = {'task': 0, 'sales': 0}
            merged[dealer]['task'] += d.get('task', 0)
            merged[dealer]['sales'] += d.get('sales', 0)
    for dealer in merged:
        t = merged[dealer]
        if t['task'] > 0:
            t['rate'] = round(t['sales'] / t['task'] * 100, 1)
        else:
            t['rate'] = 0
    return merged


# ─── 销量报表 ───────────────────────────────────────────────

def extract_summary_sales(wb):
    rows = _read_sheet(wb, '汇总')
    if not rows:
        return {}
    hdr = rows[0]
    idx = _header_map(hdr)
    by_year = {}
    total = {}
    for row in rows[1:]:
        year = str(row[idx['年份']]) if '年份' in idx else None
        dealer = str(row[idx['经销商']]) if '经销商' in idx else None
        if not year:
            continue
        d = {}
        for col in ('零售', '批售', '合计'):
            if col in idx:
                d[col] = _int_or_val(row[idx[col]])
        if dealer and dealer != 'None':
            if year not in by_year:
                by_year[year] = {}
            by_year[year][dealer] = d
        else:
            total = d
    return {
        **by_year,
        '合计': {None: total} if total else {},
        '年份': {'经销商': {'零售': '本部', '批售': '分销', '合计': '合计'}},
    }


def _extract_monthly(wb, sheet_name, fields):
    rows = _read_sheet(wb, sheet_name)
    if not rows:
        return {}
    hdr = rows[0]
    idx = _header_map(hdr)
    result = {}
    for row in rows[1:]:
        year = str(row[idx['年份']]) if '年份' in idx else None
        dealer = str(row[idx['经销商']]) if '经销商' in idx else None
        month = str(row[idx['月份']]) if '月份' in idx else None
        if not year:
            continue
        key = f"{year}_{dealer}"
        if key not in result:
            result[key] = {}
        d = {}
        for f in fields:
            if f in idx:
                d[f] = _int_or_val(row[idx[f]])
        result[key][month] = d
    return result


def extract_retail_monthly(wb):
    return _extract_monthly(wb, '零售批售', ['零售', '批售', '合计'])


def extract_channel_monthly(wb):
    return _extract_monthly(wb, '本部分销', ['本部', '分销', '合计'])


# ─── 轻卡报表 ───────────────────────────────────────────────

def _extract_monthly_capacity(rows, start_month=1, end_month=3):
    """通用月度容量提取，返回 {name: {25_1..25_12, 26_1..26_12, 25_total, 26_total, 25_q1, 26_q1, 25_period, 26_period}}"""
    if not rows:
        return {}
    hdr = rows[0]
    idx = _header_map(hdr)
    months = _period_months(start_month, end_month)
    result = {}
    for row in rows[1:]:
        name = str(row[0]) if row[0] else None
        if not name or name == '合计':
            continue
        d = {}
        for m in range(1, 13):
            for prefix in ('25', '26'):
                k = f'{prefix}年{m}月'
                if k in idx:
                    d[f'{prefix}_{m}'] = _int_or_val(row[idx[k]])
        for prefix in ('25', '26'):
            k = f'{prefix}年合计'
            if k in idx:
                d[f'{prefix}_total'] = _int_or_val(row[idx[k]])
        d['25_q1'] = sum(d.get(f'25_{m}', 0) for m in range(1, 4))
        d['26_q1'] = sum(d.get(f'26_{m}', 0) for m in range(1, 4))
        d['25_q2'] = sum(d.get(f'25_{m}', 0) for m in range(4, 7))
        d['26_q2'] = sum(d.get(f'26_{m}', 0) for m in range(4, 7))
        d['25_period'] = sum(d.get(f'25_{m}', 0) for m in months)
        d['26_period'] = sum(d.get(f'26_{m}', 0) for m in months)
        result[name] = d
    return result


def _extract_share_by_region(rows):
    """通用分区域份额提取（按【区域】分组），返回 {region: {brand: {periods...}}}"""
    if not rows:
        return {}
    hdr = rows[0]
    idx = _header_map(hdr)
    periods = [c for c in hdr if c and ('Q' in str(c) or '年合计' in str(c))]
    share = {}
    current_region = None
    for row in rows[1:]:
        label = str(row[0]) if row[0] else None
        if not label:
            continue
        if label.startswith('【'):
            current_region = label.strip('【】')
            share[current_region] = {}
        elif current_region:
            d = {}
            for p in periods:
                if p in idx:
                    d[str(p)] = row[idx[p]]
            share[current_region][label] = d
    return share


def _extract_share_by_dealer(rows):
    """通用分代理商份额提取（按【经销商】分组），返回 {dealer: {brand: {periods...}}}"""
    if not rows:
        return {}
    hdr = rows[0]
    idx = _header_map(hdr)
    periods = [c for c in hdr if c and ('Q' in str(c) or '年合计' in str(c))]
    share = {}
    current_dealer = None
    for row in rows[1:]:
        label = str(row[0]) if row[0] else None
        if not label:
            continue
        if label.startswith('【'):
            current_dealer = label.strip('【】')
            share[current_dealer] = {}
        elif current_dealer:
            d = {}
            for p in periods:
                if p in idx:
                    d[str(p)] = row[idx[p]]
            share[current_dealer][label] = d
    return share


def extract_light_truck(wb, start_month=1, end_month=3):
    """轻卡报表 → light_truck（原始 4 sheets）"""
    result = {}
    rows = _read_sheet(wb, '分省容量')
    if rows:
        result['province_capacity'] = _extract_monthly_capacity(rows, start_month, end_month)
    rows = _read_sheet(wb, '分代理商容量')
    if rows:
        result['dealer_capacity'] = _extract_monthly_capacity(rows, start_month, end_month)
    rows = _read_sheet(wb, '分省份额')
    if rows:
        result['province_share'] = _extract_share_by_region(rows)
    rows = _read_sheet(wb, '分代理商份额')
    if rows:
        result['dealer_share'] = _extract_share_by_dealer(rows)
    return result


def extract_light_truck_yoy(wb):
    """轻卡同比 sheets → light_truck_yoy"""
    result = {}
    for sheet_name, key in [
        ('分省容量同比', 'province_capacity'),
        ('分代理商容量同比', 'dealer_capacity'),
        ('分省份额同比', 'province_share'),
        ('分代理商份额同比', 'dealer_share'),
    ]:
        rows = _read_sheet(wb, sheet_name)
        if not rows:
            continue
        hdr = rows[0]
        idx = _header_map(hdr)
        # 容量同比 sheet: 名称, 26年M月, 25年M月, M月同比, ..., 26年合计, 25年合计, 同比
        # 份额同比 sheet: 名称, 25年M月..., 25Q1.., 26年M月..., 26Q1.., M月同比..., Q1同比, 同比
        is_share = '份额' in sheet_name
        if is_share:
            # 按【区域】分组
            data = {}
            current_region = None
            for row in rows[1:]:
                label = str(row[0]) if row[0] else None
                if not label:
                    continue
                if label.startswith('【'):
                    current_region = label.strip('【】')
                    data[current_region] = {}
                elif current_region:
                    d = {}
                    # 提取 25Q1, 26Q1, Q1同比, 25Q2, 26Q2, Q2同比, 25年合计, 26年合计, 同比
                    for p in ('25Q1', '26Q1', '25Q2', '26Q2', '25年合计', '26年合计'):
                        if p in idx:
                            d[p] = row[idx[p]]
                    for p in ('Q1同比', 'Q2同比', '同比'):
                        if p in idx:
                            d[p] = row[idx[p]]
                    data[current_region][label] = d
            result[key] = data
        else:
            # 容量同比：不分组，直接 {name: {26_total, 25_total, yoy, 26_q1, 25_q1, q1_yoy, ...}}
            data = {}
            for row in rows[1:]:
                name = str(row[0]) if row[0] else None
                if not name:
                    continue
                d = {}
                for m in range(1, 13):
                    for prefix in ('25', '26'):
                        k = f'{prefix}年{m}月'
                        if k in idx:
                            d[f'{prefix}_{m}'] = _int_or_val(row[idx[k]])
                    kyoy = f'{m}月同比'
                    if kyoy in idx:
                        d[f'{m}yoy'] = row[idx[kyoy]]
                for p in ('26年合计', '25年合计'):
                    if p in idx:
                        d[p.replace('年', '_')] = _int_or_val(row[idx[p]])
                if '同比' in idx:
                    d['yoy'] = row[idx['同比']]
                # Q1 = sum of months 1-3
                d['25_q1'] = sum(d.get(f'25_{m}', 0) for m in range(1, 4))
                d['26_q1'] = sum(d.get(f'26_{m}', 0) for m in range(1, 4))
                data[name] = d
            result[key] = data
    return result


def extract_light_truck_yoy_period(wb, start_month=1, end_month=3):
    """轻卡同比 sheets → light_truck_yoy，带 period 汇总"""
    result = {}
    months = _period_months(start_month, end_month)
    for sheet_name, key in [
        ('分省容量同比', 'province_capacity'),
        ('分代理商容量同比', 'dealer_capacity'),
        ('分省份额同比', 'province_share'),
        ('分代理商份额同比', 'dealer_share'),
    ]:
        rows = _read_sheet(wb, sheet_name)
        if not rows:
            continue
        hdr = rows[0]
        idx = _header_map(hdr)
        is_share = '份额' in sheet_name
        if is_share:
            data = {}
            current_region = None
            for row in rows[1:]:
                label = str(row[0]) if row[0] else None
                if not label:
                    continue
                if label.startswith('【'):
                    current_region = label.strip('【】')
                    data[current_region] = {}
                elif current_region:
                    d = {}
                    for p in ('25Q1', '26Q1', '25Q2', '26Q2', '25年合计', '26年合计'):
                        if p in idx:
                            d[p] = row[idx[p]]
                    for p in ('Q1同比', 'Q2同比', '同比'):
                        if p in idx:
                            d[p] = row[idx[p]]
                    data[current_region][label] = d
            result[key] = data
        else:
            data = {}
            for row in rows[1:]:
                name = str(row[0]) if row[0] else None
                if not name:
                    continue
                d = {}
                for m in range(1, 13):
                    for prefix in ('25', '26'):
                        k = f'{prefix}年{m}月'
                        if k in idx:
                            d[f'{prefix}_{m}'] = _int_or_val(row[idx[k]])
                    kyoy = f'{m}月同比'
                    if kyoy in idx:
                        d[f'{m}yoy'] = row[idx[kyoy]]
                for p in ('26年合计', '25年合计'):
                    if p in idx:
                        d[p.replace('年', '_')] = _int_or_val(row[idx[p]])
                if '同比' in idx:
                    d['yoy'] = row[idx['同比']]
                d['25_q1'] = sum(d.get(f'25_{m}', 0) for m in range(1, 4))
                d['26_q1'] = sum(d.get(f'26_{m}', 0) for m in range(1, 4))
                d['25_period'] = sum(d.get(f'25_{m}', 0) for m in months)
                d['26_period'] = sum(d.get(f'26_{m}', 0) for m in months)
                data[name] = d
            result[key] = data
    return result


def extract_sanring(wb, start_month=1, end_month=3):
    """三铃 sheets → sanring"""
    result = {}
    # 三铃容量
    rows = _read_sheet(wb, '三铃分省容量')
    if rows:
        result['province_capacity'] = _extract_monthly_capacity(rows, start_month, end_month)
    rows = _read_sheet(wb, '三铃分代理商容量')
    if rows:
        result['dealer_capacity'] = _extract_monthly_capacity(rows, start_month, end_month)
    # 三铃份额
    rows = _read_sheet(wb, '三铃分省份额')
    if rows:
        result['province_share'] = _extract_share_by_region(rows)
    rows = _read_sheet(wb, '三铃分代理商份额')
    if rows:
        result['dealer_share'] = _extract_share_by_dealer(rows)
    return result


def extract_sanring_yoy(wb):
    """三铃同比 sheets → sanring_yoy"""
    result = {}
    for sheet_name, key in [
        ('三铃分省容量同比', 'province_capacity'),
        ('三铃分代理商容量同比', 'dealer_capacity'),
        ('三铃分省份额同比', 'province_share'),
        ('三铃分代理商份额同比', 'dealer_share'),
    ]:
        rows = _read_sheet(wb, sheet_name)
        if not rows:
            continue
        hdr = rows[0]
        idx = _header_map(hdr)
        is_share = '份额' in sheet_name
        if is_share:
            data = {}
            current_region = None
            for row in rows[1:]:
                label = str(row[0]) if row[0] else None
                if not label:
                    continue
                if label.startswith('【'):
                    current_region = label.strip('【】')
                    data[current_region] = {}
                elif current_region:
                    d = {}
                    for p in ('25Q1', '26Q1', '25Q2', '26Q2', '25年合计', '26年合计'):
                        if p in idx:
                            d[p] = row[idx[p]]
                    for p in ('Q1同比', 'Q2同比', '同比'):
                        if p in idx:
                            d[p] = row[idx[p]]
                    data[current_region][label] = d
            result[key] = data
        else:
            data = {}
            for row in rows[1:]:
                name = str(row[0]) if row[0] else None
                if not name:
                    continue
                d = {}
                for m in range(1, 13):
                    for prefix in ('25', '26'):
                        k = f'{prefix}年{m}月'
                        if k in idx:
                            d[f'{prefix}_{m}'] = _int_or_val(row[idx[k]])
                    kyoy = f'{m}月同比'
                    if kyoy in idx:
                        d[f'{m}yoy'] = row[idx[kyoy]]
                for p in ('26年合计', '25年合计'):
                    if p in idx:
                        d[p.replace('年', '_')] = _int_or_val(row[idx[p]])
                if '同比' in idx:
                    d['yoy'] = row[idx['同比']]
                d['25_q1'] = sum(d.get(f'25_{m}', 0) for m in range(1, 4))
                d['26_q1'] = sum(d.get(f'26_{m}', 0) for m in range(1, 4))
                data[name] = d
            result[key] = data
    return result


def extract_sanring_yoy_period(wb, start_month=1, end_month=3):
    """三铃同比 sheets → sanring_yoy，带 period 汇总"""
    result = {}
    months = _period_months(start_month, end_month)
    for sheet_name, key in [
        ('三铃分省容量同比', 'province_capacity'),
        ('三铃分代理商容量同比', 'dealer_capacity'),
        ('三铃分省份额同比', 'province_share'),
        ('三铃分代理商份额同比', 'dealer_share'),
    ]:
        rows = _read_sheet(wb, sheet_name)
        if not rows:
            continue
        hdr = rows[0]
        idx = _header_map(hdr)
        is_share = '份额' in sheet_name
        if is_share:
            data = {}
            current_region = None
            for row in rows[1:]:
                label = str(row[0]) if row[0] else None
                if not label:
                    continue
                if label.startswith('【'):
                    current_region = label.strip('【】')
                    data[current_region] = {}
                elif current_region:
                    d = {}
                    for p in ('25Q1', '26Q1', '25Q2', '26Q2', '25年合计', '26年合计'):
                        if p in idx:
                            d[p] = row[idx[p]]
                    for p in ('Q1同比', 'Q2同比', '同比'):
                        if p in idx:
                            d[p] = row[idx[p]]
                    data[current_region][label] = d
            result[key] = data
        else:
            data = {}
            for row in rows[1:]:
                name = str(row[0]) if row[0] else None
                if not name:
                    continue
                d = {}
                for m in range(1, 13):
                    for prefix in ('25', '26'):
                        k = f'{prefix}年{m}月'
                        if k in idx:
                            d[f'{prefix}_{m}'] = _int_or_val(row[idx[k]])
                    kyoy = f'{m}月同比'
                    if kyoy in idx:
                        d[f'{m}yoy'] = row[idx[kyoy]]
                for p in ('26年合计', '25年合计'):
                    if p in idx:
                        d[p.replace('年', '_')] = _int_or_val(row[idx[p]])
                if '同比' in idx:
                    d['yoy'] = row[idx['同比']]
                d['25_q1'] = sum(d.get(f'25_{m}', 0) for m in range(1, 4))
                d['26_q1'] = sum(d.get(f'26_{m}', 0) for m in range(1, 4))
                d['25_period'] = sum(d.get(f'25_{m}', 0) for m in months)
                d['26_period'] = sum(d.get(f'26_{m}', 0) for m in months)
                data[name] = d
            result[key] = data
    return result


# ─── 主流程 ─────────────────────────────────────────────────

def extract_all(excel_dir: Path, output_dir: Path,
                start_month: int = 1, end_month: int = 3, year: int = 26):
    output_dir.mkdir(parents=True, exist_ok=True)

    files = {
        '容量报表': excel_dir / '容量报表.xlsx',
        '份额报表': excel_dir / '份额报表.xlsx',
        '品牌份额': excel_dir / '品牌份额.xlsx',
        '代理商价格段': excel_dir / '代理商价格段.xlsx',
        '任务报表': excel_dir / '任务报表.xlsx',
        '销量报表': excel_dir / '销量报表.xlsx',
        '轻卡报表': excel_dir / '轻卡报表.xlsx',
    }

    workbooks = {}
    for name, path in files.items():
        if path.exists():
            logger.info("读取 %s ...", path.name)
            workbooks[name] = openpyxl.load_workbook(path, data_only=True)
        else:
            logger.warning("文件不存在: %s", path)

    label = _period_label(start_month, end_month)
    qc = _quarter_col(year, start_month, end_month)
    data = {
        'period': {
            'year': year,
            'start_month': start_month,
            'end_month': end_month,
            'label': label,
            'months': list(_period_months(start_month, end_month)),
            'is_standard_quarter': qc is not None,
            'quarter_col': qc,
            'prev_quarter_col': _quarter_col(year - 1, start_month, end_month) if qc else None,
        },
    }

    if '容量报表' in workbooks:
        wb = workbooks['容量报表']
        data['cap_yoy'] = extract_cap_yoy(wb)
        data['cap_dealer'] = extract_cap_dealer(wb, start_month, end_month)
        data['nev'] = extract_nev(wb)

    if '份额报表' in workbooks:
        wb = workbooks['份额报表']
        data['brand_share'] = extract_brand_share(wb)
        data['dealer_share'] = extract_dealer_share(wb)
        data['price_share'] = extract_price_share(wb)
        data['model_share'] = extract_model_share(wb)

    if '品牌份额' in workbooks:
        data['brand_local'] = extract_brand_local(workbooks['品牌份额'])

    if '代理商价格段' in workbooks:
        data['price_local'] = extract_price_local(workbooks['代理商价格段'])

    if '任务报表' in workbooks:
        wb = workbooks['任务报表']
        data['period_task'] = extract_period_task(wb, start_month, end_month)
        data['annual_task'] = extract_annual_task(wb)

    if '销量报表' in workbooks:
        wb = workbooks['销量报表']
        data['summary_sales'] = extract_summary_sales(wb)
        data['retail_monthly'] = extract_retail_monthly(wb)
        data['channel_monthly'] = extract_channel_monthly(wb)

    if '轻卡报表' in workbooks:
        wb = workbooks['轻卡报表']
        data['light_truck'] = extract_light_truck(wb, start_month, end_month)
        data['light_truck_yoy'] = extract_light_truck_yoy(wb)
        data['light_truck_yoy_period'] = extract_light_truck_yoy_period(wb, start_month, end_month)
        data['sanring'] = extract_sanring(wb, start_month, end_month)
        data['sanring_yoy'] = extract_sanring_yoy(wb)
        data['sanring_yoy_period'] = extract_sanring_yoy_period(wb, start_month, end_month)

    out_file = output_dir / 'extracted_data.json'
    with open(out_file, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2, default=str)

    logger.info("输出: %s (%d 字段)", out_file, len(data))
    return data


def main():
    setup_logging()
    parser = argparse.ArgumentParser(description='从 Excel 报表提取结构化 JSON')
    parser.add_argument('--excel-dir', type=str,
                        default=str(Path.home() / 'Desktop/Databank/output'),
                        help='Excel 报表目录（默认 ~/Desktop/Databank/output）')
    parser.add_argument('--output', type=str, default='.',
                        help='输出目录（默认当前目录）')
    parser.add_argument('--start-month', type=int, default=1,
                        help='分析起始月（1-12，默认 1）')
    parser.add_argument('--end-month', type=int, default=3,
                        help='分析结束月（1-12，默认 3）')
    parser.add_argument('--year', type=int, default=26,
                        help='分析年份（如 26 表示 2026，默认 26）')
    args = parser.parse_args()

    excel_dir = Path(args.excel_dir).expanduser()
    output_dir = Path(args.output).expanduser()

    if not excel_dir.exists():
        logger.error("Excel 目录不存在: %s", excel_dir)
        sys.exit(1)

    data = extract_all(excel_dir, output_dir,
                       start_month=args.start_month,
                       end_month=args.end_month,
                       year=args.year)

    for key, val in data.items():
        if isinstance(val, dict):
            print(f"  {key}: {len(val)} entries")
        else:
            print(f"  {key}: {type(val).__name__}")


if __name__ == '__main__':
    main()
