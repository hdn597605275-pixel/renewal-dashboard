#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
导出续费短信名单（按模板格式）

用法:
  /usr/bin/python3 export_sms.py --from 1 --to 3
  /usr/bin/python3 export_sms.py -f 1 -t 3 --excel /自定义/路径.xlsx --out /输出/路径.xlsx

规则:
  - 取「会员明细」中 原始到期时间月份 在 [from, to] 之间的记录
  - 仅未续费（是否续费列 != Y）
  - 排除 no_sms.json 中登记的不发短信企业
  - 跳过 2025-12 到期（与工作台一致）
输出列:
  企业名称 | 到期情况/已升级最新版本 | 咨询电话号码 | 会员金额 | 税号
"""
import sys
import os
import json
import argparse
from datetime import datetime

try:
    import openpyxl
    from openpyxl import Workbook
except ImportError:
    print('未找到 openpyxl，请用 /usr/bin/python3 运行')
    sys.exit(1)

EMPS = ['蔡梦珊', '胡锆宇', '黄剑钦', '项波', '黄丹']
DEFAULT_EXCEL = '/Users/huangdan/Desktop/中山26年续费率.xlsx'
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
NO_SMS_FILE = os.path.join(BASE_DIR, 'no_sms.json')


def load_no_sms():
    credits, names = set(), set()
    if os.path.exists(NO_SMS_FILE):
        try:
            with open(NO_SMS_FILE, encoding='utf-8') as f:
                d = json.load(f)
            credits = set(x.strip() for x in d.get('credits', []) if x and x.strip())
            names = set(x.strip() for x in d.get('names', []) if x and x.strip())
        except Exception as e:
            print('读取 no_sms.json 失败:', e)
    return credits, names


def parse_ymd(expiry):
    if isinstance(expiry, datetime):
        return expiry.year, expiry.month, expiry.day
    if isinstance(expiry, str):
        s = expiry.strip().replace('/', '-').replace('.', '-')
        m = s.split(' ')[0]
        parts = m.split('-')
        try:
            y = int(parts[0]); mo = int(parts[1]); d = int(parts[2]) if len(parts) > 2 else 1
            return y, mo, d
        except Exception:
            return None
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--from', '-f', dest='mfrom', type=int, required=True, help='起始月份 (1-12)')
    ap.add_argument('--to', '-t', dest='mto', type=int, required=True, help='结束月份 (1-12)')
    ap.add_argument('--excel', default=DEFAULT_EXCEL)
    ap.add_argument('--out', default=None)
    args = ap.parse_args()

    if not (1 <= args.mfrom <= 12 and 1 <= args.mto <= 12 and args.mfrom <= args.mto):
        print('月份范围不合法')
        sys.exit(1)

    no_credits, no_names = load_no_sms()
    wb = openpyxl.load_workbook(args.excel, read_only=True, data_only=True)
    ws = wb['会员明细']

    picked = []
    excluded_ns = 0
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue
        emp = str(row[1] or '').strip()
        if emp not in EMPS:
            continue
        ymd = parse_ymd(row[12])
        if not ymd:
            continue
        y, mo, d = ymd
        if (y, mo) == (2025, 12):
            continue
        if not (args.mfrom <= mo <= args.mto):
            continue
        if str(row[21] or '').strip() == 'Y':
            continue
        name = str(row[4] or '').strip()
        credit = str(row[5] or '').strip() if len(row) > 5 else ''
        if credit in no_credits or name in no_names:
            excluded_ns += 1
            continue
        try:
            amount = float(row[14]) if row[14] else 0
        except Exception:
            amount = 0
        picked.append({'ymd': (y, mo, d), 'name': name, 'amount': amount, 'credit': credit})

    wb.close()

    picked.sort(key=lambda r: (r['ymd'], r['name']))

    out = args.out or os.path.join(BASE_DIR, f'续费短信_{args.mfrom}-{args.mto}月.xlsx')
    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = 'Sheet1'
    ws2.append(['企业名称', '到期情况/已升级最新版本', '咨询电话号码', '会员金额', '税号'])
    for r in picked:
        ws2.append([r['name'], '已到期', '', r['amount'], r['credit']])
    ws2.column_dimensions['A'].width = 32
    ws2.column_dimensions['B'].width = 18
    ws2.column_dimensions['C'].width = 14
    ws2.column_dimensions['D'].width = 10
    ws2.column_dimensions['E'].width = 22
    wb2.save(out)

    # 按月份统计
    month_cnt = {}
    for r in picked:
        month_cnt[r['ymd'][1]] = month_cnt.get(r['ymd'][1], 0) + 1
    print(f'导出完成: {out}')
    print(f'共 {len(picked)} 家（未续费、且未登记不发短信）')
    for mo in sorted(month_cnt):
        print(f'  {mo}月: {month_cnt[mo]} 家')
    if excluded_ns:
        print(f'已排除不发短信: {excluded_ns} 家')


if __name__ == '__main__':
    main()
