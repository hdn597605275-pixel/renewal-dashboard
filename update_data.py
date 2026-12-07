#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
会员续费工作台 · 数据更新脚本
用法:
  python3 update_data.py [--push] [excel_path]

从 Excel 的「会员明细」和「280会员明细」提取数据，注入 index.html。
- 跳过 2025-12 到期行
- V 列(col[21]) 判断续费状态 (Y=已续费)
- --push: 自动 git commit + push
"""
import sys
import os
import re
import json
import subprocess

try:
    import openpyxl
except ImportError:
    print('未找到 openpyxl，请使用 /usr/bin/python3 运行:')
    print('  /usr/bin/python3 update_data.py [--push] [excel_path]')
    sys.exit(1)

EMPS = ['蔡梦珊', '胡锆宇', '黄剑钦', '项波', '黄丹']
DEFAULT_EXCEL = '/Users/huangdan/Desktop/中山26年续费率.xlsx'
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
HTML = os.path.join(BASE_DIR, 'index.html')
NO_SMS_FILE = os.path.join(BASE_DIR, 'no_sms.json')

# 不发短信名单（由 main 载入）
NO_SMS_CREDITS = set()
NO_SMS_NAMES = set()


def load_no_sms():
    global NO_SMS_CREDITS, NO_SMS_NAMES
    if not os.path.exists(NO_SMS_FILE):
        return
    try:
        with open(NO_SMS_FILE, encoding='utf-8') as f:
            d = json.load(f)
        NO_SMS_CREDITS = set(x.strip() for x in d.get('credits', []) if x and x.strip())
        NO_SMS_NAMES = set(x.strip() for x in d.get('names', []) if x and x.strip())
    except Exception as e:
        print('读取 no_sms.json 失败:', e)


def is_no_sms(name, credit):
    if credit and credit in NO_SMS_CREDITS:
        return True
    if name and name in NO_SMS_NAMES:
        return True
    return False



def parse_month(expiry):
    if isinstance(expiry, str):
        exp_str = expiry.replace('/', '-')
        try:
            parts = exp_str.split('-')
            return int(parts[0]), int(parts[1])
        except Exception:
            return None, None
    elif expiry:
        return expiry.year, expiry.month
    return None, None


def fmt_expiry(expiry):
    if isinstance(expiry, str):
        return expiry.replace('/', '-')
    elif expiry:
        return expiry.strftime('%Y-%m-%d')
    return '2026-12-31'


def extract_update_date(ws):
    """从表头(如 '是否续费9.22更新')提取更新日期，返回 '9月22日'；找不到返回 ''"""
    import re
    headers = next(ws.iter_rows(values_only=True))
    for h in headers:
        if h and '是否续费' in str(h):
            m = re.search(r'(\d{1,2})[.\-/](\d{1,2})', str(h))
            if m:
                return f'{int(m.group(1))}月{int(m.group(2))}日'
    return ''


def classify_prod(amount):
    if amount <= 400:
        return '基础会员-400'
    elif amount <= 660:
        return '全功能-660'
    elif amount <= 680:
        return '全功能-680'
    return '全功能-980'


def extract_members(ws, amount_default, skip_2512=True):
    """提取会员数据，返回 (members_dict, counts_dict, monthly_dict, agency_stats_dict, prod_monthly)"""
    members = {emp: [] for emp in EMPS}
    counts = {emp: [0, 0] for emp in EMPS}
    monthly = {emp: {} for emp in EMPS}
    agency = {emp: {} for emp in EMPS}
    prod_monthly = {emp: {} for emp in EMPS}

    def price_bucket(amount):
        if amount <= 400:
            return 400
        elif amount <= 660:
            return 660
        elif amount <= 680:
            return 680
        return 980

    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue
        emp = str(row[1] or '').strip()
        if emp not in EMPS:
            continue
        y, m = parse_month(row[12])
        if skip_2512 and (y, m) == (2025, 12):
            continue
        name = str(row[4] or '').strip()
        if not name:
            continue
        agency_name = str(row[0] or '').strip()
        amount = float(row[14]) if row[14] else amount_default
        is_renewed = str(row[21] or '').strip() == 'Y' if len(row) > 21 else False
        credit = str(row[5] or '').strip()
        is_ts = str(row[15] or '').strip() == '托收' if len(row) > 15 else False
        accountant = str(row[7] or '').strip() if len(row) > 7 else ''
        exp_str = fmt_expiry(row[12])
        exp_month = 12
        if isinstance(row[12], str):
            try:
                exp_month = int(exp_str.split('-')[1]) if '-' in exp_str else 12
            except Exception:
                exp_month = 12
        elif row[12]:
            exp_month = row[12].month

        counts[emp][0] += 1
        if is_renewed:
            counts[emp][1] += 1
        monthly[emp].setdefault(exp_month, [0, 0])
        monthly[emp][exp_month][0] += 1
        if is_renewed:
            monthly[emp][exp_month][1] += 1

        if amount_default == 0:
            bucket = str(price_bucket(amount))
            prod_monthly[emp].setdefault(exp_month, {}).setdefault(bucket, [0, 0])
            prod_monthly[emp][exp_month][bucket][0] += 1
            if is_renewed:
                prod_monthly[emp][exp_month][bucket][1] += 1

        if amount_default == 0:
            prod = classify_prod(amount)
            members[emp].append({'n': name, 'c': credit, 'a': agency_name,
                                 'p': prod, 'pr': amount, 'ex': exp_str,
                                 'renewed': is_renewed, 'ts': is_ts, 'acc': accountant, 'ns': is_no_sms(name, credit)})
        else:
            members[emp].append({'n': name, 'c': credit, 'a': agency_name,
                                 'ex': exp_str, 'p': amount,
                                 'renewed': is_renewed, 'ts': is_ts, 'acc': accountant, 'ns': is_no_sms(name, credit)})

        if agency_name:
            ag = agency[emp].setdefault(agency_name, [0, 0, 0.0])
            ag[0] += 1
            if is_renewed:
                ag[1] += 1
            ag[2] += amount

    # 排序: 未续费在前，已续费在后（与现有数据一致）
    sorted_members = {}
    for emp in EMPS:
        pend = [x for x in members[emp] if not x['renewed']]
        renew = [x for x in members[emp] if x['renewed']]
        sorted_members[emp] = pend + renew

    sorted_agency = {emp: {a: s for a, s in sorted(agency[emp].items())} for emp in EMPS}
    sorted_prod = {}
    for emp in EMPS:
        emp_prod = {}
        for m in sorted(prod_monthly[emp]):
            emp_prod[str(m)] = {
                str(p): (prod_monthly[emp][m].get(str(p)) or [0, 0]) for p in (400, 660, 680, 980)
            }
        sorted_prod[emp] = emp_prod
    return sorted_members, counts, monthly, sorted_agency, sorted_prod


def extract_r27(ws):
    """提取 27年1-3月 续费数据
    返回 (members, counts, monthly, agency, prod_monthly, total_amount)
    列: 0=代理机构 1=经理 3=受益客户 4=信用代码 7=报税会计 10=sku
        15=原始到期时间 18=实收金额 19=托收 23=是否续费
    """
    members = {emp: [] for emp in EMPS}
    counts = {emp: [0, 0] for emp in EMPS}
    monthly = {emp: {} for emp in EMPS}
    agency = {emp: {} for emp in EMPS}
    prod_monthly = {emp: {} for emp in EMPS}
    total_amount = {emp: 0.0 for emp in EMPS}

    def bucket(amount):
        if amount <= 280:
            return 280
        elif amount <= 400:
            return 400
        elif amount <= 660:
            return 660
        elif amount <= 680:
            return 680
        return 980

    prod_names = {280: '电票280', 400: '基础会员-400', 660: '全功能-660',
                  680: '全功能-680', 980: '全功能-980'}

    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue
        emp = str(row[1] or '').strip()
        if emp not in EMPS:
            continue
        name = str(row[3] or '').strip()
        if not name:
            continue
        agency_name = str(row[0] or '').strip()
        try:
            amount = float(row[18]) if row[18] else 0
        except Exception:
            amount = 0
        is_renewed = str(row[23] or '').strip() == 'Y' if len(row) > 23 else False
        credit = str(row[4] or '').strip() if len(row) > 4 else ''
        is_ts = str(row[19] or '').strip() == '托收' if len(row) > 19 else False
        accountant = str(row[7] or '').strip() if len(row) > 7 else ''
        exp_str = fmt_expiry(row[15])
        _, exp_month = parse_month(row[15])
        exp_month = exp_month or 1

        counts[emp][0] += 1
        if is_renewed:
            counts[emp][1] += 1
        total_amount[emp] += amount
        monthly[emp].setdefault(exp_month, [0, 0])
        monthly[emp][exp_month][0] += 1
        if is_renewed:
            monthly[emp][exp_month][1] += 1

        b = bucket(amount)
        prod_monthly[emp].setdefault(exp_month, {}).setdefault(b, [0, 0])
        prod_monthly[emp][exp_month][b][0] += 1
        if is_renewed:
            prod_monthly[emp][exp_month][b][1] += 1

        members[emp].append({'n': name, 'c': credit, 'a': agency_name,
                             'p': prod_names[b], 'pr': amount, 'ex': exp_str,
                             'renewed': is_renewed, 'ts': is_ts, 'acc': accountant, 'ns': is_no_sms(name, credit)})

        if agency_name:
            ag = agency[emp].setdefault(agency_name, [0, 0, 0.0])
            ag[0] += 1
            if is_renewed:
                ag[1] += 1
            ag[2] += amount

    sorted_members = {}
    for emp in EMPS:
        pend = [x for x in members[emp] if not x['renewed']]
        renew = [x for x in members[emp] if x['renewed']]
        sorted_members[emp] = pend + renew

    sorted_agency = {emp: {a: s for a, s in sorted(agency[emp].items())} for emp in EMPS}
    sorted_prod = {}
    for emp in EMPS:
        emp_prod = {}
        for m in sorted(prod_monthly[emp]):
            emp_prod[str(m)] = {
                str(p): (prod_monthly[emp][m].get(p) or [0, 0]) for p in (280, 400, 660, 680, 980)
            }
        sorted_prod[emp] = emp_prod
    return sorted_members, counts, monthly, sorted_agency, sorted_prod, total_amount


def build_emp_data_27(counts, monthly, total_amount):
    colors = {'蔡梦珊': '#3b82f6', '胡锆宇': '#8b5cf6', '黄剑钦': '#06b6d4',
              '项波': '#f59e0b', '黄丹': '#10b981'}
    out = {}
    for emp in EMPS:
        t, r = counts[emp]
        p = t - r
        rate = round(r / t, 4) if t else 0
        avg = round(total_amount[emp] / t, 1) if t else 0
        m_obj = {}
        for m in sorted(monthly[emp]):
            v = monthly[emp][m]
            m_obj[str(m)] = {'t': v[0], 'Y': v[1], 'N': v[0] - v[1],
                             'r': round(v[1] / v[0], 4) if v[0] else 0}
        out[emp] = {'total': t, 'renewed': r, 'pending': p, 'rate': rate,
                    'avgPrice': avg, 'targetRate': 0.15, 'color': colors[emp],
                    'monthly': m_obj}
    return out


def build_monthly_str(monthly, emp):
    parts = []
    for m in sorted(monthly[emp]):
        v = monthly[emp][m]
        r = round(v[1] / v[0], 4) if v[0] else 0
        parts.append(f'{m}:{{t:{v[0]},Y:{v[1]},N:{v[0]-v[1]},r:{r}}}')
    return ','.join(parts)


def parse_old_emp_data(c):
    """从旧 index.html 解析 EMP_DATA 每人 total/renewed/rate"""
    out = {}
    for emp in EMPS:
        m = re.search(r"'" + re.escape(emp) + r"': \{total:(\d+),renewed:(\d+),pending:(\d+),rate:([\d.]+)", c)
        if m:
            out[emp] = {'total': int(m.group(1)), 'renewed': int(m.group(2)),
                        'pending': int(m.group(3)), 'rate': float(m.group(4))}
    return out


def parse_old_emp_data_27(c):
    start = c.find('const EMP_DATA_27 = ')
    if start < 0:
        return {}
    end = c.find(';', start)
    try:
        d = json.loads(c[start + len('const EMP_DATA_27 = '):end])
    except Exception:
        return {}
    out = {}
    for emp, v in d.items():
        out[emp] = {'total': v.get('total', 0), 'renewed': v.get('renewed', 0),
                    'rate': v.get('rate', 0)}
    return out


def parse_old_value(c, name, default=''):
    m = re.search(r'const ' + re.escape(name) + r' = "([^"]*)"', c)
    return m.group(1) if m else default


def parse_old_delta(c):
    start = c.find('const DATA_DELTA = ')
    if start < 0:
        return None
    end = c.find(';', start)
    try:
        return json.loads(c[start + len('const DATA_DELTA = '):end])
    except Exception:
        return None


def build_delta(old_26, old_27, counts, counts27, prev_date):
    """计算各员工相对上次的变化"""
    e26 = {}
    for emp in EMPS:
        t, r = counts[emp]
        old = old_26.get(emp, {})
        ot = old.get('total', t)
        orn = old.get('renewed', r)
        orate = old.get('rate', (orn / ot if ot else 0))
        nrate = (r / t) if t else 0
        e26[emp] = {'total': t - ot, 'renewed': r - orn,
                    'rate': round(nrate - orate, 4)}
    e27 = {}
    for emp in EMPS:
        t, r = counts27[emp] if counts27 else (0, 0)
        old = old_27.get(emp, {})
        ot = old.get('total', t)
        orn = old.get('renewed', r)
        orate = old.get('rate', (orn / ot if ot else 0))
        nrate = (r / t) if t else 0
        e27[emp] = {'total': t - ot, 'renewed': r - orn,
                    'rate': round(nrate - orate, 4)}
    return {'prevDate': prev_date, 'e26': e26, 'e27': e27}


def has_change(delta):
    for key in ('e26', 'e27'):
        for v in delta.get(key, {}).values():
            if v.get('renewed', 0) or v.get('total', 0):
                return True
    return False


def replace_block(c, name, value):
    start = c.find('const ' + name + ' = ')
    if start < 0:
        raise RuntimeError(f'未找到 const {name}')
    end = c.find(';', start)
    if end < 0:
        raise RuntimeError(f'未找到 {name} 的结束符')
    return c[:start] + f'const {name} = {value}' + c[end:]


def update_emp_data(c, counts, monthly, counts280=None):
    emps = EMPS
    for emp in emps:
        t, r = counts[emp]
        p = t - r
        rate = round(r / t, 4) if t > 0 else 0
        m_str = build_monthly_str(monthly, emp)

        if counts280:
            t280, r280 = counts280[emp]
            n280 = t280 - r280
            rate280 = round(r280 / t280, 4) if t280 > 0 else 0
        else:
            t280, r280, n280, rate280 = 0, 0, 0, 0

        idx = c.find("'" + emp + "': {")
        if idx < 0:
            idx = c.find('"' + emp + '": {')
        if idx < 0:
            raise RuntimeError(f'未找到 EMP_DATA 中的 {emp}')
        next_idx = len(c)
        for ne in emps:
            if ne != emp:
                pos = c.find("'" + ne + "': {", idx + 1)
                if pos > 0 and pos < next_idx:
                    next_idx = pos
        entry = c[idx:next_idx]
        entry = re.sub(r'total:\d+', 'total:' + str(t), entry)
        entry = re.sub(r'renewed:\d+', 'renewed:' + str(r), entry)
        entry = re.sub(r'pending:\d+', 'pending:' + str(p), entry)
        entry = re.sub(r'rate:0\.\d+', 'rate:' + str(rate), entry)
        entry = re.sub(r'r280:\{total:\d+,Y:\d+,N:\d+,rate:0?\}',
                       f'r280:{{total:{t280},Y:{r280},N:{n280},rate:{rate280}}}', entry)
        ms = entry.find('monthly:{')
        me = entry.find('},r280:')
        if ms > 0 and me > 0:
            entry = entry[:ms] + 'monthly:{' + m_str + '}' + entry[me + 1:]
        c = c[:idx] + entry + c[next_idx:]
    return c


def main():
    args = sys.argv[1:]
    do_push = '--push' in args
    excel_path = DEFAULT_EXCEL
    for a in args:
        if a != '--push' and not a.startswith('-'):
            excel_path = a

    print(f'读取: {excel_path}')
    load_no_sms()
    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)

    # 会员明细
    ws = wb['会员明细']
    update_date = extract_update_date(ws)
    members, counts, monthly, agency, prod_monthly = extract_members(ws, 0)
    agency_full = {emp: {a: s for a, s in sorted(agency[emp].items())} for emp in EMPS}
    emp_agencies = {emp: sorted(agency[emp].keys()) for emp in EMPS}

    # 280会员明细
    ws280 = wb['280会员明细']
    members280, counts280, _, agency280, _ = extract_members(ws280, 280, skip_2512=False)
    agency_280 = {emp: {a: s for a, s in sorted(agency280[emp].items())} for emp in EMPS}
    emp_agencies_280 = {emp: sorted(agency280[emp].keys()) for emp in EMPS}

    # 27年1-3月
    m27 = c27 = mo27 = ag27 = pm27 = tot27 = None
    if '27年1-3月' in wb.sheetnames:
        ws27 = wb['27年1-3月']
        m27, c27, mo27, ag27, pm27, tot27 = extract_r27(ws27)
        agency_full_27 = {emp: {a: s for a, s in sorted(ag27[emp].items())} for emp in EMPS}
        emp_agencies_27 = {emp: sorted(ag27[emp].keys()) for emp in EMPS}
        emp_data_27 = build_emp_data_27(c27, mo27, tot27)

    wb.close()

    with open(HTML, 'r') as f:
        c = f.read()

    # 计算相对上次更新的变化（需在替换数据前解析旧值）
    old_26 = parse_old_emp_data(c)
    old_27 = parse_old_emp_data_27(c)
    old_delta = parse_old_delta(c)
    prev_date = parse_old_value(c, 'DATA_UPDATE_DATE', '')
    new_delta = build_delta(old_26, old_27, counts, c27, prev_date)
    if old_delta is not None and old_delta.get('prevDate') and not has_change(new_delta):
        # 数据没变化时保留上次的变化记录
        pass
    else:
        c = replace_block(c, 'DATA_DELTA', json.dumps(new_delta, ensure_ascii=False, separators=(',', ':')))

    c = replace_block(c, 'REAL_MEMBERS', json.dumps(members, ensure_ascii=False, separators=(',', ':')))
    c = replace_block(c, 'REAL_MEMBERS_280', json.dumps(members280, ensure_ascii=False, separators=(',', ':')))
    c = replace_block(c, 'AGENCY_FULL_STATS', json.dumps(agency_full, ensure_ascii=False, separators=(',', ':')))
    c = replace_block(c, 'EMP_AGENCIES', json.dumps(emp_agencies, ensure_ascii=False, separators=(',', ':')))
    c = replace_block(c, 'AGENCY_280_STATS', json.dumps(agency_280, ensure_ascii=False, separators=(',', ':')))
    c = replace_block(c, 'EMP_AGENCIES_280', json.dumps(emp_agencies_280, ensure_ascii=False, separators=(',', ':')))
    c = replace_block(c, 'PROD_MONTHLY', json.dumps(prod_monthly, ensure_ascii=False, separators=(',', ':')))
    if m27 is not None:
        c = replace_block(c, 'REAL_MEMBERS_27', json.dumps(m27, ensure_ascii=False, separators=(',', ':')))
        c = replace_block(c, 'AGENCY_FULL_STATS_27', json.dumps(agency_full_27, ensure_ascii=False, separators=(',', ':')))
        c = replace_block(c, 'EMP_AGENCIES_27', json.dumps(emp_agencies_27, ensure_ascii=False, separators=(',', ':')))
        c = replace_block(c, 'EMP_DATA_27', json.dumps(emp_data_27, ensure_ascii=False, separators=(',', ':')))
        c = replace_block(c, 'PROD_MONTHLY_27', json.dumps(pm27, ensure_ascii=False, separators=(',', ':')))
    if update_date:
        c = replace_block(c, 'DATA_UPDATE_DATE', json.dumps(update_date, ensure_ascii=False))
    c = update_emp_data(c, counts, monthly, counts280)

    with open(HTML, 'w') as f:
        f.write(c)

    # 验证
    js = c[c.find('<script>') + len('<script>'):c.rfind('</script>')]
    braces = js.count('{') - js.count('}')
    print(f'JS braces diff: {braces}')
    for emp in EMPS:
        t, r = counts[emp]
        print(f'{emp}: 总{t} 已续{r} 续费率 {r/t*100 if t else 0:.1f}%')
    print(f'index.html 已更新: {os.path.getsize(HTML)/1024/1024:.2f} MB')

    if do_push:
        subprocess.run(['git', 'add', 'index.html'], cwd=BASE_DIR, check=True)
        subprocess.run(['git', 'commit', '-m', '更新续费数据'], cwd=BASE_DIR, check=True)
        subprocess.run(['git', 'push'], cwd=BASE_DIR, check=True)
        print('已提交并推送')


if __name__ == '__main__':
    main()
