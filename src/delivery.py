"""在写出原表后留底。所有读者共用同一套行号、金额和银行流水定位办法。"""
import csv
from importlib.util import find_spec
import json
import re
from collections import defaultdict, deque
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import pandas as pd
import common
from common import norm_name

BANK, ALIPAY = '10029101', '10129101'
TITLES = {'中行': '亿企导入', '支付宝': '亿企导入_支付宝', '费用': '费用凭证草稿',
          '收入': '收入凭证草稿', '入库': '入库凭证草稿'}
BASE = '日期 流水号 金额 余额 对方户名 我们写的摘要 待确认 依据 银行用途 交易类型 导入文件行号 页 行 订单公司 说明'.split()


def parsed(name):
    return Path(common.PARSED, name)


def output(title, month):
    return Path(common.ROOT, 'out', f'{title}_{month}.xlsx')


def excel_writer(path):
    """月表较小，沿用 pandas 的写表引擎。XlsxWriter 可以省掉每张表的临时文件。"""
    engine = pd.get_option('io.excel.xlsx.writer')
    if engine in ('auto', 'xlsxwriter') and find_spec('xlsxwriter') is not None:
        return pd.ExcelWriter(path, engine_kwargs={'options': {'in_memory': True}})
    return pd.ExcelWriter(path)


def snapshot(month, kind):
    return parsed(f'交付_{"" if kind == "中行" else kind + "_"}{month}.csv')


def read(path):
    if not path.is_file():
        return []
    with path.open(encoding='utf-8-sig', newline='') as f:
        return list(csv.DictReader(f))


def write(path, rows, fields):
    # 先写完再换，避免写到一半毁掉之前的结果。
    path.parent.mkdir(exist_ok=True, parents=True)
    temp = path.with_suffix('.csv.tmp')
    with temp.open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        writer.writerows(rows)
    temp.replace(path)


def cents(value):
    if value is None or value == '' or pd.isna(value):
        return 0
    return int((Decimal(str(value).replace(',', '')) * 100).to_integral_value(rounding=ROUND_HALF_UP))


def date(value):
    s = str(value or '')[:10]
    return f'{s[:4]}-{s[4:6]}-{s[6:8]}' if re.fullmatch(r'\d{8}', s) else s


def key(row):
    """银行原表、标签和交付记录都用这四项。流水号按文字保留。"""
    ref = str(row.get('流水号', row.get('ref', '')))
    # 旧版读表时若整列都是数字，0012 可能已写成 12 或 12.0。带斜线等的原号不动。
    if re.fullmatch(r'\d+(?:\.0)?', ref):
        ref = str(int(ref.split('.')[0]))
    return (date(row.get('日期') or row.get('date')), ref,
            cents(row.get('金额', row.get('amount'))), cents(row.get('余额', row.get('balance'))))


def same(a, b):
    a, b = norm_name(a), norm_name(b)
    if a == b:
        return True
    longer, shorter = sorted((a, b), key=len, reverse=True)
    # 只允许少写市名或“市”字，不能把不同城市的同名公司都去掉市名。
    m = re.match(r'^([^市]{1,8})市(.+)$', longer)
    return bool(m and shorter in (m[2], m[1] + m[2]))


def company(ac):
    return re.sub(r'^(?:\d+(?:\(新增\))?\s*)?(?:应收账款|预付账款|在途物资)-(?:\d+-|\(新增\)-)?', '', ac)


def book_month(row):
    return row.get('month') or date(row.get('date'))[:7] or row.get('vid', '')[:7]


def save(month, kind, build_rows):
    try:
        raw = Path(common.RAW, '凭证序时账', f'凭证序时簿_{month[:4]}年{month[5:]}月.xlsx')
        if raw.exists() or any(book_month(v) == month for v in read(parsed('vouchers.csv'))):
            return
        rows = build_rows()
        write(snapshot(month, kind), rows, list(rows[0]) if rows else BASE)
    except Exception as e:
        print(f'!! {month} {kind}的表已出，但交付记录没存好，请核对后重跑（{e}）')


def bank_rows(table, need):
    orders, evidence = table.attrs.get('orders', {}), table.attrs.get('evidence', {})
    rows = []
    for num, (r, flagged) in enumerate(zip(table.to_dict('records'), need), 2):
        co, order = orders.get(r['bid'], ('', ''))[:2]
        src = r['summary_source']
        detail = evidence.get(r['bid'], '') if src in ('account', 'template-history', 'voucher-history') else ''
        rows.append(dict(zip(BASE, [date(r['date']), r.get('ref', ''), r['amount'], r.get('balance', ''),
                                    r['cp_name'], r['pred_summary'], '是' if flagged else '否', src,
                                    r['purpose'], r['type'], num, r.get('page', ''), r.get('seq', ''),
                                    co, order or detail])))
    return rows


def alipay_rows(table, review):
    rows = []
    details = table.attrs.get('details', [])
    flagged = set()
    if not details:
        for r in review.to_dict('records'):
            # 旧版批付待确认表写的是拆分前的第一行号减一，金额也是整笔。
            first = int(r['导入文件行号'])
            if '不止一种凑法' in r.get('原因', '') or '、' in r.get('对方户名', ''):
                n, total = first + 1, 0
                while n <= len(table) + 1 and total < abs(cents(r['金额'])):
                    flagged.add(n)
                    total += cents(table.iloc[n - 2]['支出金额'])
                    n += 1
            else:
                flagged.add(first)
    for num, r in enumerate(table.fillna('').to_dict('records'), 2):
        ref, purpose, src, why = details[num-2] if details else ('', '', '', num in flagged)
        co, s = r['对方户名'], r['支付摘要']
        amount = cents(r['收入金额']) - cents(r['支出金额'])
        rows.append(dict(zip(BASE, [date(r['入账日期']), ref, amount / 100, r['余额'], co, s,
                                    '是' if why else '否', src or '支付宝账单', purpose, '', num, '', '',
                                    co if src.endswith('订单') else '', ''])))
    return rows


def invoice_rows(kind, lines, issues):
    marked = {norm_name(c) for _, names, _, why in issues if '没进凭证' not in why
              for c in str(names).split('、') if c}
    rows = []
    for n, r in enumerate(lines, 2):
        if r['凭证号']:
            no, day = r['凭证号'], date(r['记账日期'])
        ac = r['科目']
        if kind == '收入' and not ac.startswith('1122'):
            continue
        if kind == '入库' and not (ac.startswith(('1123', '1402')) or (r['贷方金额'] and not ac[:1].isdigit())):
            continue
        dr, cr = cents(r['借方金额']), cents(r['贷方金额'])
        if ac.startswith('1402') and not cr:
            continue
        co = company(ac)
        rows.append(dict(日期=day, 凭证号=no, 对方户名=co, 金额=(dr-cr if kind == '收入' else cr-dr)/100,
                         我们写的摘要=r['摘要'], 科目=ac, 待确认='是' if norm_name(co) in marked else '否',
                         依据='销项发票' if kind == '收入' else '入库草稿', 导入文件行号=n))
    return rows


def bank_data(month):
    rows = read(parsed('bank_boc.csv')) or read(parsed('bank_labeled.csv'))
    return [r for r in rows if date(r['date']).startswith(month)]


def expense_rows(month, lines, vouchers=None, warnings=()):
    """一个草稿号保留全部付款和借方。无留底时只用能从表中唯一定位的付款。"""
    if not lines:
        return []
    bank = {str(r['bid']): r for r in bank_data(month)}
    meta = {v['no']: v for v in vouchers or [] if v['no']}
    forms = {r['bid']: r['summary'] for r in read(parsed(f'费用付款_{month}.csv'))}
    groups = defaultdict(list)
    for n, r in enumerate(lines, 2):
        if r['凭证号']:
            no = r['凭证号']
        groups[no].append((n, r))
    rows, used = [], set()
    for no, group in groups.items():
        n, first = group[0]
        day, s = date(first['记账日期']), first['摘要']
        debit = [(r['科目'], cents(r['借方金额'])) for _, r in group if cents(r['借方金额'])]
        payments = [cents(r['贷方金额']) for _, r in group if r['科目'].startswith(BANK)]
        v = meta.get(no, {})
        bids = [str(b) for b in v.get('bids', [])]
        if not v:
            for amount in payments:
                cand = [b for b, r in bank.items() if b not in used and -cents(r['amount']) == amount
                        and (date(r['date']) == day or forms.get(b) == s)]
                best = [b for b in cand if forms.get(b) == s] or cand
                if len(best) == 1:
                    bids.append(best[0])
                    used.add(best[0])
        paid = [bank[b] for b in bids if b in bank]
        party = v.get('party') or '、'.join(dict.fromkeys(r['cp_name'] for r in paid))
        flagged = (v.get('notes') or v.get('missing') or any('看一眼' in str(r[-1]) for r in v.get('rows', []))
                   or any(party and party == w.get('收款人') for w in warnings))
        keys = [key(r) for r in paid] if sum(-key(r)[2] for r in paid) == sum(payments) else []
        rows.append(dict(日期=day, 凭证号=no, 对方户名=party, 金额=sum(payments)/100, 我们写的摘要=s,
                         银行用途='、'.join(dict.fromkeys(r.get('purpose', '') for r in paid)),
                         待确认='是' if flagged else '否', 依据=first.get('依据', ''), 导入文件行号=n,
                         付款=json.dumps(keys, ensure_ascii=False), 借方=json.dumps(debit, ensure_ascii=False)))
    return rows


def current(month, kind):
    """按实际导入文件的行号和内容还原。旧表没有依据，不能把今天的预测倒填回去。"""
    path = output(TITLES[kind], month)
    if not path.exists():
        return []
    with pd.ExcelFile(path) as book:
        table = book.parse(0, keep_default_na=False)
        if kind in ('费用', '收入', '入库'):
            if kind == '费用':
                warnings = book.parse('缺的资料', keep_default_na=False).to_dict('records') if '缺的资料' in book.sheet_names else []
                return expense_rows(month, table.to_dict('records'), warnings=warnings)
            issues = book.parse('请核对', keep_default_na=False).values if '请核对' in book.sheet_names else []
            return invoice_rows(kind, table.to_dict('records'), issues)
    ask = output(TITLES[kind] + '_待确认', month)
    review = pd.read_excel(ask, keep_default_na=False) if ask.exists() else pd.DataFrame()
    if kind == '支付宝':
        if not snapshot(month, kind).exists() and Path(common.RAW, 'batch2', '银行流水').exists():
            # 老月份没有留底时，只补上能与当前表逐行核实的订单依据。
            import alipay_import
            try:
                rebuilt, _ = alipay_import.build(month)
                old = alipay_rows(table, review)
                new = alipay_rows(rebuilt, pd.DataFrame())
                for r, b in zip(old, new):
                    if (r['日期'] == b['日期'] and r['对方户名'] == b['对方户名'] and
                            cents(r['金额']) == cents(b['金额']) and cents(r['余额']) == cents(b['余额'])
                            and r['我们写的摘要'] == b['我们写的摘要']):
                        for field in ('流水号', '依据', '订单公司', '银行用途'):
                            r[field] = b[field]
                return old
            except (ValueError, KeyError, OSError, AssertionError) as e:
                print(f'!! {month} 支付宝的订单依据没补齐，按导入表上的公司和金额核对（{e}）')
        return alipay_rows(table, review)
    flagged = set(review.get('导入文件行号', []))
    lookup = defaultdict(deque)
    for r in bank_data(month):
        day, _, amount, bal = key(r)
        lookup[day, amount, bal, norm_name(r['cp_name'])].append(r)
    rows = []
    for n, r in enumerate(table.to_dict('records'), 2):
        amount = cents(r['收入金额']) - cents(r['支出金额'])
        day, co = date(r['入账日期']), r['对方户名']
        hits = lookup[day, amount, cents(r['余额']), norm_name(co)]
        raw = hits.popleft() if hits else {}
        rows.append(dict(zip(BASE, [day, raw.get('ref', ''), amount/100, r['余额'], co, r['支付摘要'],
                                    '是' if n in flagged else '否', '', raw.get('purpose', ''), raw.get('type', ''),
                                    n, raw.get('page', ''), raw.get('seq', ''), '', ''])))
    if (any('三快' in r['对方户名'] for r in rows) and parsed('bank_boc.csv').is_file()
            and not snapshot(month, kind).is_file()):
        from yiqi_export import _meituan_details
        orders = _meituan_details(common.load_bank())
        lookup = {key(b): orders[int(b['bid'])] for b in bank_data(month) if int(b['bid']) in orders}
        for r in rows:
            if key(r) in lookup:
                r['订单公司'], r['说明'] = lookup[key(r)][:2]
                r['依据'] = 'meituan-order'
    return rows
