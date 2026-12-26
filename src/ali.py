"""支付宝账户：读支付宝导出的 Excel 账单，并用 1688 订单明细找出"支付阿里货款"背后的卖家。

1688 批量付款在支付宝里只有一笔"在线支付"（交易号以 P 开头、没有对方名称），
金额 = 同一时间付款的若干 1688 订单"实付款"之和。按付款时间 ±10 分钟找订单凑金额。
"""
import glob, os, re, unicodedata
from collections import Counter, defaultdict
from itertools import groupby
from xml.etree import ElementTree
import pandas as pd
from common import ROOT, norm_name
from link import subset_sum, different_seller_totals
from invoices import find_header, money_cents, read_table, table_dates

B2 = os.path.join(ROOT, 'data', 'raw', 'batch2')
IN, OUT, BAL = '收入（+元）', '支出（-元）', '账户余额（元）'


def _xml_rows(path):
    # 逐个读 Cell，不能只取 Data，否则空对方账户会把户名和备注都向左挪。
    ns = '{urn:schemas-microsoft-com:office:spreadsheet}'
    sheet = ElementTree.parse(path).find('.//' + ns + 'Worksheet')
    if sheet is None:
        raise ValueError('没有工作表')
    rows = []
    for line in sheet.iter(ns + 'Row'):
        cells = []
        for cell in line.findall(ns + 'Cell'):
            ix = int(cell.get(ns + 'Index', len(cells)+1))
            width = int(cell.get(ns + 'MergeAcross', 0))
            if ix + width > 16384:
                raise ValueError(f'第 {len(rows)+1} 行第 {ix} 列越界')
            cells.extend([''] * (ix - len(cells) - 1))
            data = cell.find(ns + 'Data')
            cells.append(''.join(data.itertext()).strip() if data is not None else '')
            cells.extend([''] * width)
        rows.append(cells)
    return rows


def _same_second(group, previous, following):
    """每笔从付款前余额连到付款后余额，优先沿用已还原的文件顺序。"""
    if len(group) < 2:
        return group
    edges = [(r['end'] - r['delta'], r['end']) for r in group]
    if (all(left[1] == right[0] for left, right in zip(edges, edges[1:]))
            and (previous is None or edges[0][0] == previous)
            and (following is None or edges[-1][1] == following)):
        return group
    # 余额可能绕回原值。回溯拼接闭环，避免贪心先用了最后一笔。
    available = defaultdict(list)
    for i in reversed(range(len(edges))):
        available[edges[i][0]].append(i)
    starts = Counter(x for x, _ in edges) - Counter(y for _, y in edges)
    start = next(iter(starts), previous if previous is not None else following)
    if start not in available:
        start = edges[0][0]
    stack, result = [(start, None)], []
    while stack:
        x, i = stack[-1]
        if available[x]:
            j = available[x].pop()
            stack.append((edges[j][1], j))
        else:
            stack.pop()
            if i is not None:
                result.append(i)
    result.reverse()
    if len(result) != len(group) or any(edges[i][1] != edges[j][0] for i, j in zip(result, result[1:])):
        return group
    return [group[i] for i in result]


def _chronological(rows, opening=None, closing=None, ordered=False):
    if not ordered:
        directions = [a['time'] < b['time'] for a, b in zip(rows, rows[1:]) if a['time'] != b['time']]
        if 2 * sum(directions) <= len(directions):
            rows.reverse()  # 只有一秒时先按倒序导出尝试
        rows.sort(key=lambda r: r['time'])
    out = []
    for _, items in groupby(rows, key=lambda r: r['time']):
        group = list(items)
        nxt = len(out) + len(group)
        after = rows[nxt]['end'] - rows[nxt]['delta'] if nxt < len(rows) else closing
        out.extend(_same_second(group, out[-1]['end'] if out else opening, after))
    return out


def _controls(lines):
    checks = {}
    by_line = dict(lines)
    for i, row in lines:
        text = unicodedata.normalize('NFKC', ' '.join(row)).replace('−', '-')
        # 有的汇总把标签和数字分别放在上下两行。
        below = by_line.get(i+1, ())
        for label, value in zip(row, below):
            key = re.sub(r'\s+|\(元\)|:', '', unicodedata.normalize('NFKC', label))
            if key in ('期初余额', '期末余额', '合计笔数') and money_cents(value) is not None:
                text += f' {key} {unicodedata.normalize("NFKC", value)}'
        for m in re.finditer(r'(期初余额|期末余额|合计笔数|交易总笔数|总笔数|合计|共)\s*(?:\(元\))?\s*[:=]?\s*¥?\s*([+-]?\d+(?:,\d{3})*(?:\.\d+)?)\s*(笔)?', text):
            label, value, unit = m.groups()
            if label in ('合计', '共') and not unit:
                continue
            n = money_cents(value)
            if n is not None:
                if '余额' in label:
                    checks[label] = i, n
                else:
                    checks['合计笔数'] = i, n // 100
    return checks


def _statement(path):
    rows = _xml_rows(path)
    required = ['序号', '入账时间', '支付宝交易号', '账务类型', IN, OUT, BAL, '对方名称', '商品名称', '备注']
    hdr, header = find_header(rows, required, ['支付宝流水号', '商户订单号'])
    other = list(enumerate(rows[:hdr], 1))
    records = []
    name = os.path.basename(path)
    for i, row in enumerate(rows[hdr+1:], hdr+2):
        r = dict(zip(header, row + [''] * (len(header)-len(row))))
        serial = unicodedata.normalize('NFKC', r['序号'])
        if (not re.fullmatch(r'\d+(?:\.0+)?', serial)
                and (not r['入账时间'] or not (r[IN] or r[OUT]))):
            other.append((i, row))
            continue
        r['source'], r['row_no'] = name, i
        records.append(r)
    dates = table_dates(pd.Series([r['入账时间'] for r in records], dtype=object))
    good = []
    for r, dt in zip(records, dates):
        bad = []
        if not re.fullmatch(r'\d+(?:\.0+)?', unicodedata.normalize('NFKC', r['序号'])):
            bad.append('序号')
        if pd.isna(dt):
            bad.append('入账时间')
        amounts = {}
        for k in (IN, OUT, BAL):
            blank = r[k] in ('', '-', '－')
            amounts[k] = 0 if blank and k != BAL else money_cents(r[k])
            if amounts[k] is None:
                bad.append(k)
        if not any(r[k] not in ('', '-', '－') for k in (IN, OUT)):
            bad.extend([IN, OUT])
        if bad:
            why = '、'.join(f'{k}“{r[k]}”' for k in bad)
            print(f"!! 支付宝 {name} 第 {r['row_no']} 行 {r['对方名称']} {r['入账时间']} 收入 {r[IN]} 支出 {r[OUT]} 元，{why} 没认出，这笔未读入，请核对")
            continue
        r.update(time=dt, delta=amounts[IN]-amounts[OUT], end=amounts[BAL])
        good.append(r)
    checks = _controls(other)
    good = _chronological(good, checks.get('期初余额', (0, None))[1], checks.get('期末余额', (0, None))[1])
    actual = {'合计笔数': len(good)}
    if good:
        actual.update(期初余额=good[0]['end']-good[0]['delta'], 期末余额=good[-1]['end'])
    for key, (i, value) in checks.items():
        if key in actual and actual[key] != value:
            show = lambda n: f'{n} 笔' if key == '合计笔数' else f'{n/100:,.2f} 元'
            print(f'!! 支付宝 {name} 第 {i} 行 {key}写的是 {show(value)}，按流水是 {show(actual[key])}，请核对首尾流水')
    if not good:
        raise ValueError('没有可用的流水明细')
    return good


def wording(r):
    return ''.join(str(r.get(c) or '') for c in ('对方名称', '商品名称', '备注', '商户订单号'))


def _drop_repeated(rows):
    """分段导出的账单，交界那几天常两份都有。流水号、时间、金额、余额全一样的只留一笔。"""
    seen, kept, gone = {}, [], []
    for r in rows:
        key = (str(r.get('支付宝流水号') or r.get('支付宝交易号') or ''), r['time'], r['delta'], r['end'])
        if key in seen and seen[key][0] != r['source']:
            gone.append(r)
            if len(wording(r)) > len(wording(kept[seen[key][1]])):
                kept[seen[key][1]] = r          # 用写得全的那份
            continue
        seen.setdefault(key, (r['source'], len(kept)))
        kept.append(r)
    if gone:
        print(f'!! 支付宝账单有 {len(gone)} 笔在两份文件里都有（{gone[0]["time"]:%Y-%m-%d} 起，{"、".join(sorted({str(r["source"]) for r in gone}))}），只算一次')
    return kept


def load_alipay():
    rows, failed = [], []
    for f in sorted(glob.glob(os.path.join(B2, '银行流水', '示例支付宝-*.xls'))):
        try:
            rows.extend(_statement(f))
        except Exception as e:
            failed.append(os.path.basename(f))
            print(f'!! 支付宝账单 {failed[-1]} 没读到（{e}），请检查原件')
    if not rows:
        a = pd.DataFrame(columns='aid amount balance cp_name type trade_no goods memo'.split()).assign(time=pd.Series(dtype='datetime64[ns]'))
    else:
        rows.sort(key=lambda r: r['time'])
        rows = _drop_repeated(rows)
        if any(x['source'] != y['source'] and x['time'] == y['time'] for x, y in zip(rows, rows[1:])):
            # 分段导出时，界线可能也在同一秒。此时每份内部已正序。
            rows = _chronological(rows, ordered=True)
        a = pd.DataFrame(rows)
        a['amount'] = a.pop('delta') / 100
        a['balance'] = a.pop('end') / 100
        for dest, src in zip(('cp_name', 'type', 'trade_no', 'goods', 'memo'), ('对方名称', '账务类型', '支付宝交易号', '商品名称', '备注')):
            a[dest] = a[src].replace({'-': '', '－': ''})
        a['aid'] = range(len(a))
    a.attrs['failed'] = failed
    return a


def check_balance(a):
    bad = 0
    for i in range(1, len(a)):
        if round(a.loc[i - 1, 'balance'] * 100) + round(a.loc[i, 'amount'] * 100) != round(a.loc[i, 'balance'] * 100):
            bad += 1
    return bad


def load_1688():
    fs = sorted(glob.glob(os.path.join(B2, '阿里平台', '*.xlsx')), key=os.path.getmtime, reverse=True)   # 同一个订单以最新导出的为准
    tables = []
    cols = ['订单编号', '订单付款时间', '实付款(元)', '卖家公司名']
    for f in fs:
        try:
            t = read_table(f, cols, ['订单号', '支付宝交易号', '交易单号', '交易号', '支付宝流水号', '商户订单号'])
            t['_source'] = os.path.basename(f)
            t['_row'] = t.index
            tables.append(t)
        except Exception as e:
            print(f'!! 1688 订单 {os.path.basename(f)} 没读到（{e}），请核对这份订单')
    od = pd.concat(tables, ignore_index=True) if tables else pd.DataFrame(columns=cols)
    od = od[od['订单付款时间'].notna()].copy()
    od['订单编号'] = od['订单编号'].map(str, na_action='ignore')
    od['paid'] = table_dates(od['订单付款时间'])
    od['cents'] = od['实付款(元)'].map(money_cents)
    od['seller'] = od['卖家公司名'].fillna('').astype(str).str.strip()
    bad = od['paid'].isna() | od['cents'].isna() | od['seller'].eq('') | od['订单编号'].isna()
    for _, r in od[bad].iterrows():
        print(f"!! 1688 {r['_source']} 第 {r['_row']} 行 订单编号 {r['订单编号']}、卖家公司名 {r['seller']}、订单付款时间 {r['订单付款时间']} 或实付款(元) {r['实付款(元)']} 看不清，没用来配付款，请核对")
    od = od[~bad].copy()
    od['cents'] = od['cents'].astype(int)
    od['实付款(元)'] = od['cents'] / 100
    return od.drop_duplicates('订单编号').drop(columns=['_source', '_row'], errors='ignore')


def _batch(a):
    if 'trade_no' not in a or 'type' not in a:
        return pd.Series(False, index=a.index)
    batch = (a['type'] == '在线支付') & a['trade_no'].str.startswith('P', na=False) & (a['amount'] < 0)
    return batch & ~a['cp_name'].str.contains('三快', na=False) if 'cp_name' in a else batch


def _number(x):
    if pd.isna(x):
        return ''
    return re.sub(r'\.0+$', '', unicodedata.normalize('NFKC', str(x)).strip())


def match_1688_single(a, od, used=(), issues=None):
    """单付 {aid: 订单原索引}。所有明确单号先配，然后才让无单号的付款挑最近一单。"""
    if od.empty or a.empty:
        return {}
    refs, orders = {}, {}
    fields = ['订单编号', '订单号', '支付宝交易号', '交易单号', '交易号', '支付宝流水号', '商户订单号', 'trade_no']
    for col in fields:
        if col not in od:
            continue
        for i, value in od[col].items():
            no = _number(value)
            if no:
                refs.setdefault(no, set()).add(i)
                if col == '订单编号':
                    orders[i] = no
    used = set(used)
    taken = {orders[i] for i in used if i in orders}
    seller = od['seller'].map(norm_name)
    jobs, out = [], {}
    for _, row in a[(a['amount'] < 0) & ~_batch(a)].iterrows():
        name = norm_name(row.get('cp_name', ''))
        if '三快' in name or '阿里巴巴供应链' in name:
            continue
        keys = {_number(row.get(k, '')) for k in fields}
        keys.update(k[1:] for k in list(keys) if re.fullmatch(r'T\d+', k))
        for col in ('goods', 'memo', '商品名称', '备注'):
            text = _number(row.get(col, ''))
            keys.update(re.findall(r'[a-zA-Z0-9]+(?:[-_][a-zA-Z0-9]+)*', text))
            keys.update(re.findall(r'(?:NP|T)(\d+)', text))
        exact = {i for k in keys for i in refs.get(k, ())}
        if not exact and not name:
            continue
        amount = round(-row.amount * 100)
        dist = (od['paid'] - row.time).abs()
        eligible = od.index.isin(exact) if exact else ((seller == name) & (dist <= pd.Timedelta(days=1)))
        c = dist[eligible & od['cents'].eq(amount)]
        if c.empty:
            if exact and issues is not None:
                issues[row.aid] = '1688 单号对应的订单实付金额不符，请核对 ' + '、'.join(orders.get(i, str(i)) for i in exact)
            continue
        if name and exact:
            named = c[seller.loc[c.index].eq(name)]
            if named.empty:
                if issues is not None:
                    issues[row.aid] = '1688 单号对应的卖家与付款户名不符，请核对 ' + '、'.join(od.loc[c.index, 'seller'].unique())
                continue
            c = named
        jobs.append((not exact, c.min(), row, c))
    for _, _, row, c in sorted(jobs, key=lambda job: job[:2]):
        free = [i for i in c.index if i not in used and orders.get(i) not in taken]
        if not free:
            if issues is not None:
                issues[row.aid] = '1688 同额订单已被其他付款使用，没重复配，请核对 ' + '、'.join(orders.get(i, str(i)) for i in c.index)
            continue
        nearest = c.loc[free].min()
        ties = [i for i in free if c[i] == nearest]
        if len(ties) > 1 and '货品标题' in od:
            title = str(row.get('goods', '')).strip()
            same = [i for i in ties if title and title == str(od.at[i, '货品标题']).strip()]
            ties = same or ties
        i = ties[0]
        out[row.aid] = i
        used.add(i)
        if i in orders:
            taken.add(orders[i])
        if len(ties) > 1 and issues is not None:
            options = '、'.join(orders.get(j, str(j)) for j in ties[1:])
            issues[row.aid] = f'1688 单付同额同时间，先配 {orders.get(i, i)}，其他候选 {options}，请看一眼'
    return out


def match_1688(a, od, issues=None, singles=None):
    """返回 {aid: [(卖家, 金额), ...]}"""
    return {aid: list((od.loc[hit].groupby('seller')['cents'].sum() / 100).items()) for aid, hit in match_1688_orders(a, od, issues, singles).items()}


def match_1688_orders(a, od, issues=None, singles=None):
    """返回 {aid: [od 的行号, ...]}：这笔批量付款付的是哪些订单。"""
    if singles is None:
        singles = match_1688_single(a, od)
    used, out = set(singles.values()), {}
    for r in a[_batch(a)].itertuples():
        target = round(-r.amount * 100)
        if od.empty:
            if issues is not None:
                issues[r.aid] = f'1688 没有可用订单，凑不出这笔 {target / 100:,.2f} 元，没有拆卖家，请核对'
            continue
        c = od[(~od.index.isin(used)) & ((od['paid'] - r.time).abs() <= pd.Timedelta(minutes=10))]
        c = c.assign(d=(c['paid'] - r.time).abs()).sort_values('d')
        if len(c) > 60:
            if issues is not None:
                issues[r.aid] = f'1688 附近有 {len(c)} 张订单，超过 60 张，没拆卖家，请核对这笔 {target / 100:,.2f} 元'
            continue
        if c['cents'].sum() == target:
            hit = list(c.index)
        else:
            hit = subset_sum(list(zip(c.index, c['cents'])), target, max_n=60)
        if hit:
            used |= set(hit)
            out[r.aid] = list(hit)
            if issues is not None and len(hit) < len(c) and different_seller_totals(list(zip(c.index, c['cents'], c['seller'])), hit):
                sellers = '、'.join(c.loc[hit, 'seller'].unique())
                others = '、'.join(f'{x.seller} {x.cents/100:,.2f} 元' for x in c.drop(index=hit).itertuples())
                issues[r.aid] = f'1688 付款 {target / 100:,.2f} 元，这笔不止一种凑法，请看一眼，先按时间近的订单拆给 {sellers}，其他候选 {others}'
        elif issues is not None:
            issues[r.aid] = f'1688 订单里凑不出这笔 {target / 100:,.2f} 元，没有拆卖家，请看订单'
    return out


def unsplit_reasons(a, od):
    """只列仍为整笔的批付，不把已拆但有其他凑法的付款算进来。"""
    issues = {}
    split = match_1688_orders(a, od, issues)
    return {aid: why for aid, why in issues.items() if aid not in split}


def payment_notes(a, od):
    """按支付宝 aid 取导入表的订单提醒，od 为 1688 订单。拆成多行也只记一条。"""
    issues = {}
    singles = match_1688_single(a, od, issues=issues)
    match_1688_orders(a, od, issues, singles)
    if 'cp_name' in a and a['cp_name'].str.contains('三快', na=False).any():
        match_meituan_alipay(a, issues)
    return issues


def match_meituan_alipay(a, issues=None):
    """支付宝付给美团的：商品名称里有美团订单号 → 订单明细里找店铺 → 公司。返回 {aid: 公司}"""
    from meituan import load_orders, missing_company
    od = load_orders()
    return {aid: od.at[i, 'company'] for aid, i in match_meituan_alipay_orders(a, od, issues).items()
            if not missing_company(od, i)}


def meituan_refunds(a):
    """美团退款的商品名称里带着原付款的号。原付款对上了哪家，退款就冲哪家的货款。
    返回 {aid: 公司}；找不到原付款的不返回，仍按售后退款记。"""
    mine = a['cp_name'].str.contains('三快')
    back = a[mine & (a['amount'] > 0)]
    if back.empty:
        return {}
    paid = match_meituan_alipay(a)
    number = lambda r: max(re.findall(r'\d{20,}', str(getattr(r, 'goods', ''))), key=len, default='')
    origin = {number(r): (paid[r.aid], r.time, -r.amount) for r in a[mine & (a['amount'] < 0)].itertuples()
              if r.aid in paid and number(r)}
    out = {}
    for r in back.itertuples():
        company, when, most = origin.get(number(r), ('', None, 0))
        if company and when <= r.time and round(r.amount * 100) <= round(most * 100):
            out[r.aid] = company
    return out


def match_meituan_alipay_orders(a, od, issues=None):
    """返回 {aid: od 的行号}"""
    import meituan
    from meituan import payment_orders, order_numbers, missing_company, payment_jobs
    numbers = order_numbers(od)
    od = payment_orders(od, True)
    out, used = {}, set()
    rows = a[a['cp_name'].str.contains('三快') & (a['amount'] < 0)]
    for r, refs, ids, why in payment_jobs(rows, numbers, True):
        c = od[(~od.index.isin(used)) & (od['cents'] == round(-r.amount * 100))]
        if ids:
            c = c[c.index.isin(ids)]
        elif why.startswith(meituan.NOT_LISTED):
            c = c[(c['paid'] - r.time).abs() <= pd.Timedelta(seconds=30)]
        elif refs:
            c = c.iloc[:0]
        else:
            c = c[(c['paid'] - r.time).abs() <= pd.Timedelta(minutes=10)]
        if len(c) > 1:
            distance = (c['paid'] - r.time).abs()
            c = c[distance.eq(distance.min())]
        if c.empty:
            if refs:
                why = why or '美团单号 ' + '、'.join(refs) + ' 已用过，或支付方式、金额对不上，请核对'
            else:
                why = '没找到同金额的美团支付宝订单，请核对'
        else:
            i = c.index[0]
            used.add(i)
            out[r.aid] = i
            notes = []
            if c['company'].map(norm_name).nunique() > 1:
                options = '、'.join(f'{x.订单编号} {x.company}' for x in c.iloc[1:].itertuples())
                notes.append(f"美团同金额订单有多家供应商，先配 {od.at[i, '订单编号']} {od.at[i, 'company']}，其他候选 {options}，请看一眼")
            if missing_company(od, i):
                notes.append(f"美团订单 {od.at[i, '订单编号']} 只有店铺名“{od.at[i, 'company']}”，请补公司名称")
            if 'company_issue' in od and od.at[i, 'company_issue']:
                notes.append(od.at[i, 'company_issue'])
            if not notes:
                continue
            why = '；'.join(notes)
        if issues is not None:
            issues[r.aid] = why
    return out


if __name__ == '__main__':
    a = load_alipay()
    od = load_1688()
    m = match_1688(a, od)
    mt = match_meituan_alipay(a)
    p = a[(a['type'] == '在线支付') & a['trade_no'].str.startswith('P')]
    q = a[a['cp_name'].str.contains('三快') & (a['amount'] < 0)]
    with open(os.path.join(ROOT, 'scratch', 'ali_match.txt'), 'w', encoding='utf-8') as f:
        f.write(f"支付宝 {len(a)} 笔，余额对不上 {check_balance(a)}；按月 {a['time'].dt.strftime('%Y-%m').value_counts().sort_index().to_dict()}\n")
        f.write(f"1688 订单 {len(od)}；1688 批量付款 {len(p)} 笔，对上 {len(m)} 笔（金额 {-p[p.aid.isin(m)].amount.sum():,.2f} / {-p.amount.sum():,.2f}）\n")
        f.write(f"支付宝付美团 {len(q)} 笔，对上供应商 {sum(1 for x in q.aid if x in mt)} 笔\n")
        for r in p.itertuples():
            f.write(f"{r.time} {r.amount} -> {m.get(r.aid, 'NO MATCH') if r.aid not in m else len(m[r.aid])} \n")
