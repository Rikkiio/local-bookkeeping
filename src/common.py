import os, re, tempfile
import pandas as pd

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PARSED = os.path.join(ROOT, 'data', 'parsed')
RAW = os.path.join(ROOT, 'data', 'raw')
# 本地配置无需写入受版本控制的源文件。
OWN_NAME = os.environ.get("BOOKKEEPING_COMPANY", "示例商贸有限公司").strip().replace("（", "(").replace("）", ")").replace(" ", "")


tempfile.tempdir = os.path.join(ROOT, 'scratch', 'tmp')
os.makedirs(tempfile.tempdir, exist_ok=True)


def unlock(path):
    """清除本地副本的只读属性，允许后续更新。"""
    import stat
    files = [path] if os.path.isfile(path) else [os.path.join(d, f) for d, _, fs in os.walk(path) for f in fs]
    for p in files:
        os.chmod(p, stat.S_IREAD | stat.S_IWRITE)


def norm_name(s):
    if not isinstance(s, str):
        return ''
    s = s.replace('（', '(').replace('）', ')').replace(' ', '').replace('　', '')
    s = re.sub(r'\(个体工商户\)$', '', s)
    return s


def batch_table():
    path = os.path.join(RAW, '批次月份.csv')
    if not os.path.exists(path):
        return pd.DataFrame(columns=['目录', '月份'])
    import csv
    with open(path, encoding='utf-8-sig', newline='') as stream:
        for i, row in zip(range(10), csv.reader(stream)):
            head = [re.sub(r'\s+', '', s) for s in row]
            if '目录' in head or '月份' in head:
                for col in ('目录', '月份'):
                    if head.count(col) != 1:
                        raise ValueError(f'{path} 第{i+1}行 {col}列缺失或重名')
                d = pd.read_csv(path, skiprows=i, dtype=str, keep_default_na=False)
                d.columns = head
                for col in ('目录', '月份'):
                    d[col] = d[col].str.strip()
                return d
    raise ValueError(f'{path} 前10行找不到目录、月份列')


def batch_dirs(month):
    """这个月收到的资料在哪几个文件夹（data/raw/批次月份.csv，收资料时登记的）。"""
    d = batch_table()
    return [os.path.join(RAW, *x.split('/')) for x in d.loc[d['月份'] == month, '目录']]


WITHHELD = {}   # 月份 -> 看着像已撤回、这次先不用的文件（同名包重发时少了的销项表）


def month_files(month, word, exts, folder=False):
    """按批次登记顺序找。没写月份的归收件月，只写几月的归收件时最近的那个已到的月份。"""
    import filecmp
    batches = batch_table()
    if word == '报销' and folder:
        word = '报销|支付证明'
    out = {}
    warned = month_files.__dict__.setdefault('warned', set())
    dates = re.compile(r'(?<!\d)(?:(20\d\d)(?:年|[.-])?(0?[1-9]|1[0-2])(?:月|(?=(?:[0-3]\d)?(?!\d)))|(0?[1-9]|1[0-2])月)')

    def belongs(f, received):
        said = dates.findall(f)
        if not said:
            return received == month
        for year, m, short in said:
            if year:
                target = f'{year}-{int(m):02d}'
            else:
                y, m = map(int, (received or month).split('-'))
                target = f'{y - (int(short) > m)}-{int(short):02d}'
            if target == month:
                return True
        return False

    def look(top, received):
        for d, dirs, fs in os.walk(top):
            if not received:
                dirs[:] = [x for x in dirs if x != '换下来的旧文件' and os.path.join(d, x) not in registered]
            for f in fs:
                if (f.lower().endswith(exts) and (re.search(word, f) or (folder and re.search(word, os.path.relpath(d, top))))
                        and belongs(f, received)):
                    p = os.path.join(d, f)
                    if p in withheld:
                        continue
                    if f in out and not filecmp.cmp(out[f], p, shallow=False):
                        key = (RAW, month, f)
                        if key not in warned:
                            print(f'!! 收到两份 {f}，用较新的一份（{month}）')
                            warned.add(key)
                    out[f] = p
    registered = {os.path.join(RAW, *x.split('/')): m for x, m in batches[['目录', '月份']].values}
    withheld = set()
    # 同名整包原样重发，唯独少了销项表。普通补件（有新资料或改动）仍合并使用。
    if '.xlsx' in exts:
        for top, received in registered.items():
            match = re.fullmatch(r'(.+)_(\d+)', top)
            if not match or received < month or match[1] not in registered:
                continue
            old = match[1] if match[2] == '2' else match[1] + '_' + str(int(match[2]) - 1)
            def docs(folder):
                return {os.path.relpath(os.path.join(d, f), folder) for d, _, fs in os.walk(folder)
                        for f in fs if f.lower().endswith(('.xlsx', '.xls', '.pdf', '.jpg', '.jpeg', '.png'))}
            before, after = docs(old), docs(top)
            missing = before - after
            if (after and after < before and all(re.search('全量发票|销项', os.path.basename(f)) for f in missing)
                    and all(filecmp.cmp(os.path.join(old, f), os.path.join(top, f), shallow=False) for f in after)):
                for f in missing:
                    if not belongs(os.path.basename(f), received):
                        continue
                    # 同一收件系列里的前几次更正版也要一起停用。之后另发的补件仍可参加选表。
                    for version in range(1, int(match[2])):
                        prior = match[1] if version == 1 else f'{match[1]}_{version}'
                        if registered.get(prior) == received:
                            withheld.add(os.path.join(prior, f))
                    key = (top, f)
                    if key not in warned:
                        print(f'!! {month} 同名包重发时只少了销项表 {f}，可能已撤回。这次先不用，原件还在。如仍要入账，请把这张表单独补发')
                        warned.add(key)
        WITHHELD[month] = withheld
    if month < '2026-12':      # 兼容示例分界月以前的未登记文件，按文件名推断月份
        look(RAW, '')
    for b, received in registered.items():
        if received >= month:
            look(b, received)
    return [out[k] for k in sorted(out)]


def load_bank():
    b = pd.read_csv(os.path.join(PARSED, 'bank_boc.csv'), parse_dates=['date'], keep_default_na=False)
    b.index = b['bid'].values
    b['cp_norm'] = b['cp_name'].map(norm_name)
    return b


def load_vouchers():
    v = pd.read_csv(os.path.join(PARSED, 'vouchers.csv'), dtype=str)
    v['date'] = pd.to_datetime(v['date'])
    for c in ['dr', 'cr']:
        v[c] = v[c].astype(float)
    return v


def load_partners():
    p = pd.read_csv(os.path.join(PARSED, 'partners.csv'), dtype=str, keep_default_na=False)
    extra = os.path.join(PARSED, 'partners_new.csv')   # new_partners.py 从发票里补的新门店、新供应商
    if os.path.exists(extra):
        p = pd.concat([p, pd.read_csv(extra, dtype=str, keep_default_na=False)], ignore_index=True)
    p['norm'] = p['name'].map(norm_name)
    return p


_tax = {}


def tax_kind(date, amount):
    """保留原来的两参数入口。能唯一定位流水时也读它的用途。"""
    return tax_kind_with_basis(date, amount)[0]


def _tax_totals():
    if 'months' in _tax:
        return
    try:
        v = load_vouchers()
    except (FileNotFoundError, pd.errors.EmptyDataError):
        v = pd.DataFrame(columns=['month', 'acct_code', 'dr', 'cr'])
    _tax['months'] = set(v['month'])
    dr = (v['dr'].astype(float) * 100).round().astype(int)
    cr = (v['cr'].astype(float) * 100).round().astype(int)
    vat = v['acct_code'].isin(['22219101', '22219103', '22219104', '22219105', '22219106'])
    _tax['vat'] = cr[vat].groupby(v['month']).sum().to_dict()
    _tax['iit'] = cr[v['acct_code'] == '22219102'].groupby(v['month']).sum().to_dict()
    unit = (v['acct_code'] == '22119102') & (dr > 100000)
    personal = dr[v['acct_code'] == '12219101'].groupby(v['month']).sum()
    _tax['soc'] = {m: n + personal.get(m, 0) for m, n in dr[unit].groupby(v['month']).sum().items()}


# “退还款项”“返还款项”是退钱，“周转箱、周转袋、周转材料”是买东西，都不是借款
LOAN = r'借款|(?<![退返])还款(?!项)|(?:资金|临时|短期|流动|经营)周转|周转(?:资金|款|金|借|用)|(?:^|/)周转(?:$|/)'


def tax_period_info(purpose):
    """返回所属月份和是否需要核实。先查所属字样后的日期，避开扣款月和长编号。"""
    import unicodedata
    text = re.sub(r'\s+', '', unicodedata.normalize('NFKC', purpose))
    dates = re.compile(r'(?<!\d)(?:(20\d\d)(?:年|[-./])?(0?[1-9]|1[0-2])'
                       r'(?:月|(?:[-./]?(?:0[1-9]|[12]\d|3[01]))?(?!\d))|(0?[1-9]|1[0-2])月)(?:(?:0?[1-9]|[12]\d|3[01])[日号])?')
    marked, all_dates = [], []
    end = 0
    for m in dates.finditer(text):
        period = m[1], int(m[2] or m[3])
        gap = text[end:m.start()]
        if re.search(r'所属(?:时期|期间|期|月份?|时间|年度)?(?:为|是)?[:：从自(]*$', gap) or (
                marked and end == marked[-1][0] and re.fullmatch(r'份?[至到~—、,，和及-]+', gap)):
            marked.append((m.end(), period))
        all_dates.append(period)
        end = m.end()
    selected = [p for _, p in marked] or all_dates
    if len({m for _, m in selected}) > 1 or len({y for y, _ in selected if y}) > 1:
        return None, True
    return (selected[0][1] if selected else None), False


def tax_period(purpose):
    return tax_period_info(purpose)[0]


def tax_penalty(purpose):
    if '滞纳金' in purpose:
        social = re.search('社保|社会保险|工伤|养老保险|医疗保险|失业保险|生育保险', purpose)
        return '社保滞纳金' if social else '税款滞纳金'
    return ''


OTHER_TAX = '企业所得税|印花税|残疾人(?:就业)?保障金|残保金|房产税|土地使用税|契税|车船税|水利(?:建设)?基金|环境保护税|工会经费|文化事业建设费'


def _tax_base(date, amt, purpose):
    """金额用分。先看用途和计提数，加总社保扣款时也用这一顺序。"""
    if tax_penalty(purpose):
        return 'penalty', False
    for word, kind in [('增值税|附加税|城建税|教育费附加', 'vat'), ('个人所得税|个税', 'iit'),
                       ('工伤', 'injury'), ('社会保险|社保|养老保险|医疗保险|失业保险|生育保险', 'social')]:
        if re.search(word, purpose):
            return kind, True
    if re.search(OTHER_TAX, purpose):       # 写明是别的税，不能再按金额猜成保险费
        return 'other', False
    month = pd.Period(date, 'M')
    prev = str(month - 1)
    if amt and _tax['vat'].get(prev) == amt:
        return 'vat', True
    if amt and _tax['iit'].get(str(month - 2)) == amt:
        return 'iit', True
    if amt < 10000:
        return 'injury', True
    if amt < 20000:
        return 'social', True
    s = _tax['soc'].get(prev)
    if s and 4 * s <= 5 * amt <= 6 * s:
        return 'social', True
    if date.day <= 15 and amt < 1000000:
        return 'iit', False
    if s:
        return ('vat' if date.day <= 15 else 'unknown'), False
    return ('social' if date.day >= 20 else 'vat'), False


def _tax_rows():
    if 'rows' not in _tax:
        rows = {}
        if os.path.exists(os.path.join(PARSED, 'bank_boc.csv')):
            bank = load_bank()
            for r in bank[(bank['type'] == '实时缴税') & (bank['amount'] < 0)].itertuples():
                rows.setdefault(r.date.strftime('%Y-%m'), []).append(r)
        _tax['rows'] = rows
    return _tax['rows']


def _social_bids(month):
    """只认可核对通过且能重新凑出银行扣款的汇总表。不能按金额把另一笔同额扣款也认作社保。"""
    path = os.path.join(PARSED, f'社保汇总_{month}.csv')
    if not os.path.exists(path):
        return set()
    key = (month, os.stat(path).st_mtime_ns)
    if key in _tax:
        return _tax[key]
    _tax[key] = set()
    try:
        from parse import read_table
        d = read_table(path, ['来源', '核对', '单位部分', '个人部分'], amounts=['单位部分', '个人部分'])
        source = d['来源']
        if (d.empty or not d['核对'].eq('通过').all() or source.eq('').any()
                or source.str.contains('手工|手填|人工|手动').any()):
            return set()
        total = sum(round(x * 100) for c in ('单位部分', '个人部分') for x in d[c])
    except (OSError, ValueError, KeyError, OverflowError) as e:
        print(f'!! {os.path.basename(path)} 社保汇总表读不全，不能据此认定银行扣款，请核对原表（{e}）')
        return set()
    from link import subset_sum
    candidates = []
    for r in _tax_rows().get(month, []):
        amt = round(-r.amount * 100)
        kind, sure = _tax_base(r.date, amt, r.purpose)
        if kind == 'penalty' or (sure and kind in ('vat', 'iit')):
            continue
        candidates.append((r.bid, amt, kind))
    # 与 social.match_bank 一样，先用社保和工伤，再纳入不明税款。最后才考虑只按日期猜的税款。
    for allow in [('social', 'injury'), ('social', 'injury', 'unknown'), ('social', 'injury', 'unknown', 'vat', 'iit')]:
        hit = subset_sum([(i, a) for i, a, k in candidates if k in allow], total)
        if hit:
            _tax[key] = set(hit)
            break
    return _tax[key]


def tax_kind_with_basis(date, amount, purpose=None, bid=None):
    """返回 (税种, 是否有依据)。有流水编号的调用方传入编号和用途，区分同日同额的不同扣款。"""
    _tax_totals()
    month, amt = date.strftime('%Y-%m'), abs(round(amount * 100))
    if bid is None:
        rows = [r for r in _tax_rows().get(month, []) if r.date == date and round(-r.amount * 100) == amt]
        if len(rows) == 1:
            bid = rows[0].bid
            if purpose is None:
                purpose = rows[0].purpose
        elif purpose is None and any(tax_penalty(r.purpose) for r in rows):
            # 两参数入口不能区分同日同额的滞纳金和正常社保，均不能自动入社保。
            return 'penalty', False
    kind, sure = _tax_base(date, amt, purpose or '')
    if kind != 'penalty' and not sure and bid is not None and bid in _social_bids(month):
        return 'social', True
    return kind, sure


def tax_has_previous_month(date):
    _tax_totals()
    return str(pd.Period(date, 'M') - 1) in _tax['months']
