"""用美团平台订单明细找出"付给北京三快"的每笔钱背后的真实供应商。

示例规则：按店铺区分，表格登记店铺对应的公司名称。
做法：银行 B2B 扣款金额 = 付款日前后几天、非支付宝支付的若干订单"订单实付"之和。
"""
import glob, os, re, unicodedata
from itertools import chain, islice
import pandas as pd
from common import ROOT, norm_name, load_partners
from link import subset_sum, different_seller_totals
from invoices import clean_header, money_cents, read_table, table_dates

DIR = os.path.join(ROOT, 'data', 'raw', 'batch2', '美团平台')


def _name(x):
    s = '' if pd.isna(x) else str(x).strip()
    return '' if norm_name(s) in ('(空白)', '空白', '(空)', '-', '总计', '合计') else s


def _same_company(a, b):
    a, b = sorted((norm_name(unicodedata.normalize('NFKC', x)) for x in (a, b)), key=len)
    return a == b or (bool(a) and b.endswith(a) and bool(re.fullmatch(r'[\u4e00-\u9fff]{1,8}市', b[:-len(a)])))


def _store_companies():
    from openpyxl import load_workbook
    path = os.path.join(DIR, '美团平台对应公司名称表.xlsx')
    store_co, warned = {}, set()
    if not os.path.exists(path):
        return store_co
    try:
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            for sheet in book.worksheets:
                # 有的表格式一直刷到了第 1048576 行。只读表头和前一万行。
                rows = sheet.iter_rows(max_row=min(sheet.max_row or 10010, 10010), values_only=True)
                titles = list(islice(rows, 10))
                if not any(_name(x) for row in titles for x in row):
                    continue
                cols, candidate = [], None
                for line, title in enumerate(titles, 1):
                    header = [clean_header(x) for x in title]
                    fields = [(j, x) for j, x in enumerate(header) if x in ('店铺', '公司名称')]
                    if not fields:
                        continue
                    candidate = line
                    # 同页可并排多组，每一组都要有且只有一个店铺和公司名称。
                    for j in range(0, len(fields), 2):
                        pair = {x: i for i, x in fields[j:j+2]}
                        if len(pair) != 2:
                            cols = []
                            break
                        cols.append((pair['店铺'], pair['公司名称']))
                    if cols:
                        break
                if not cols:
                    where = f'第 {candidate} 行' if candidate else '前 10 行'
                    print(f'!! {os.path.basename(path)} {sheet.title} {where}店铺、公司名称列缺失或重名，未用这页，请核对')
                    continue
                for n, row in enumerate(islice(chain(titles[line:], rows), 10000), line+1):
                    for j, k in cols:
                        if max(j, k) >= len(row):
                            continue
                        shop, co = _name(row[j]), _name(row[k])
                        if not shop or not co:
                            continue
                        first = store_co.setdefault(shop, co)
                        if not _same_company(first, co) and shop not in warned:
                            warned.add(shop)
                            print(f'!! {os.path.basename(path)} {sheet.title} 第 {n} 行 美团店铺“{shop}”写了两家公司，{first} 和 {co}，先按前面表里的 {first}，请核对')
        finally:
            book.close()
    except Exception as e:
        print(f'!! 美团店铺对照表没读完（{type(e).__name__}），请检查 {os.path.basename(path)}')
    return store_co


def load_orders():
    fs = sorted(glob.glob(os.path.join(DIR, '*订单明细*.xlsx')))
    required = ['订单编号', '付款时间', '店铺', '支付方式', '订单实付']
    tables = []
    for f in fs:
        try:
            t = read_table(f, required, ['交易单号', '公司名称'])
            t['_source'] = os.path.basename(f)
            t['_row'] = t.index
            tables.append(t)
        except Exception as e:
            print(f'!! 美团订单 {os.path.basename(f)} 没读到（{e}），请核对这份订单')
    od = pd.concat(tables, ignore_index=True) if tables else pd.DataFrame(columns=required)
    for col in ('交易单号', '公司名称'):
        if col not in od:
            od[col] = ''
    for col in ('订单编号', '交易单号'):
        od[col] = od[col].map(str, na_action='ignore')
    od = od[od['付款时间'].notna()].copy()
    od['paid'] = table_dates(od['付款时间'])
    od['cents'] = od['订单实付'].map(money_cents)
    bad = od['paid'].isna() | od['cents'].isna() | od['订单编号'].isna()
    for _, r in od[bad].iterrows():
        print(f"!! 美团 {r['_source']} 第 {r['_row']} 行 {r.店铺} 订单编号 {r.订单编号}、付款时间 {r.付款时间} 或订单实付 {r.订单实付} 看不清，没用来配付款，请核对")
    od = od[~bad].copy()
    od['cents'] = od['cents'].astype(int)
    od['订单实付'] = od['cents'] / 100
    store_co = _store_companies()
    od['店铺'] = od['店铺'].map(_name)
    od['公司名称'] = od['公司名称'].map(_name)
    # 订单里会计自己填过公司名称的，也补进店铺对照（如 示例电器店 → 示例电器有限公司）
    filled = od[od['公司名称'].astype(str).str.contains('公司')]
    for s, g in filled.groupby('店铺'):
        if s and g['公司名称'].map(norm_name).nunique() == 1:
            store_co.setdefault(s, g['公司名称'].mode()[0])
    od['company'] = od['店铺'].map(store_co).fillna(od['公司名称'].where(od['公司名称'] != '')).fillna(od['店铺']).astype(str)
    od['company_issue'] = ''
    for i, r in od[od['公司名称'].ne('')].iterrows():
        if _same_company(r.公司名称, r.company) or norm_name(r.公司名称) == norm_name(r.店铺):   # 有的月份这一列填的就是店铺名，等于没填
            continue
        why = (f"美团 {r['_source']} 第 {r['_row']} 行，店铺“{r.店铺}”订单 {r.订单编号} "
               f"公司名称为 {r.公司名称}，对照表为 {r.company}，已按订单，请看一眼")
        od.at[i, 'company'] = r.公司名称
        od.at[i, 'company_issue'] = why
        print(f'!! {r.paid} {r.cents/100:,.2f} 元 {why}')
    od['company'] = _full_names(od['company'])
    no, conflict = _order_conflicts(od)
    for number, rows in od[conflict].groupby(no):
        info = '、'.join(f'{r.付款时间} {r.company} {r.支付方式} {r.cents/100:,.2f} 元' for r in rows.itertuples())
        print(f'!! 美团订单 {number} 写的供应商或支付方式不一致，没用来配付款，请核对 {info}')
    return od.drop(columns=['_source', '_row'], errors='ignore')


def _full_names(names):
    """订单上的公司名常少写"××市"，往来名单里只有一家以它结尾时，用名单上的全名，亿企才认得出。"""
    try:
        p = load_partners()
    except FileNotFoundError:
        return names
    known = dict(zip(p['norm'], p['name']))
    def full(n):
        k = norm_name(n)
        hit = [] if k in known or len(k) < 8 else [v for x, v in known.items() if x.endswith(k)]
        return hit[0] if len(hit) == 1 else n
    return names.map({n: full(n) for n in names.unique()})


def _number(x):
    if pd.isna(x):
        return ''
    s = unicodedata.normalize('NFKC', str(x)).strip()
    return '' if s == '-' else re.sub(r'\.0+$', '', s)


def _order_conflicts(od):
    no = od['订单编号'].map(_number)
    channel = od['支付方式'].astype(str).str.contains('支付宝')
    conflict = (channel.groupby(no).transform('nunique') > 1) | (od['company'].map(norm_name).groupby(no).transform('nunique') > 1)
    return no, conflict


def payment_orders(od, alipay):
    """同一订单有多行商品也只能用一次。先去重再分渠道，保留原行号供整理资料用。"""
    if od.empty:
        return od.assign(paid=pd.Series(dtype='datetime64[ns]'), cents=pd.Series(dtype='int64'))
    no, conflict = _order_conflicts(od)
    unique = od[~no.duplicated(keep='last') & ~conflict]
    return unique[unique['支付方式'].astype(str).str.contains('支付宝') == alipay]


def order_numbers(od):
    numbers = {}
    for col in ('订单编号', '交易单号'):
        if col in od:
            for i, x in od[col].dropna().items():
                no = _number(x)
                if no:
                    numbers.setdefault(no, set()).add(i)
    return numbers


_ID = r'[a-zA-Z0-9]+(?:[-_][a-zA-Z0-9]+)*'
_LABEL = re.compile(r'(?:订单|交易)(?:编号|单号|号)?[\s:#=【\[-]*(' + _ID + ')')


def _payment_refs(r, numbers):
    """美团订单-后面也可能写交易单号。银行流水号、支付宝交易号只有能对上才作美团单号。"""
    refs = []
    for col in ('goods', '商品名称', 'memo', '备注', 'purpose', 'note'):
        text = _number(getattr(r, col, ''))
        marked = _LABEL.findall(text)
        if marked:
            refs.extend(marked)
        elif text in numbers or text.isdigit():
            refs.append(text)
        else:
            refs.extend(no for no in re.findall(_ID, text) if no in numbers)
    merchant = _number(getattr(r, '商户订单号', ''))
    # 商品中已明写美团单号时，商户还可能有独立的内部编号。
    if merchant and (not refs or merchant in numbers):
        refs.extend(_LABEL.findall(merchant) or [merchant])
    if not refs:
        for col in ('trade_no', '支付宝交易号', 'ref'):
            no = _number(getattr(r, col, ''))
            if no in numbers:
                refs.append(no)
    return list(dict.fromkeys(refs))


NOT_LISTED = '美团订单表里找不到订单号或交易单号'


def payment_jobs(rows, numbers, alipay):
    """先留出有单号的付款。明确缺单时保留原号，由调用方列入待确认。"""
    jobs = []
    for r in rows.itertuples():
        refs = _payment_refs(r, numbers)
        missing = [no for no in refs if no not in numbers]
        if alipay and len(missing) < len(refs):      # 商品名称里是渠道的号，备注或商户订单号里另有能查到的，以查得到的为准
            refs, missing = [no for no in refs if no in numbers], []
        ids, why = set(), ''
        if missing:
            why = NOT_LISTED + ' ' + '、'.join(missing) + '，请补订单或核对单号'
        elif refs:
            groups = [numbers[no] for no in refs]
            # 支付宝一笔对一单，中行可能一次付多张订单。
            ids = set.intersection(*groups) if alipay else set.union(*groups)
            if not ids:
                why = '美团单号 ' + '、'.join(refs) + ' 指向不同订单，请核对'
        jobs.append((r, refs, ids, why))
    return sorted(jobs, key=lambda job: (not job[2] or bool(job[3]), not job[1]))      # 号码对得上的先配


def missing_company(od, i):
    co = _name(od.at[i, 'company'])
    return not co or ('店铺' in od and co == _name(od.at[i, '店铺']))


def match(bank):
    """返回 {bid: 公司名}；对不上的不返回。"""
    od = load_orders()
    out = {}
    for bid, hit in match_orders(bank, od).items():
        cos = od.loc[hit, 'company'].unique()
        if len(cos) == 1 and not any(missing_company(od, i) for i in hit):
            out[bid] = cos[0]
    return out


def match_orders(bank, od, issues=None):
    """返回 {bid: [od 的行号, ...]}"""
    cand = payment_orders(od, False)
    numbers = order_numbers(od)
    rows = bank[(bank['type'] == 'B2B支付') & bank['cp_name'].str.contains('三快')]
    used, out = set(), {}
    for r, refs, ids, why in payment_jobs(rows, numbers, False):
        c = cand[~cand.index.isin(used)]
        if refs:
            c = c[c.index.isin(ids)]
        else:
            c = c[(c['paid'].dt.normalize() >= r.date - pd.Timedelta(days=3))
                  & (c['paid'].dt.normalize() <= r.date + pd.Timedelta(days=1))]
        c = c.assign(d=(c['paid'] - r.date).abs()).sort_values('d')
        hit = subset_sum(list(zip(c.index, c['cents'])), round(-r.amount * 100), max_n=30)
        if why or (refs and (not hit or any(numbers[no].isdisjoint(hit) for no in refs))):
            why = why or '美团单号 ' + '、'.join(refs) + ' 已用过，或支付方式、金额对不上，请核对'
            if issues is not None:
                issues[r.bid] = why
            print(f'!! {r.cp_name} {r.date:%Y-%m-%d} {r.amount:,.2f} 元，{why}')
            continue
        if hit:
            if different_seller_totals(list(zip(c.index, c['cents'], c['company'])), hit):
                continue   # 不占用猜出来的订单，交给中行待确认表
            used |= set(hit)
            out[r.bid] = list(hit)
            if issues is not None and 'company_issue' in od:
                notes = [x for x in od.loc[hit, 'company_issue'].dropna() if x]
                if notes:
                    issues[r.bid] = '；'.join(notes)
    return out
