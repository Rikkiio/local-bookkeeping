"""按凭证整理资料：每张凭证一个文件夹，报销单、发票、银行流水、订单明细都放在一起，
另外出一份合订的 PDF（凭证 + 全部资料，可以直接打印）和一张总目录。

会计做完账的月份（有凭证序时簿）按正式凭证号建；还没做完的按 AI 草稿编号建，
等序时簿来了重跑一遍就自动换成会计的凭证号。自己手工放进文件夹的东西重跑时不会丢。

用法: python src/bundle.py 2026-11   → out/凭证资料_2026-11/（和同名 zip）
"""
import contextlib, csv, glob, hashlib, io, json, os, re, shutil, sys, tempfile, unicodedata, zipfile
from collections import Counter, defaultdict
from pathlib import Path
from xml.sax.saxutils import escape
import pandas as pd
import pymupdf
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from PIL import Image
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import LongTable, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
import ali, expense_vouchers, meituan, sales, stockin
from common import ROOT, RAW, PARSED, batch_dirs, load_bank, load_partners, load_vouchers, norm_name, unlock
from intake import what, read_table, number, column_row
from link import subset_sum

BANK, ALIPAY = '10029101', '10129101'
INTERNAL = '科目调整|结转|计提|暂估|盘盈|盘亏|货损|领用|折旧|摊销|售后待处理|售后处理|售后多退|挂错科目|上月在途'
NEW = lambda no, date, summary, party='', lines=None, kind='': {
    'no': no, 'date': date, 'summary': summary, 'party': party, 'lines': lines or [], 'kind': kind,
    'docs': [], 'bids': [], 'aids': [], 'tables': [], 'notes': [], 'missing': [], 'checks': []}


def cents(x):
    if isinstance(x, str):
        x = number(x) or 0
    return round(float(x) * 100)


def dated(value, fmt='%Y-%m-%d'):
    return pd.Timestamp(value).strftime(fmt) if pd.notna(value) and value != '' else ''


def by_company(lines, debit):
    amounts = Counter()
    for _, ac, dr, cr in lines:
        if ac.startswith('1123'):
            co = norm_name(ac.split('-', 2)[-1])
            amounts[co] += (cents(dr) - cents(cr)) * (1 if debit else -1)
    return amounts


def review(v, text):
    v['review'] = True
    v.setdefault('ask', []).append(text)


def voucher_no(no):
    s = str(no).strip()
    return re.sub(r'(^|/)记-(\d+)$', lambda m: f'{m[1]}记-{int(m[2]):03d}', s)


def stock_groups(stock):
    """汇总表里记-21、记-021对应同一张。保留原分录和原表行序。"""
    groups = {}
    for no, lines, rows, pdfs in stock:
        key = voucher_no(no) if rows is not None else (no, len(groups))
        if key not in groups:
            groups[key] = (no, lines, rows, pdfs)
        else:
            _, old, prior, docs = groups[key]
            groups[key] = (key, old + lines, pd.concat([prior, rows], ignore_index=True), docs + pdfs)
    return list(groups.values())


# ====================== 一、把每种资料算好，记下它跟着哪几笔流水 ======================
def order_number(r, known):
    text = ' '.join(str(getattr(r, col, '')) for col in ('memo', '商户订单号', 'goods', 'trade_no'))
    for no in re.findall(r'\d+', text):
        if no in known:
            return no
    m = re.search(r'NP(\d{19})', text)
    return m[1] if m else ''


def order_links(a, od, issues):
    if od.empty:
        return {}
    # 合并前的支付宝模块已有逐笔 issues 参数，待确认表的对方可能是多家拼在一起的。
    import inspect
    split_notes = {}
    if not getattr(ali, 'payment_notes', None) and 'issues' in inspect.signature(ali.match_1688_orders).parameters:
        batch = ali.match_1688_orders(a, od, issues=split_notes)
    else:
        batch = ali.match_1688_orders(a, od)
    for aid in batch:
        if aid in split_notes:
            issues.setdefault(aid, split_notes[aid])
    used = {i for hit in batch.values() for i in hit}
    single = getattr(ali, 'match_1688_single', None)
    if single:
        direct = single(a, od, used=used.copy())
    else:
        # 旧版只有批付接口。先锁定写明单号的，再按同一卖家、金额和时间差分配。
        direct, jobs = {}, []
        numbers = set(od['订单编号'].astype(str))
        sellers = od['seller'].map(norm_name)
        for r in a[(a['amount'] < 0) & ~a['aid'].isin(batch)].itertuples():
            if (r.type == '在线支付' and r.trade_no.startswith('P')) or not r.cp_name:
                continue
            no = order_number(r, numbers)
            dist = (od['paid'] - r.time).abs()
            match = (od['cents'] == -cents(r.amount)) & (sellers == norm_name(r.cp_name))
            if no:
                match &= od['订单编号'].astype(str) == no
            else:
                match &= dist <= pd.Timedelta(days=1)
            for i in od.index[match & ~od.index.isin(used)]:
                jobs.append((not bool(no), dist[i], r.aid, i))
        taken = set()
        for weak, delay, aid, i in sorted(jobs):
            if aid in direct or i in taken:
                continue
            ties = [j for w, d, k, j in jobs if k == aid and d == delay and w == weak and j not in taken]
            if len(ties) > 1:
                issues[aid] = '同一卖家有几张同额订单，请看一眼，候选 ' + '、'.join(od.loc[ties, '订单编号'].astype(str))
            direct[aid] = i
            taken.add(i)
    links, owner = {}, {}
    assignments = dict(batch)
    for aid, i in direct.items():
        if aid not in batch:
            assignments[aid] = [i]
    for aid, hit in assignments.items():
        for i in hit:
            no = str(od.at[i, '订单编号'])
            if no in owner:
                issues[aid] = issues[owner[no]] = f'订单 {no} 对上了两笔付款，只归一次，请核对'
            else:
                links.setdefault(aid, []).append(i)
                owner[no] = aid
    return links


def return_freight(r):
    # 付给"杭州阿里巴巴供应链"的就是退货运费（阿里的退货服务费）
    return ('阿里巴巴供应链' in str(getattr(r, 'cp_name', '')) and r.amount < 0) or any(re.search(r'退[货件换].{0,6}(?:运费|快递费|物流费|邮费|寄件费)', str(getattr(r, c, '')))
               for c in ('goods', 'cp_name'))


def payment_reasons(month, ev):
    issues = {}
    path = Path(ROOT, 'out', f'亿企导入_支付宝_待确认_{month}.xlsx')
    if path.exists():
        t = read_table(path, ['时间', '金额', '原因'], ['金额'], optional=['对方户名'])
        for r in t.itertuples():
            if pd.notna(r.金额) and r.原因:
                key = pd.Timestamp(r.时间), cents(r.金额), norm_name(getattr(r, '对方户名', ''))
                issues.setdefault(key, []).append(str(r.原因))
    result = {}
    for r in ev.ali_m.itertuples():
        key = r.time, cents(r.amount)
        reasons = issues.get((*key, norm_name(r.cp_name))) or issues.get((*key, ''))
        if reasons:
            result[r.aid] = '、'.join(dict.fromkeys(reasons))
    return result


class Evidence:
    """当月所有资料。每一份都知道自己对应哪几行中行流水（bid）或支付宝流水（aid）。"""
    def __init__(self, month):
        self.month = month
        self.bank = load_bank()
        empty_ali = pd.DataFrame(columns=['aid', 'amount', 'type', 'trade_no', 'cp_name', 'time'])
        empty_ali['time'] = pd.to_datetime(empty_ali['time'])
        self.ali = self.read('支付宝流水', ali.load_alipay, empty_ali)
        self.ali_m = self.ali[self.ali['time'].dt.strftime('%Y-%m') == month]
        self.exp = self.read('费用凭证', lambda: expense_vouchers.build(month), {'vouchers': [], 'missing': []})
        self.od1688 = self.read('1688 订单', ali.load_1688, pd.DataFrame(columns=['订单编号', 'seller', 'cents', 'paid']))
        self.odmt = self.read('美团订单', meituan.load_orders, pd.DataFrame())
        self.reasons = self.read(f'亿企导入_支付宝_待确认_{month}.xlsx', lambda: payment_reasons(month, self), {})
        unsplit = getattr(ali, 'unsplit_reasons', None)
        if unsplit:
            self.reasons.update(self.read('1688 没拆开的原因', lambda: unsplit(self.ali, self.od1688), {}))
        self.by1688 = self.read('1688 订单匹配', lambda: order_links(self.ali, self.od1688, self.reasons), {})
        notes = getattr(ali, 'payment_notes', None)
        if notes:
            self.reasons.update(self.read('支付宝付款提醒', lambda: notes(self.ali, self.od1688), {}))
        self.mt_ali = self.read('美团支付宝付款', lambda: ali.match_meituan_alipay_orders(self.ali, self.odmt), {}) if not self.odmt.empty else {}
        self.mt_back = self.read('美团退款', lambda: ali.meituan_refunds(self.ali), {}) if not self.odmt.empty else {}
        self.mt_bank = self.read('美团中行付款', lambda: meituan.match_orders(self.bank, self.odmt), {}) if not self.odmt.empty else {}
        counts = Counter(self.mt_ali.values())
        counts.update(i for rows in self.mt_bank.values() for i in rows)
        self.repeated_mt = {i for i, n in counts.items() if n > 1}
        self.all1688 = self.read('1688 订单明细', load_1688_rows, None) if self.by1688 else None
        self.summary, self.stock = self.read('入库凭证', lambda: stockin.vouchers_of(month), (None, []))
        self.sales = self.read('收入凭证', lambda: sales.vouchers_of(month)[0], [])
        self.slips = self.read('送货单', lambda: load_slips(month), pd.DataFrame(columns=['文件', '供应商', '合计']))

    def read(self, name, fn, default):
        try:
            return fn()
        except Exception as e:
            print(f'!! {self.month} {name}没能整理，请检查原件（{e}）')
            return default

    def orders(self, bids, aids):
        """这几笔付款背后的订单，返回 [(标题, 明细表, 合计)]"""
        if not aids and not self.mt_bank:
            return []
        out = []
        rows = [i for a in aids for i in self.by1688.get(a, [])]
        if rows and self.all1688 is not None:
            no = self.od1688.loc[rows, '订单编号']
            t = self.all1688[self.all1688['订单编号'].isin(no)]
            out.append(('1688 订单明细', t, round(self.od1688.loc[rows, 'cents'].sum() / 100, 2)))
        rows = [self.mt_ali[a] for a in aids if a in self.mt_ali] + [i for b in bids for i in self.mt_bank.get(b, [])]
        if rows:
            t = self.odmt.loc[rows]
            out.append(('美团订单明细', pd.DataFrame({'订单编号': t['订单编号'].astype(str), '店铺': t['店铺'], '供应商': t['company'], '货品': t['商品名称'], '数量': t['数量'],
                                                '实付款': t['订单实付'].astype(float), '付款时间': t['付款时间'].astype(str)}), round(t['cents'].sum() / 100, 2)))
        if not aids:
            return out
        back = self.ali[self.ali['aid'].isin(aids) & (self.ali['amount'] > 0) & ~self.ali['type'].str.startswith('充值')]
        if len(back):
            idx = self.od1688.set_index('订单编号')
            rows = []
            for r in back.itertuples():
                o = order_number(r, idx.index)
                rows.append([r.time.strftime('%Y-%m-%d'), r.cp_name, o, idx.at[o, 'seller'] if o in idx.index else '', r.goods[:40], r.amount])
            out.append(('退款明细', pd.DataFrame(rows, columns=['日期', '付款人', '对应 1688 订单号', '订单的卖家', '货品', '退款金额']), round(back['amount'].sum(), 2)))
        return out


def load_1688_rows():
    """1688 订单的全部货品行（一个订单几种货的，后面几行订单号是空的，补上）。"""
    out, seen = [], set()
    cols = ['订单编号', '卖家公司名', '订单付款时间', '货品标题', '数量', '单价(元)', '实付款(元)']
    files = glob.glob(os.path.join(ali.B2, '阿里平台', '*.xlsx'))
    for f in sorted(files, key=os.path.getmtime, reverse=True):
        try:
            x = read_table(f, cols, cols[-3:]).replace({'': None})
        except Exception as e:
            print(f'!! {os.path.basename(f)} 订单明细没读到，请核对原表（{e}）')
            continue
        x['首行'] = x['订单编号'].notna()
        for c in ('订单编号', '卖家公司名', '订单付款时间'):
            x[c] = x[c].infer_objects().ffill()
        x['订单编号'] = x['订单编号'].astype(str)
        x = x[~x['订单编号'].isin(seen)]
        seen.update(x['订单编号'])
        out.append(x)
    if not out:
        return None
    x = pd.concat(out, ignore_index=True)
    return pd.DataFrame({'订单编号': x['订单编号'], '卖家': x['卖家公司名'], '货品': x['货品标题'].fillna('').astype(str).str.slice(0, 60), '数量': x['数量'], '单价': x['单价(元)'],
                         '实付款': x['实付款(元)'].where(x['首行']), '付款时间': x['订单付款时间'].astype(str)}).drop_duplicates()


def load_slips(month=None):
    """送货单每一页（delivery_ocr.py 认出来的）。"""
    f = os.path.join(PARSED, '货单.csv')
    if not os.path.exists(f):
        return pd.DataFrame(columns=['文件', '页', '供应商', '日期', '合计', 'path'])
    required = ['文件', '页', '供应商', '日期', '合计']
    with open(f, encoding='utf-8-sig', newline='') as stream:
        _, head = column_row([r for _, r in zip(range(10), csv.reader(stream))], required)
    optional = [c for c in head if c and c not in required]
    d = read_table(f, required, ['页', '合计'], optional=optional)
    for c in ('页', '合计'):
        if d[c].isna().any():
            raise ValueError(f'货单.csv 第{d[c].isna().idxmax()+1}行 {c}列为空')
    source = None
    if month:
        import delivery_ocr
        source = getattr(delivery_ocr, 'slip_source', None)
    if not source:
        names = set(d['文件'])
        where = {f: os.path.join(x, f) for x, _, fs in os.walk(RAW) for f in fs if f in names}
        d['path'] = d['文件'].map(where)
    else:
        for i, row in d.iterrows():
            try:
                path = source(row, month)
                d.at[i, 'path'] = str(path) if path else ''
            except Exception as e:
                d.at[i, 'path'] = ''
                print(f'!! {month} 货单.csv 第{i+1}行 文件列 {row["文件"]} 找不到送货单，请核对原件（{e}）')
    return d.reset_index(drop=True)


def attach_slips(v, slips, used):
    """送货单跟着进项发票走：某家公司的几张送货单加起来正好等于它这次入库的金额，就放进来。"""
    for s, ac, dr, cr in v['lines']:
        if not cr or not ac.startswith('1123'):
            continue
        co = norm_name(re.split(r'-', ac, maxsplit=2)[-1])
        mine = slips[(slips['供应商'].map(norm_name) == co) & ~slips.index.isin(used)]
        hit = subset_sum([(i, cents(x)) for i, x in mine['合计'].items()], cents(cr)) if len(mine) else None
        if hit and len(hit) == 1:
            twins = slips[(slips['供应商'].map(norm_name) == co) & (slips['合计'].map(cents) == cents(cr))]
            if len(twins) > 1:
                review(v, f'{co} 有 {len(twins)} 张同样金额 {cr:,.2f} 元的送货单（{"、".join(map(str, twins["日期"]))}），这里放的是 {slips.at[hit[0], "日期"]} 那张，请看一眼')
        for i in hit or []:
            r = slips.loc[i]
            if not isinstance(r['path'], str) or not os.path.isfile(r['path']):
                review(v, f'{co} {r["日期"]} 送货单 {r["合计"]:,.2f} 元，找不到原件 {r["文件"]}')
                continue
            if r.get('自检', '通过') != '通过':
                review(v, f'{co} {r["日期"]} 送货单第{r["页"]}页 {r["合计"]:,.2f} 元，自检没通过，请看一眼（{r["自检"]}）')
            used.add(i)
            v['docs'].append({'path': r['path'], 'page': int(r['页']), 'slip_index': i, 'kind': '送货单', 'label': f'送货单 {r["供应商"]} {r["日期"]}', 'amount': float(r['合计']),
                              'why': f'{len(hit)} 张加起来等于这家的入库金额 {cr:,.2f}', 'use': r['供应商']})


# ====================== 二、凭证清单 ======================
def invoice_refs(v):
    text = unicodedata.normalize('NFKC', ' '.join([str(v['summary']), *(str(x[0]) for x in v['lines'])]))
    return (set(re.findall(r'(?<!\d)\d{20}(?!\d)', text)) |
            set(re.findall(r'(?:发票(?:号码?|单号)?|票号)\s*[:#]?\s*([A-Za-z0-9-]*\d[A-Za-z0-9-]*)', text)))


def invoice_companies(v, sale):
    amounts = Counter()
    for _, ac, dr, cr in v['lines']:
        if ac.startswith('1122' if sale else ('1123', '2202')):
            co = ac.split('-', 2)[-1] if '-' in ac else v['party']
            if co and not re.fullmatch(r'\d+家', co):
                amounts[norm_name(co)] += (cents(dr) - cents(cr)) * (1 if sale else -1)
    return amounts


def invoice_lines(v, sale):
    """每家公司在这张凭证里各行的金额（分）。会计有时一张票写一行。"""
    each = defaultdict(list)
    for _, ac, dr, cr in v['lines']:
        if ac.startswith('1122' if sale else ('1123', '2202')):
            each[norm_name(ac.split('-', 2)[-1] if '-' in ac else v['party'])].append((cents(dr) - cents(cr)) * (1 if sale else -1))
    return each


def pick_lines(rows, v, sale):
    """会计把同一家的几张票各写一行：每一行都找得到同额的票，就返回这几张；不是这种写法或找不全返回 None。"""
    co, total = ('购买方名称', '价税合计') if sale else ('co', 'tot')
    each = {c: x for c, x in invoice_lines(v, sale).items() if len(x) > 1}
    names, amounts = rows[co].map(norm_name), rows[total].map(cents)
    picked = {}
    for c, lines in each.items():
        rest = amounts[names == c]
        picked[c] = []
        for amount in lines:
            one = rest[rest == amount]
            if one.empty:
                return None
            picked[c].append(one.index[0])
            rest = rest.drop(one.index[0])
    if not each:
        return None
    return rows.loc[[i for i in rows.index if names[i] not in picked or i in picked[names[i]]]]


def invoice_checks(v, rows, sale):
    """只比较账中确有的分录。税额或不含税金额都按分加总。"""
    specs = ([(r'^(5001|6001|5051|6051)|业务收入', '金额'), (r'^222100010099|销项税', '税额')] if sale else
             [(r'^14|库存商品|在途物资', 'net'), (r'^22219001|进项税', 'tax')])
    checks = []
    for pattern, col in specs:
        values = [(cents(cr)-cents(dr)) * (1 if sale else -1) for _, ac, dr, cr in v['lines'] if re.search(pattern, ac)]
        if values:
            checks.append(sum(values) == sum(map(cents, rows[col])))
    return checks


def match_invoice_parts(groups, vouchers, sale):
    """整张配不上的清单，按每家已记金额跨类别合并。逐张扣掉已归档行。"""
    if not groups or not vouchers:
        return groups
    co, total, no = ('购买方名称', '价税合计', '数电发票号码') if sale else ('co', 'tot', 'inv')
    pool = pd.concat([g.assign(_group=i) for i, g in enumerate(groups)], ignore_index=True)
    pool['_co'] = pool[co].map(norm_name)
    pool['_amt'] = pool[total].map(cents)
    # 写明票号的分录先处理。其它凭证不能先占这些票。
    held = set().union(*(invoice_refs(v) for v in vouchers))
    for v in sorted(vouchers, key=lambda row: not invoice_refs(row)):
        explicit = invoice_refs(v)
        if explicit and not explicit <= set(pool[no].astype(str)):
            continue
        available = pool[pool[no].astype(str).isin(explicit)] if explicit else pool[~pool[no].astype(str).isin(held)]
        hits = []
        companies = invoice_companies(v, sale)
        each = invoice_lines(v, sale)
        # 已核定的汇总表口径：合计碰巧相同但过半公司都不一样，不能据此拆挂到另一张入库凭证。
        if not sale and not explicit and len(groups) == 1 and sum(available['_amt']) == sum(companies.values()):
            firms = set(available['_co'])
            if 2 * len(firms.intersection(companies)) < len(firms):
                continue
        for name, group in available.groupby('_co', sort=False):
            if name not in companies:
                continue
            want = companies[name]
            if sum(group['_amt']) == want:
                hits.extend(group.index)
                continue
            picked, rest = [], group
            for amount in each[name] if len(each[name]) > 1 else ():
                one = rest[rest['_amt'] == amount]
                picked += list(one.index[:1])
                rest = rest.drop(one.index[:1])
            if picked and len(picked) == len(each[name]):
                hits.extend(picked)
                continue
            same = group[group['_amt'] == want]
            several = subset_sum([(i, x) for i, x in group['_amt'].items() if 0 < x < want], want) if len(same) else None
            if several:
                note = (f'{dated(v["date"])} {v["no"]} {name} {want/100:,.2f} 元，单张和几张合计都对得上，先放了 {same[no].iloc[0]}，'
                        f'请看一眼，另一种是 ' + '、'.join(group.loc[several, no].astype(str)))
                review(v, note)
                print('!! ' + note)
            if len(same) > 1 and len(companies) == 1:
                fits = [i for i in same.index if all(invoice_checks(v, same.loc[[i]], sale))]
                if fits:
                    same = same.loc[fits]
            if len(same):
                hits.append(same.index[0])
                if len(same) > 1:
                    note = f'{dated(v["date"])} {name} {want/100:,.2f} 元，有多张同额票，请看一眼，候选 ' + '、'.join(same[no].astype(str))
                    review(v, note)
                    print('!! ' + note)
        if not hits or (explicit and set(pool.loc[hits, no].astype(str)) != explicit):
            continue
        rows = pool.loc[sorted(hits)]
        amount = sum(rows['_amt'])
        complete = amount == sum(cents(line[2 if sale else 3]) for line in v['lines'])
        if not complete or not all(invoice_checks(v, rows, sale)):
            note = (f'{dated(v["date"])} {v["no"]} {v["party"] or rows[co].iloc[0]} '
                    f'已配发票 {amount/100:,.2f} 元，部分公司金额或税额对不上，请看一眼')
            review(v, note)
            print('!! ' + note)
        if sale:
            add_sales(v, '', rows)
        else:
            add_stock(v, rows, [])
        pool = pool.drop(hits)
    return [pool.loc[pool['_group'] == i, g.columns] for i, g in enumerate(groups)]


def link_stock(stock, vouchers):
    """先看摘要票号、公司及分录金额，再用汇总表上的旧编号。"""
    free = [v for v in vouchers if not v['tables'] and (re.search('入库|暂估|在途', v['summary']) or
            any(ac.startswith(('1405', '1402')) and dr for _, ac, dr, _ in v['lines']))]
    original = list(free)
    pending = stock_groups(stock)
    refs = {id(v): invoice_refs(v) for v in free}
    held = set().union(*refs.values())
    tables = [rows for _, _, rows, _ in pending if rows is not None]
    pool = pd.concat(tables, ignore_index=True) if tables else pd.DataFrame(columns=['co', 'tot'])
    while pending and free:
        matches = []
        for i, (no, lines, rows, pdfs) in enumerate(pending):
            want = sum(cents(x[3]) for x in lines)
            amounts = Counter()
            if rows is not None:
                for company, x in zip(rows['co'], rows['tot']):
                    amounts[norm_name(company)] += cents(x)
            ids = set(rows['inv'].astype(str)) if rows is not None else {p.get('number') for p in pdfs}
            for v in free:
                mentioned = refs[id(v)]
                if not mentioned <= ids or (ids & held) - mentioned:
                    continue
                if sum(cents(x[3]) for x in v['lines']) != want:
                    continue
                posted = invoice_companies(v, False)
                if rows is not None and not mentioned:      # 逐行写了每张票的金额，这份清单却不是这几张
                    want_lines = {c: Counter(x) for c, x in invoice_lines(v, False).items() if len(x) > 1}
                    if want_lines and pick_lines(pool, v, False) is not None and any(
                            Counter(cents(x) for c, x in zip(rows['co'], rows['tot']) if norm_name(c) == co) != x for co, x in want_lines.items()):
                        continue
                different = amounts and posted and amounts != posted
                if different:
                    # 已确认的个别公司名填错：九成以上金额和公司吻合就整张留着，对不上的几家点名提醒。
                    matched = sum(x for c, x in amounts.items() if posted[c] == x)
                    if want <= 0 or 10*matched < 9*want:
                        continue
                checks = invoice_checks(v, rows, False) if rows is not None else []
                same = voucher_no(no) == voucher_no(v['no'])
                score = (bool(mentioned), 2 if amounts and amounts == posted else int(bool(different)), all(checks), sum(checks), same)
                matches.append((score, i, v))
        if not matches:
            break
        score, i, v = max(matches, key=lambda x: x[0])
        tied = [(j, u) for rank, j, u in matches if rank == score and (j == i or u is v)]
        alike = [(j, u) for rank, j, u in matches if rank[:-1] == score[:-1]]
        lists, books = {i}, {id(v)}
        for _ in alike:
            lists |= {j for j, u in alike if id(u) in books}
            books |= {id(u) for j, u in alike if j in lists}
        if len(lists) > 1 and len(lists) == len(books):
            order = lambda no: int((re.findall(r'\d+', str(no)) or ['0'])[-1])
            lists = sorted(lists, key=lambda j: order(pending[j][0]))
            books = sorted((u for u in free if id(u) in books), key=lambda u: order(u['no']))
            if [voucher_no(pending[j][0]) for j in lists] != [voucher_no(u['no']) for u in books]:
                i, v, tied = lists[0], books[0], list(zip(lists, books))
        no, lines, rows, pdfs = pending[i]
        # 旧号指着另一张：那张金额也一样才说不准。金额都不同，只是会计改过编号，内容对得上就够了。
        want = sum(cents(x[3]) for x in lines)
        conflict = any(voucher_no(no) == voucher_no(u['no']) and u is not v
                       and sum(cents(x[3]) for x in u['lines']) == want and invoice_companies(u, False) == invoice_companies(v, False) for u in original)
        if score[1] == 1:
            amounts = Counter()
            for co, total in zip(rows['co'], rows['tot']):
                amounts[norm_name(co)] += cents(total)
            posted = invoice_companies(v, False)
            odd = [c for c in dict.fromkeys([*amounts, *posted]) if posted[c] != amounts[c]]
            review(v, f'发票汇总表 {no} 合计 {sum(amounts.values())/100:,.2f} 元，和凭证一样，但' +
                   f'{"、".join(odd[:6])}{" 等" if len(odd)>6 else ""} 的金额对不上，请看一眼')
        if rows is not None and (conflict or not score[2] or len(tied) > 1 or not score[1]):
            why = ('原编号和分录冲突' if conflict else '不含税金额或税额不同' if not score[2]
                   else '有多种配法' if len(tied) > 1 else '未核实公司')
            options = '、'.join(u['no'] + ' 票号' + '/'.join(pending[j][2]['inv'].astype(str))
                               for j, u in tied if pending[j][2] is not None)
            issue = (f'{dated(v["date"])} {rows["co"].iloc[0]} {sum(map(cents, rows["tot"]))/100:,.2f} 元，'
                     f'发票汇总表 {no} {why}，按内容归到 {v["no"]}，请看一眼，候选 {options}')
            print('!! ' + issue)
            for _, u in tied:
                if issue not in u.get('ask', []):
                    review(u, issue)
        add_stock(v, rows, pdfs)
        free.remove(v)
        pending.pop(i)
    parts = [(str(no), rows) for no, _, rows, _ in pending if rows is not None]
    remaining = match_invoice_parts([rows for _, rows in parts], free, False)
    unmatched = []
    for (no, _), rows in zip(parts, remaining):
        if rows.empty:
            continue
        want = sum(map(cents, rows['tot']))
        same = [v for v in free if sum(cents(x[3]) for x in v['lines']) == want]
        note = '没能配到凭证，请看一眼'
        if same:
            note = (f'{dated(same[0]["date"])} 发票汇总表 {no} {rows["co"].iloc[0]} 同额 {want/100:,.2f} 元，'
                    f'公司、金额或票号不符，{note}，候选 ' + '、'.join(v['no'] for v in same))
            print('!! ' + note)
            for v in same:
                review(v, note)
        unmatched.append((no, rows, note))
    return unmatched


def sales_candidate(v, kind, summary, g, pool=None):
    """先按应收明细核实购买方。序时簿只记了一部分门店时，保留其余门店的票。"""
    buyers = invoice_companies(v, True)
    text = ' '.join(str(s) for s, *_ in v['lines'])
    total = sum(cents(x[2]) for x in v['lines'])
    mentioned = invoice_refs(v)
    if mentioned:
        g = g[g['数电发票号码'].astype(str).isin(mentioned)]
        if set(g['数电发票号码'].astype(str)) != mentioned:
            return
    if buyers:
        g = g[g['购买方名称'].map(norm_name).isin(buyers)]
    lines = None if mentioned else pick_lines(g, v, True)
    if lines is not None:
        g = lines
    elif not mentioned and pool is not None and pick_lines(pool, v, True) is not None:
        return          # 逐行写的几张票分在别的类别里，留给后面按行配
    if not mentioned and len(buyers) == 1 and sum(map(cents, g['价税合计'])) != total:
        single = g[g['价税合计'].map(cents) == total]
        if len(single) == 1:
            g = single
    if g.empty or sum(map(cents, g['价税合计'])) != total:
        return
    per = Counter()
    for co, x in zip(g['购买方名称'], g['价税合计']):
        per[norm_name(co)] += cents(x)
    if buyers and per != buyers:
        return
    category = 2 if str(kind).strip() in text else int(summary in text)
    checks = invoice_checks(v, g, True)
    score = (bool(mentioned), bool(buyers), category, sum(checks), -checks.count(False))
    return score, g, not all(checks)


def link_sales(sales_rows, vouchers):
    free = [v for v in vouchers if not v['tables'] and ('收入' in v['summary'] or
            any(ac.startswith(('5001', '6001')) and cr for _, ac, _, cr in v['lines']))]
    remaining = {i: g for i, (_, _, _, g) in enumerate(sales_rows)}
    held = set().union(*(invoice_refs(v) for v in free))
    # 先处理线索最完整的配对，防止只有总额的凭证抢掉明确写了购买方的清单。
    while free:
        matches = []
        pool = pd.concat(remaining.values(), ignore_index=True) if remaining else None
        for i, g in remaining.items():
            kind, summary = sales_rows[i][:2]
            for v in free:
                available = g if not held or invoice_refs(v) else g[~g['数电发票号码'].astype(str).isin(held)]
                found = sales_candidate(v, kind, summary, available, pool)
                if found:
                    score, rows, conflict = found
                    matches.append((score, i, v, rows, conflict))
        if not matches:
            break
        score, i, v, rows, conflict = max(matches, key=lambda x: x[0])
        kind = sales_rows[i][0]
        tied = [(j, other, t) for rank, j, other, t, _ in matches if rank == score and
                (other is v or (i == j and not rows.index.intersection(t.index).empty))]
        if len(tied) > 1 or conflict:
            options = '、'.join(f'{other["no"]} {sales_rows[j][0]} 票号' + '/'.join(t['数电发票号码'].astype(str))
                               for j, other, t in tied)
            why = '不含税金额或税额不同' if conflict else '有多种配法'
            issue = (f'{dated(v["date"])} {"、".join(rows["购买方名称"].unique())} '
                     f'{sum(map(cents, rows["价税合计"]))/100:,.2f} 元，销项发票{why}，请看一眼，候选 {options}')
            print('!! ' + issue)
            for _, other, _ in tied:
                if issue not in other.get('ask', []):
                    review(other, issue)
        add_sales(v, kind, rows)
        remaining[i] = remaining[i].drop(rows.index)
        free.remove(v)
    match_invoice_parts(list(remaining.values()), free, True)


def check_receipt_purpose(vouchers, bank, locked=()):
    """同一户名替多家门店代付时，核实流水用途和凭证摘要是否一一对应。"""
    groups = {}
    if 'purpose' not in bank:
        return
    for v in vouchers:
        if len(v['bids']) != 1 or not any(ac.startswith('1122') and cr for _, ac, _, cr in v['lines']):
            continue
        bid = v['bids'][0]
        if bank.at[bid, 'amount'] > 0:
            key = (bank.at[bid, 'date'], bank.at[bid, 'cp_norm'], cents(bank.at[bid, 'amount']))
            groups.setdefault(key, []).append(v)
    for (day, co, amount), group in groups.items():
        if len(group) < 2:
            continue
        matches = {}
        for v in group:
            bid = v['bids'][0]
            purpose = bank.at[bid, 'purpose'].strip()
            hits = [t for t in group if purpose and purpose in t['summary']]
            if len(hits) == 1:
                matches[hits[0]['no']] = bid
        if len(matches) == len(group):
            for v in group:
                bid = matches[v['no']]
                if bid != v['bids'][0] and any(u['bids'][0] in locked for u in group):
                    issue = (f'{dated(day)} {co} {amount/100:,.2f} 元，凭证写明了流水号，照流水号归；'
                             f'但流水用途是“{bank.at[v["bids"][0], "purpose"]}”，和摘要写的店不一样，请看一眼')
                    review(v, issue)
                    print('!! ' + issue)
                elif bid != v['bids'][0]:
                    v['bids'] = [bid]
                    issue = (f'{dated(day)} {co} {amount/100:,.2f} 元，流水用途“{bank.at[bid, "purpose"]}”'
                             f'和原配对冲突，按用途归到 {v["no"]}，请核对')
                    review(v, issue)
                    print('!! ' + issue)


def reversal_pairs(bank):
    """{冲正流水: 原付款}。和中行导入表用同一套判断，对不上的那边已经提醒过，这里不重复。"""
    if 'type' not in bank or not bank['type'].eq('冲正').any():
        return {}
    from yiqi_export import _reversals
    with contextlib.redirect_stdout(io.StringIO()):
        return _reversals(bank.assign(bid=bank.index))


def link_reversals(mon, left, vouchers, net):
    """只把有原付款、同户等额反向的冲正成对放回净额为零的凭证。"""
    known = reversal_pairs(mon)
    for i in sorted(left):
        r = mon.loc[i]
        text = ' '.join(str(r.get(c, '')) for c in ('type', 'purpose', 'memo'))
        company = norm_name(r.cp_name)
        if r.amount <= 0 or not company or not re.search('冲正|退汇|退回', text):
            continue
        ref = re.search(r'(?:原(?:交易)?流水号?|原交易号|冲正流水号?)\s*[:：]?\s*([A-Za-z0-9/]+)', text)
        ref = ref or re.search(r'冲正(?:原)?(?:交易)?号?\s*[:：]?\s*([A-Za-z0-9/]+)', text)
        pairs = []
        for j in left:
            if r['type'] == '冲正' and known.get(i) != j:
                continue
            if j == i or mon.at[j, 'date'] > r.date or norm_name(mon.at[j, 'cp_name']) != company:
                continue
            if cents(mon.at[j, 'amount']) != -cents(r.amount):
                continue
            original = str(mon.at[j, 'ref']).strip()
            if r['type'] != '冲正' and ref and ref[1] not in (original, original.rsplit('/', 1)[-1]):
                continue
            for v in vouchers:
                if net(v, BANK) or not any(norm_name(x[1].split('-', 2)[-1]) == company for x in v['lines']):
                    continue
                if not (re.search('冲正|退汇|退回', v['summary'] + ''.join(x[0] for x in v['lines']))
                        or (r['type'] == '冲正' and any(x[1].startswith(BANK) for x in v['lines']))):
                    continue
                if max(abs((v['date'] - d).days) for d in (r.date, mon.at[j, 'date'])) <= 5:
                    pairs.append((j, v))
        if len(pairs) == 1:
            j, v = pairs[0]
            v['bids'].extend([j, i])
            left.difference_update([i, j])
        elif pairs:
            options = '、'.join(f'{v["no"]} {mon.at[j, "ref"]}' for j, v in pairs)
            print(f'!! {dated(r.date)} {r.cp_name} {r.amount:,.2f} 元冲正有多个候选 {options}，请核对原流水')


def real(month, ev):
    """按凭证序时簿归档。"""
    vs = load_vouchers()
    vs = vs[vs['month'] == month].copy()
    vs['vid'] = vs['vid'].map(voucher_no)
    try:
        lab = read_table(Path(PARSED, 'bank_labeled.csv'), ['bid', 'vid'], ['bid'], optional=['link_method'])
        lab.index = lab['bid'].astype(int)
    except Exception as e:
        print(f'!! {month} bank_labeled.csv 流水配对没读到，请核对（{e}）')
        lab = pd.DataFrame(columns=['bid', 'vid'])
    if 'link_method' in lab:
        ev.ambiguous = set(lab.index[lab['link_method'] == 'amount-ambiguous'])
        ev.swapped = set(lab.index[lab['link_method'] == 'amount-swapped'])
    out = {}
    for vid, g in vs.groupby('vid', sort=False):
        names = [x for x in g['aux_name'].dropna().unique() if not re.search('部$|仓$', x)]
        other = [n.split('-', 1)[1] for c, n in zip(g['acct_code'], g['acct_name']) if c.startswith('2241') and '-' in n]
        names = names or list(dict.fromkeys(other))
        v = NEW(vid.split('/')[1], g['date'].iloc[0], re.sub(r'\d{20}', '', g['summary'].value_counts().index[0]), names[0] if len(names) == 1 else f'{len(names)}家' if names else '',
                [(r.summary, f'{r.acct_code} {r.acct_name}', r.dr, r.cr) for r in g.itertuples()])
        n = re.search(r'(?<!\d)\d{20}(?!\d)', ' '.join(g['summary'].astype(str)))
        v['inv_no'] = n.group() if n else ''
        if any(line[1].startswith(ALIPAY) for line in v['lines']) and v['inv_no'] in order_mentions(v):
            v['summary'] = g['summary'].value_counts().index[0]
            v['inv_no'] = ''
        v['real'] = True
        out[vid] = v
    mon = ev.bank[ev.bank['date'].dt.strftime('%Y-%m') == month]
    for i in mon.index:
        v = out.get(voucher_no(lab.at[i, 'vid'])) if i in lab.index else None
        if v and any(line[1].startswith(BANK) for line in v['lines']):
            v['bids'].append(i)
    check_receipt_purpose(out.values(), mon, set(lab.index[lab['link_method'] == 'ref']) if 'link_method' in lab else ())
    left = set(mon.index) - {i for v in out.values() for i in v['bids']}
    net = lambda v, code: sum(cents(x[2]) - cents(x[3]) for x in v['lines'] if x[1].startswith(code)) / 100

    # 手续费：她按天（或按月）合成一张
    fee = mon[mon.index.isin(left) & mon['type'].isin(['收费', '代发收费'])]
    days = (-fee['amount'].map(cents).groupby(fee['date']).sum()).to_dict()
    for v in [v for v in out.values() if '手续费' in v['summary'] and net(v, BANK) < 0 and not v['bids']]:
        want, near = -cents(net(v, BANK)), sorted(days, key=lambda d: abs((d - v['date']).days))
        hit = [d for d in near if days[d] == want][:1] or subset_sum([(d, days[d]) for d in near], want)
        if not hit and abs(sum(days.values()) - want) < 2000:   # 全月合成一张，跨月差几块钱
            hit = list(days)
        for d in hit or []:
            v['bids'] += list(fee.index[fee['date'] == d])
            days.pop(d)
    left -= {i for v in out.values() for i in v['bids']}
    link_reversals(mon, left, out.values(), net)

    link_alipay(ev, [v for v in out.values() if any(x[1].startswith(ALIPAY) for x in v['lines'])], net)


    where = {i: v for v in out.values() for i in v['bids']}
    for x in ev.exp['vouchers']:
        v = next((where[b] for b in x['bids'] if b in where), None)
        if v is None:
            continue
        for k in ('docs', 'notes', 'missing'):
            v[k] += x[k]
        v['party'] = v['party'] or x['party']
    for v in out.values():
        if v['inv_no'] and not any(d['kind'] in ('专票', '普票') for d in v['docs']):
            v['missing'] = [m for m in v['missing'] if m[4] != '没有发票'] + [['', v['party'], v['summary'], None, f'摘要里写了发票号 {v["inv_no"]}，没给过这张发票的 PDF']]
    for m in ev.exp['missing']:
        if m[0] == '社保汇总表':
            v = next((v for v in out.values() if re.search(r'月份社保', v['summary'])), None)
            if v:
                v['missing'].append(m)
                v['docs'] += [{'path': f, 'kind': '社保汇总表', 'label': '社保汇总表', 'amount': None, 'why': '总计和扣款对不上，请看一眼', 'use': ''} for f in social_files(month)]
    ev.unmatched_stock = link_stock(ev.stock, out.values())
    link_sales(ev.sales, out.values())
    for v in out.values():
        if v['inv_no'] and any(v['inv_no'] in set(t['发票号'].astype(str)) for _, t, _ in v['tables'] if '发票号' in t):
            v['missing'] = [m for m in v['missing'] if '摘要里写了发票号' not in m[4]]
    return list(out.values())


def order_mentions(v, known=()):
    text = unicodedata.normalize('NFKC', ' '.join([str(v['summary']), *(str(x[0]) for x in v['lines'])]))
    numbers = set()
    for group in re.findall(r'(?:订单(?:号码|编?号|单号)?|单号|NP)\s*[#:]?\s*([A-Za-z0-9_-]+(?:\s*[,、/]\s*[A-Za-z0-9_-]+)*)', text):
        numbers.update(re.split(r'\s*[,、/]\s*', group))
    numbers.update(x for x in re.findall(r'[A-Za-z0-9]+(?:[-_][A-Za-z0-9]+)*', text)
                   if x in known and x != '1688')
    return numbers


def payment_orders(ev, aid):
    numbers = {str(ev.od1688.at[i, '订单编号']).strip() for i in getattr(ev, 'by1688', {}).get(aid, [])}
    if aid in getattr(ev, 'mt_ali', {}):
        numbers.add(str(ev.odmt.at[ev.mt_ali[aid], '订单编号']).strip())
    return numbers


def link_alipay(ev, vouchers, net):
    """会计的支付宝凭证 ↔ 支付宝流水。"""
    free = {r.aid: r for r in ev.ali_m.itertuples()}

    def take(v, aids):
        v['aids'] += aids
        for a in aids:
            free.pop(a)
    by_day = lambda v, c: sorted(c, key=lambda r: abs((r.time.normalize() - v['date']).days))
    sub = lambda rows, x: subset_sum([(r.aid, abs(cents(r.amount))) for r in rows], abs(cents(x)), max_n=60)
    # 先按订单和贷方公司认领退款，不能让前面的同日同额凭证先拿走。
    orders = getattr(ev, 'od1688', None)
    sellers = {} if orders is None else dict(zip(orders['订单编号'].astype(str), orders['seller']))
    refunds = {r.aid: order_number(r, sellers) for r in free.values()
               if r.amount > 0 and not r.type.startswith('充值')}
    attached = {a: payment_orders(ev, a) for a in free}
    known = set(sellers).union(*attached.values())
    for a, r in free.items():
        no = refunds.get(a) or order_number(r, known)
        if no:
            attached[a].add(no)
    # 所有明写的单号先认领。未找到、重复写在两张凭证或金额不符，都不能再靠金额凑。
    other, reserved = [], set()
    for v in vouchers:
        wanted = order_mentions(v, known)
        if not wanted:
            other.append(v)
            continue
        v['order_numbers'] = wanted
        x = net(v, ALIPAY)
        hit = []
        for no in sorted(wanted):
            pool = by_day(v, [r for r in free.values() if r.amount * x > 0 and no in attached[r.aid]])
            if not pool:
                continue
            exact = [r for r in pool if cents(r.amount) == cents(x)]
            choices = exact or pool
            first = choices[0]
            tie = [r for r in choices if abs((r.time.normalize()-v['date']).days) ==
                   abs((first.time.normalize()-v['date']).days)]
            if len(tie) > 1:
                review(v, f'{dated(v["date"])} {v["party"]} {abs(x):,.2f} 元，订单 {no} 有多笔候选，请看一眼 ' +
                       '、'.join(f'{r.time} 流水 {r.aid}' for r in tie))
            if first.aid not in hit:
                hit.append(first.aid)
        if (hit and wanted <= set().union(*(attached[a] for a in hit))
                and sum(cents(free[a].amount) for a in hit) == cents(x)):
            take(v, hit)
        else:
            reserved.update(hit)
            issue = (f'{dated(v["date"])} {v["no"]} {v["party"]} {abs(x):,.2f} 元，'
                     f'摘要订单号 {"、".join(sorted(wanted))} 没有对应的等额流水，请核对订单和付款')
            review(v, issue)
            print('!! ' + issue)
    for aid in reserved:
        free.pop(aid, None)
    vouchers = other
    for explicit in (True, False):
        for v in vouchers:
            x = net(v, ALIPAY)
            if x <= 0 or v['aids']:
                continue
            text = ' '.join(str(s) for s, *_ in v['lines'])
            hit, notes = [], []
            for _, ac, dr, cr in v['lines']:
                if not cr or ac.startswith(ALIPAY):
                    continue
                co = norm_name(ac.split('-', 2)[-1])
                def rank(r):
                    no = refunds[r.aid]
                    seller = sellers.get(no, '')
                    return (bool(no and no in text), bool(seller and norm_name(seller) == co),
                            bool(not seller and co and norm_name(r.cp_name) == co))
                pool = by_day(v, [r for r in free.values() if r.aid in refunds and r.aid not in hit])
                pool = sorted([r for r in pool if any(rank(r)) and (not explicit or rank(r)[0])],
                              key=rank, reverse=True)
                same = [r for r in pool if cents(r.amount) == cents(cr)]
                if same:
                    first = same[0]
                    hit.append(first.aid)
                    tie = [r for r in same if rank(r) == rank(first) and
                           abs((r.time.normalize()-v['date']).days) == abs((first.time.normalize()-v['date']).days)]
                    if len(tie) > 1:
                        notes.append(f'{co} 退款 {cr:,.2f} 元，有多个候选 ' +
                                     '、'.join(f'{refunds[r.aid] or r.aid} {r.time}' for r in tie))
                    if rank(first)[0] and sellers.get(refunds[first.aid]) and not rank(first)[1]:
                        notes.append(f'{co} 退款 {cr:,.2f} 元，订单 {refunds[first.aid]} 的卖家是 {sellers[refunds[first.aid]]}')
                else:
                    hit += sub(pool, cr) or []
            if hit and sum(cents(free[a].amount) for a in hit) == cents(x):
                take(v, hit)
                for note in notes:
                    issue = f'{dated(v["date"])} {v["no"]} {note}，请看一眼'
                    print('!! ' + issue)
                    review(v, issue)
    for v in vouchers:                       # 付款、充值：先看同一天
        x = net(v, ALIPAY)
        if v['aids'] or (x > 0 and re.search('退|售后', v['summary'])):
            continue
        pool = [r for r in free.values() if r.amount * x > 0 and r.time.normalize() == v['date']]
        same = [r for r in pool if cents(r.amount) == cents(x)]
        if x < 0 and len(same) > 1:
            companies = by_company(v['lines'], True)
            def match(r):
                by_seller = Counter()
                for i in getattr(ev, 'by1688', {}).get(r.aid, []):
                    by_seller[norm_name(orders.at[i, 'seller'])] += int(orders.at[i, 'cents'])
                return (bool(by_seller and by_seller == companies), norm_name(r.cp_name) in companies)
            rank = max(map(match, same))
            tied = [r for r in same if match(r) == rank]
            hit = [tied[0].aid]
            if len(tied) > 1:
                review(v, f'{dated(v["date"])} {v["party"]} {abs(x):,.2f} 元，付款有多个候选，请看一眼 ' +
                       '、'.join(f'{r.cp_name} {r.time} {"/".join(sorted(attached[r.aid])) or r.aid}' for r in tied))
        else:
            hit = sub(pool, x)
        if hit and (x < 0 or '提现' in v['summary'] or len(hit) == 1):
            take(v, hit)
    for v in vouchers:                       # 退款：照凭证里每一家的金额找
        x = net(v, ALIPAY)
        if v['aids'] or x < 0:
            continue
        hit = []
        for _, ac, dr, cr in v['lines']:
            if cr and not ac.startswith(ALIPAY):
                co = norm_name(re.split('-', ac, maxsplit=2)[-1])
                h = [r for r in by_day(v, free.values()) if r.aid not in hit and r.amount > 0 and cents(r.amount) == cents(cr) and not r.type.startswith('充值')]
                payer = lambda r: norm_name(getattr(ev, 'mt_back', {}).get(r.aid) or r.cp_name)      # 美团退款看是哪家供应商的
                h.sort(key=lambda r: payer(r) != co)
                if h:
                    hit.append(h[0].aid)
                    if len(h) > 1 or (ac.startswith('1123') and payer(h[0]) != co):
                        options = '、'.join(f'{r.cp_name} {refunds[r.aid] or r.aid}' for r in h)
                        review(v, f'{dated(v["date"])} {co} 退款 {cr:,.2f} 元，仅按金额和日期匹配，请核对候选 {options}')
                else:
                    hit += sub([r for r in free.values() if r.aid not in hit and r.amount > 0 and norm_name(r.cp_name) == co], cr) or []
        if hit and sum(cents(free[a].amount) for a in hit) == cents(x):
            take(v, hit)
    for v in vouchers:                       # 其余：整月里找最近的；还不行就是付款和退款抵掉了
        x = net(v, ALIPAY)
        if v['aids'] or not x:
            continue
        hit = sub(by_day(v, [r for r in free.values() if r.amount * x > 0]), x)
        if hit:
            take(v, hit)
    for v in vouchers:                       # 付款和退款抵掉、只记差额的
        x = net(v, ALIPAY)
        pay = [r for r in free.values() if r.amount < 0 and r.time.normalize() == v['date']]
        over = (sum(-cents(r.amount) for r in pay) + cents(x)) / 100
        if v['aids'] or x >= 0 or not pay or over <= 0:
            continue
        back = sub(by_day(v, [r for r in free.values() if r.amount > 0 and not r.type.startswith('充值')]), over)
        if back:
            take(v, [r.aid for r in pay] + back)
            v['notes'].append(f'付款 {over - x:,.2f} 减去当月退款 {over:,.2f}，凭证只记了差额')


def refund_types(month, ev):
    """支付宝导入表里的收入行不拆分，用日期、对方、金额、余额取回原摘要。"""
    refunds = [r for r in ev.ali_m.itertuples() if r.amount > 0 and not r.type.startswith('充值')]
    if not refunds:
        return {}
    import alipay_import
    path = os.path.join(ROOT, 'out', f'亿企导入_支付宝_{month}.xlsx')
    try:
        t = read_table(path, ['入账日期', '对方户名', '收入金额', '余额', '支付摘要'], ['收入金额', '余额']) if os.path.exists(path) else alipay_import.build(month)[0]
        found = {}
        for r in t[t['收入金额'].fillna(0) > 0].itertuples():
            key = (str(r.入账日期), norm_name(r.对方户名), cents(r.收入金额), cents(r.余额))
            found.setdefault(key, set()).add(r.支付摘要)
    except Exception as e:
        print(f'!! {month} {os.path.basename(path)} 没读到支付宝导入表的退款摘要，退款请逐笔确认（{e}）')
        return {}
    result = {}
    for r in refunds:
        if r.aid in getattr(ev, 'mt_back', {}):
            result[r.aid] = '美团货款退回'
            continue
        key = (r.time.strftime('%Y%m%d'), norm_name(r.cp_name), cents(r.amount), cents(r.balance))
        labels = found.get(key, set())
        if labels == {'售后退款'}:
            result[r.aid] = '美团退款' if re.search('三快|美团', r.cp_name) else '个人退款'
        elif labels == {'阿里货款退回'}:
            result[r.aid] = '卖家退款'
    return result


def unpaid_form(x):
    return not x['bids'] and any(d['kind'] == '报销单' for d in x['docs'])


def draft(month, ev):
    """会计还没做完账：按 AI 草稿。"""
    out, used = [], set()
    end = pd.Period(month).end_time.normalize()
    for x in ev.exp['vouchers']:
        if x['lines'] and not unpaid_form(x):
            v = NEW(x['no'], x['date'], x['summary'], x['party'], [(x['summary'], *l) for l in x['lines']])
            v.update({k: x[k] for k in ('docs', 'bids', 'notes', 'missing')})
            v['bids'] = list(v['bids'])
            if not dated(v['date']):
                review(v, f'{month} {v["party"]} {v["summary"]} 没有付款日期，请核对')
            out.append(v)
            used.update(x['bids'])
    mon = ev.bank[ev.bank['date'].dt.strftime('%Y-%m') == month]
    path = Path(ROOT, 'out', f'亿企导入_{month}.xlsx')
    ask = {}
    try:
        t = read_table(path, ['支付摘要'])
        if len(t) != len(mon):
            raise ValueError(f'有 {len(t)} 行，流水有 {len(mon)} 行')
        summ = dict(zip(mon.index, t['支付摘要'].replace('', '（待确认）')))
    except Exception as e:
        issue = f'{month} {path.name} 没读到有效摘要，请核对导入表（{e}）'
        print('!! ' + issue)
        summ = dict.fromkeys(mon.index, '（待确认）')
        ask = dict.fromkeys(mon.index, issue)
    f = os.path.join(ROOT, 'out', f'亿企导入_待确认_{month}.xlsx')
    if os.path.exists(f):
        try:
            todo = read_table(f, ['导入文件行号', '原因'], ['导入文件行号'])
            for j, n, why in todo.itertuples():
                if pd.isna(n) or int(n) != n or not 2 <= n <= len(mon)+1:
                    raise ValueError(f'第{j+1}行 导入文件行号列有误')
                ask[mon.index[int(n)-2]] = why
        except Exception as e:
            print(f'!! {month} {os.path.basename(f)} 待确认行没读全，请核对（{e}）')
    for i in mon.index:                      # 付错又冲正的，跟着那个人的报销走
        if i not in used and summ[i] == '报销员工各项费用':
            v = next((v for v in out if norm_name(v['party']) == mon.at[i, 'cp_norm']), None)
            if v:
                v['bids'].append(i)
                used.add(i)
                if '付错' not in ''.join(v['notes']):
                    v['notes'].append('流水里还有付错又冲正的，也标出来了')
    groups = {}
    for i in mon.index:
        if i in used:
            continue
        s, d = summ[i], mon.at[i, 'date']
        k = (('收', d, '收到货款') if s == '收到货款' else ('付', d, '支付货款') if re.match('支付.+(货款|（阿里）)', s) else ('银', end, '支付银行手续费') if s == '支付手续费'
             else ('银', end, f'支付{int(month[-2:])}月提现公户支付宝') if s == '银行互转' else ('银', d, re.sub('^工资退回$', '支付工资', s) if not re.match(r'支付\d+月工资|工资退回', s) else '支付工资'))
        groups.setdefault(k, []).append(i)
    n = 0
    for (a, d, s), bids in sorted(groups.items(), key=lambda x: ('收付银'.index(x[0][0]), x[0][1])):
        n += a == '银'
        names = list(dict.fromkeys(mon.loc[bids, 'cp_name']))
        v = NEW(f'{a}-{d:%m%d}' if a != '银' else f'银-{n:02d}', d, s, names[0] if len(names) == 1 else f'{len(names)}家', kind={'收': '收款', '付': '付款', '银': ''}[a])
        v['bids'] = bids
        v['summ'] = {i: summ[i] for i in bids}
        v['ask'] = list(dict.fromkeys(f'{mon.at[i, "cp_name"][:14]} {abs(mon.at[i, "amount"]):,.2f}：{ask[i]}' for i in bids if i in ask))
        out.append(v)

    # 支付宝：1688、美团各按天合并，退款按导入表的性质分开。
    from alipay_vouchers import Names, AFTER_SALE
    vs = load_vouchers()
    names = Names(vs[vs['month'] < month], load_partners())
    acct = lambda n: names.get(n) or f'1123 预付账款-(新增)-{n}'
    g, refunds = {}, refund_types(month, ev)
    for r in ev.ali_m.itertuples():
        d = r.time.normalize()
        k = (('1688', d) if r.aid in ev.by1688 else ('充值', end) if r.type.startswith('充值') else ('美团', d) if r.aid in ev.mt_ali else (refunds.get(r.aid, '待核对退款'), end) if r.amount > 0 else
             ('运费' if return_freight(r) else '美团未配' if re.search('三快|美团', r.cp_name) else '其他', d))
        g.setdefault(k, []).append(r)
    for n, ((k, d), rows) in enumerate(sorted(g.items(), key=lambda x: x[0][1]), 1):
        amt = sum(cents(r.amount) for r in rows) / 100
        lines, s = [], {'1688': '支付阿里货款', '充值': '中行转入支付宝', '运费': '支付阿里退货快递费',
                        '其他': '支付阿里货款（订单没对上）', '美团未配': '支付美团货款（订单没对上）'}.get(k, k)
        if k == '1688':
            per = ev.od1688.loc[[i for r in rows for i in ev.by1688[r.aid]]].groupby('seller', sort=False)['cents'].sum() / 100
            lines = [(s, acct(c), x, 0.0) for c, x in per.items()] + [(s, '10129101 其他货币资金-支付宝', 0.0, -amt)]
        elif k == '美团':
            per, spelling = Counter(), {}
            for r in rows:
                co = ev.odmt.at[ev.mt_ali[r.aid], 'company']
                per[spelling.setdefault(norm_name(co), co)] -= cents(r.amount)
            lines = [(f'支付{stockin_short(co)}货款', acct(co), x / 100, 0.0) for co, x in per.items()]
            s = ','.join(l[0] for l in lines)
            lines.append((s, '10129101 其他货币资金-支付宝', 0.0, -amt))
        elif k in ('卖家退款', '个人退款', '美团退款', '美团货款退回'):
            s = {'卖家退款': '阿里货款退回', '美团货款退回': '货款退回'}.get(k, '售后退款')
            lines = [(s, '10129101 其他货币资金-支付宝', amt, 0.0)]
            per = Counter()
            for r in rows:
                per[acct(r.cp_name) if k == '卖家退款' else acct(ev.mt_back[r.aid]) if k == '美团货款退回' else AFTER_SALE] += cents(r.amount)
            lines += [(s, ac, 0.0, x / 100) for ac, x in per.items()]
        who = (getattr(ev, 'mt_back', {}).get(rows[0].aid) or rows[0].cp_name) if len(rows) == 1 else f'{len(rows)}笔'
        if k == '1688' or k == '美团':
            who = next(iter(per)) if k == '美团' and len(per) == 1 else f'{len(lines) - 1}家'
        v = NEW(f'支-{n:02d}', d, s, who, lines, '支付宝')
        v['aids'] = [r.aid for r in rows]
        if k == '待核对退款':
            for r in rows:
                review(v, f'{r.time:%Y-%m-%d} {r.cp_name} 退回 {r.amount:,.2f} 元，支付宝导入表没有认出是什么退款')
        if k == '充值':
            v['notes'].append('钱是从中行转进来的，中行那边已经有凭证，这里不用再做一张')
        out.append(v)
    for no, lines, rows, pdfs in stock_groups(ev.stock):
        m = re.search(r'\d+', str(no))
        v = NEW(f'记-{int(m.group()):03d}' if m else f'入-{no}', end, lines[0][0] if len({x[0] for x in lines}) == 1 else lines[-1][0], '', lines, '入库')
        if m:
            v['notes'].append('凭证号是发票汇总表上写的')
        add_stock(v, rows, pdfs)
        out.append(v)
    for n, (kind, summ_, lines, g) in enumerate(ev.sales, 1):
        v = NEW(f'销-{n:02d}', end, f'{summ_}（{kind}）', f'{g["购买方名称"].nunique()}家', [(summ_, *l) for l in lines], '收入')
        add_sales(v, kind, g)
        out.append(v)
    return out


def social_files(month):
    from social import find_files
    return [f for fs in find_files(month) for f in fs]


def stockin_short(co):
    from generate import short_name
    return short_name(co)


def add_stock(v, rows, pdfs):
    if rows is not None:
        t = rows[['kind', 'sup', 'co', 'inv', 'net', 'tax', 'tot']].copy()
        t.columns = ['类型', '供应商', '开票公司', '发票号', '金额', '税额', '价税合计']
        v['tables'].append(('发票清单', t, sum(map(cents, t['价税合计'])) / 100))
    v['docs'] += [{'path': p['path'], 'kind': p['kind'], 'label': f'{p["kind"]}_{p["seller"]}_{p["total"]:.2f}', 'amount': p['total'], 'why': '开票公司和月份', 'use': '雪糕入库'} for p in pdfs]


def add_sales(v, kind, g):
    v['tables'].append(('销项发票清单', pd.DataFrame({'门店': g['门店名称'].fillna(''), '购买方': g['购买方名称'], '发票号': g['数电发票号码'], '开票日期': g['开票日期'].astype(str).str[:10],
                                                  '金额': g['金额'], '税额': g['税额'], '价税合计': g['价税合计']}), sum(map(cents, g['价税合计'])) / 100))


# ====================== 三、核对、定状态 ======================
def finish(v, ev):
    if not v['party']:   # 凭证里没写对方的，看银行流水是谁
        names = [x for x in dict.fromkeys(ev.bank['cp_name'][v['bids']]) if x and '代理支库' not in x]
        v['party'] = names[0] if len(names) == 1 else ''
    net = lambda code: sum(cents(x[2]) - cents(x[3]) for x in v['lines'] if x[1].startswith(code)) / 100
    say = lambda ok, text: v['checks'].append((ok, text))
    several = []
    if v['aids']:
        for r in ev.ali[ev.ali['aid'].isin(v['aids'])].itertuples():
            if r.amount >= 0 or r.type.startswith('充值') or return_freight(r):
                continue
            missing = r.aid not in ev.by1688 and r.aid not in ev.mt_ali
            why = getattr(ev, 'reasons', {}).get(r.aid)
            if missing or why:
                issue = (f'{r.time:%Y-%m-%d %H:%M:%S} {r.cp_name or "平台付款"} {-r.amount:,.2f} 元，'
                         + (why or '订单没对上，请补订单或核对卖家和付款时间'))
                if v.get('real') and not missing and '不止一种凑法' in why and '；' not in why:
                    several.append(issue)      # 等下和会计账上各家的金额比，都对得上就不用问了
                    continue
                review(v, issue)
                print('!! ' + issue)
    for i in v['bids']:
        if i in getattr(ev, 'swapped', ()) or ('link_method' in ev.bank and ev.bank.at[i, 'link_method'] == 'amount-swapped'):
            r = ev.bank.loc[i]
            review(v, f'{r.date:%Y-%m-%d} {r.cp_name} {abs(r.amount):,.2f} 元，两家金额可能对调，请看一眼')
        if i in getattr(ev, 'ambiguous', ()) or ('link_method' in ev.bank and ev.bank.at[i, 'link_method'] == 'amount-ambiguous'):
            r = ev.bank.loc[i]
            review(v, f'{r.date:%Y-%m-%d} {r.cp_name} {abs(r.amount):,.2f} 元，这笔只凭金额对上，还有别家同样的金额')
    for code, ids, name in ((BANK, v['bids'], '中行流水'), (ALIPAY, v['aids'], '支付宝流水')):
        has = any(x[1].startswith(code) for x in v['lines'])
        if not ids and not has:
            continue
        src = ev.bank['amount'] if code == BANK else ev.ali.set_index('aid')['amount']
        s = sum(cents(src[i]) for i in ids) / 100
        if ids and has:
            ok = cents(s) == cents(net(code))
            say(ok, f'{name} {len(ids)} 笔，合计 {abs(s):,.2f}' + ('，和凭证一致' if ok else f'，凭证是 {abs(net(code)):,.2f}'))
        elif ids:
            say(True, f'{name} {len(ids)} 笔，合计 {abs(s):,.2f}')
        elif has and net(code):
            say(False, f'没找到对应的{name}')
    forms = [d for d in v['docs'] if d['kind'] == '报销单']
    if forms and v['bids']:
        s, p = sum(cents(d['amount']) for d in forms), -sum(cents(ev.bank['amount'][i]) for i in v['bids'])
        say(s == p, f'报销单 {len(forms)} 张，合计 {s/100:,.2f}，' + ('和付款一致' if s == p else f'付款是 {p/100:,.2f}'))
    try:
        v['tables'] += ev.orders(v['bids'], v['aids'])
    except Exception as e:
        issue = f'{v["no"]} {dated(v["date"])} {v["party"]} 订单明细没能整理，请核对原表（{e}）'
        print('!! ' + issue)
        review(v, issue)
    if net(ALIPAY) < 0:
        actual = {str(no).strip() for _, t, _ in v['tables'] if '订单编号' in t for no in t['订单编号']}
        expected = v.get('order_numbers') or order_mentions(v, actual)
        if expected and expected != actual:
            issue = (f'{dated(v["date"])} {v["no"]} {v["party"]} {abs(net(ALIPAY)):,.2f} 元，'
                     f'摘要订单号 {"、".join(sorted(expected))}，附件订单号 {"、".join(sorted(actual)) or "缺失"}，请核对')
            say(False, issue)
            if v['aids']:
                print('!! ' + issue)
    mt = [ev.mt_ali[a] for a in v['aids'] if a in ev.mt_ali] + [i for b in v['bids'] for i in ev.mt_bank.get(b, [])]
    for i in dict.fromkeys(mt):
        if i in getattr(ev, 'repeated_mt', ()):
            r = ev.odmt.loc[i]
            review(v, f'{dated(v["date"])} {r["company"]} 的美团订单 {r["订单编号"]} {float(r["订单实付"]):,.2f} 元，对上了不止一笔付款，请看一眼')
    def paid_to(orders):
        return -sum(map(cents, ev.ali.loc[ev.ali['aid'].isin([a for a in v['aids'] if a in orders]), 'amount']))
    paid = {}
    if v['aids'] or mt:
        paid = {'1688 订单明细': paid_to(ev.by1688),
                '美团订单明细': paid_to(ev.mt_ali) - sum(cents(ev.bank['amount'][b]) for b in v['bids'] if b in ev.mt_bank)}
    ordered = Counter()
    for name, t, s in v['tables']:
        want = paid.get(name, {'发票清单': sum(cents(x[3]) for x in v['lines']), '销项发票清单': sum(cents(x[2]) for x in v['lines'])}.get(name, cents(s)))
        unit = {'1688 订单明细': '订单编号', '美团订单明细': '订单编号', '发票清单': '发票号', '销项发票清单': '发票号'}.get(name)
        ok = cents(s) == want
        say(ok, f'{name} {t[unit].nunique() if unit else len(t)} 条，合计 {s:,.2f}' + ('' if name == '退款明细' else '，和凭证一致' if ok else f'，凭证是 {want/100:,.2f}'))
        if name in paid and v['lines']:
            for co, x in zip(t['供应商' if name == '美团订单明细' else '卖家'], t['实付款']):
                if pd.notna(x):
                    ordered[norm_name(co)] += cents(x)
    settled = bool(ordered)
    if ordered:
        posted, other = by_company(v['lines'], True), Counter()   # other：同一张凭证里不靠订单、直接付给这家的，和这家退回来的
        for b in v['bids']:
            if b not in ev.mt_bank:
                other[ev.bank.at[b, 'cp_norm']] -= cents(ev.bank.at[b, 'amount'])
        for r in ev.ali[ev.ali['aid'].isin(v['aids'])].itertuples():
            if r.aid not in ev.by1688 and r.aid not in ev.mt_ali:
                other[norm_name(getattr(ev, 'mt_back', {}).get(r.aid) or r.cp_name)] -= cents(r.amount)
        same = lambda a, b: a == b or (min(len(a), len(b)) >= 8 and (a.endswith(b) or b.endswith(a)))   # 订单上常少写"××市"
        for co in ordered:
            have = sum(c for n, c in posted.items() if same(n, co)) - sum(c for n, c in other.items() if same(n, co))
            if ordered[co] != have:
                settled = False
                say(False, f'{dated(v["date"])} {co} 订单 {ordered[co]/100:,.2f} 元，凭证里这家只有 {have/100:,.2f} 元，看看是不是挂到别家了')
    for issue in several if not settled else ():
        review(v, issue)
        print('!! ' + issue)
    if v['lines']:
        v['amount'] = abs(net(BANK)) or abs(net(ALIPAY)) or sum(cents(x[2]) for x in v['lines']) / 100
    else:
        bank_amount = sum(cents(ev.bank.at[i, 'amount']) for i in v['bids'])
        ali_amount = sum(map(cents, ev.ali.loc[ev.ali['aid'].isin(v['aids']), 'amount'])) if v['aids'] else 0
        v['amount'] = abs(bank_amount + ali_amount) / 100
    if not v['kind']:
        s = v['summary']
        v['kind'] = next((k for k, p in (('收款', '收到货款'), ('手续费', '手续费'), ('支付宝', '阿里|支付宝|提现'), ('入库', '入库|冲暂估|在途'), ('收入', '收入'), ('费用', '报销|配送|租金|水电|外包|体检|物料|电信|设备'),
                                        ('税、社保', '个税|增值税|税金|社保|公积金'), ('工资', '工资'), ('付款', '支付.*货款'), ('内部结转', INTERNAL)) if re.search(p, s)), '其他')
        if v['aids']:
            v['kind'] = '支付宝'
    # 按类型看应该有什么资料，一样都没有的记成缺
    want = {'费用': '没给过报销单或发票', '工资': '没给过工资表', '收入': '没给过销项发票清单', '入库': '没给过发票清单或发票'}.get(v['kind'])
    if want and not v['docs'] and not v['tables'] and not v['missing'] and not re.search(INTERNAL + '|退回', v['summary']):
        v['missing'].append(['', v['party'], v['summary'], None, want])
    bad = any(not ok for ok, t in v['checks'])
    for m in v['missing']:
        say(False, '缺：' + ('，'.join(x for x in (m[2] + (f' {m[3]:,.2f}' if m[3] else ''), m[4]) if x) if m[2] != v['summary'] else m[4]))
    v['notes'] = v.get('ask', []) + v['notes']
    # 标了"看一眼"的单据要说清楚是哪几张、为什么，不能让会计自己猜
    odd = {}
    for d in v['docs']:
        if '看一眼' in d['why'] and d['kind'] != '社保汇总表' and not any(d['why'] in n for n in v['notes']):
            odd.setdefault(re.sub('，?请看一眼', '', d['why']), []).append(d['label'].replace('_', ' '))
    for why, labels in odd.items():
        v['notes'].append(f'{len(labels)} 张{why}，请看一眼：{"、".join(labels[:3])}{" 等" if len(labels) > 3 else ""}')
    v['state'] = ('对不上' if bad else '看一眼' if v.get('review') else '缺资料' if v['missing'] else '看一眼' if v.get('ask') or any('看一眼' in d['why'] for d in v['docs'])
                  else '齐' if v['docs'] or v['tables'] or v['bids'] or v['aids'] else '内部结转')


# ====================== 四、出 PDF ======================
def _pdf_fonts():
    # 如果未安装微软雅黑，使用 ReportLab 内置的中文 CID 字体描述。
    folder = Path(os.environ.get('WINDIR', '')) / 'Fonts'
    paths = [folder / f for f in ('msyh.ttc', 'msyhbd.ttc')]
    if all(f.is_file() for f in paths):
        for name, path in zip(('YH', 'YHB'), paths):
            pdfmetrics.registerFont(TTFont(name, str(path), subfontIndex=0))
        return 'YH', 'YHB'
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont
    pdfmetrics.registerFont(UnicodeCIDFont('STSong-Light'))
    return 'STSong-Light', 'STSong-Light'


BODY_FONT, BOLD_FONT = _pdf_fonts()
GREY, LINE = colors.HexColor('#666666'), colors.HexColor('#bbbbbb')
ST = lambda size=9, font=BODY_FONT, color=colors.black, align=0: ParagraphStyle('s', fontName=font, fontSize=size, leading=size * 1.45, textColor=color, alignment=align, wordWrap='CJK')
money = lambda x: '' if x is None or pd.isna(x) or abs(x) < 0.005 else f'{x:,.2f}'


def grid(head, rows, widths, right=(), size=8):
    b, h, r = ST(size), ST(size, BOLD_FONT), ST(size, align=2)
    def cell(j, c):
        value = '' if c is None else str(c)
        # 放得下的单行文字不需要每次分页都重新解析、断行。
        if (not re.search(r'\s\s|[\r\n\t]|^\s|\s$', value)
                and pdfmetrics.stringWidth(value, BODY_FONT, size) <= widths[j] - 12):
            return value
        return Paragraph(escape(value), r if j in right else b)

    data = [[Paragraph(escape(x), h) for x in head]] + [[cell(j, c) for j, c in enumerate(row)] for row in rows]
    t = LongTable(data, colWidths=widths, repeatRows=1)
    t.setStyle(TableStyle([('FONT', (0, 0), (-1, -1), pdfmetrics.getFont(BODY_FONT).fontName, size, b.leading)] +
                          [('ALIGN', (j, 1), (j, -1), 'RIGHT') for j in right]))
    t.setStyle(TableStyle([('GRID', (0, 0), (-1, -1), 0.4, LINE), ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#f0f0f0')), ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                           ('TOPPADDING', (0, 0), (-1, -1), 2.2), ('BOTTOMPADDING', (0, 0), (-1, -1), 2.2)]))
    return t


def pdf_bytes(story, size=A4):
    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=size, leftMargin=14 * mm, rightMargin=14 * mm, topMargin=12 * mm, bottomMargin=12 * mm).build(story)
    return buf.getvalue()


def cover(v, ev, is_real):
    w = A4[0] - 28 * mm
    s = [Table([[Paragraph(f'<font name="{BOLD_FONT}" size="17">{escape(v["no"])}</font>　<font name="{BOLD_FONT}" size="13">{escape(v["summary"])}</font>', ST(13)),
                 Paragraph(escape('会计的凭证号' if is_real else 'AI 草稿编号，以亿企为准'), ST(8, color=GREY, align=2))]], colWidths=[w * .74, w * .26], style=[('VALIGN', (0, 0), (-1, -1), 'BOTTOM')]),
         Paragraph(escape(f'{dated(v["date"])}　{v["party"]}　金额 {v["amount"]:,.2f}'), ST(9.5, color=GREY)), Spacer(1, 3 * mm)]
    if v['lines']:
        rows = [[a, b, money(c), money(d)] for a, b, c, d in v['lines']]
        rows.append(['合计', '', f'{sum(x[2] for x in v["lines"]):,.2f}', f'{sum(x[3] for x in v["lines"]):,.2f}'])
        s.append(grid(['摘要', '科目', '借方', '贷方'], rows, [w * .24, w * .44, w * .16, w * .16], (2, 3)))
    elif v['bids']:
        b = ev.bank.loc[v['bids']]
        rows = [[f'{r.date:%m-%d}', r.cp_name or r.type, v.get('summ', {}).get(r.Index, ''), money(r.amount if r.amount > 0 else None), money(-r.amount if r.amount < 0 else None)] for r in b.itertuples()]
        s.append(grid(['日期', '对方户名', '摘要', '收入', '支出'], rows, [w * .09, w * .39, w * .24, w * .14, w * .14], (3, 4)))
    elif v['aids']:
        a = ev.ali[ev.ali['aid'].isin(v['aids'])]
        s.append(grid(['日期', '对方', '收入', '支出'], [[f'{r.time:%m-%d}', r.cp_name or r.type, money(r.amount if r.amount > 0 else None), money(-r.amount if r.amount < 0 else None)] for r in a.itertuples()],
                      [w * .12, w * .56, w * .16, w * .16], (2, 3)))
    if v['docs']:
        s += [Spacer(1, 4 * mm), Paragraph('资料清单', ST(10.5, BOLD_FONT)), Spacer(1, 1 * mm),
              grid(['', '资料', '金额', '对应', '怎么对上的'], [[k, d['label'].replace('_', ' '), money(d['amount']), d['use'], d['why']] for k, d in enumerate(v['docs'], 1)],
                   [w * .05, w * .37, w * .13, w * .22, w * .23], (2,), 7.5)]
    if v['checks'] or v['notes']:
        s += [Spacer(1, 4 * mm), Paragraph('核对', ST(10.5, BOLD_FONT)), Spacer(1, 1 * mm)]
        s += [Paragraph(('√　' if ok else f'<font name="{BOLD_FONT}" color="#c00000">！　') + escape(t) + ('' if ok else '</font>'), ST(8.5)) for ok, t in v['checks']]
        s += [Paragraph('·　' + escape(t), ST(8.5, color=GREY)) for t in dict.fromkeys(v['notes'])]
    return pdf_bytes(s)


WIDTH = {'订单编号': 34, '发票号': 34, '卖家': 46, '货品': 74, '供应商': 34, '开票公司': 58, '购买方': 62, '门店': 52, '店铺': 34, '付款时间': 30, '对应 1688 订单号': 34, '订单的卖家': 48, '付款人': 48}


def table_pdf(title, t, total):
    size = landscape(A4)
    w = [WIDTH.get(c, 19) for c in t.columns]
    k = (size[0] - 28 * mm) / sum(w)
    right = [j for j, c in enumerate(t.columns) if re.search('金额|税额|合计|单价|实付款|数量', c)]
    show = lambda c, x: '' if x is None or (isinstance(x, float) and pd.isna(x)) else f'{x:,.0f}' if c == '数量' and float(x) == int(x) else f'{x:,.2f}' if isinstance(x, float) else str(x)
    rows = [[show(c, x) for c, x in zip(t.columns, r)] for r in t.values.tolist()]
    return pdf_bytes([Paragraph(escape(f'{title}　合计 {total:,.2f}'), ST(12, BOLD_FONT)), Spacer(1, 2 * mm), grid(list(t.columns), rows, [x * k for x in w], right, 6.5)], size)


class Statement:
    """中行对账单：抽出某几页，把这张凭证的行标黄。"""
    def __init__(self, bank):
        self.bank, self.docs, self.rows = bank, {}, {}
        self.last = {}
        if 'page_end' not in bank and {'src', 'page', 'seq'} <= set(bank):
            self.last = bank.groupby(['src', 'page'])['seq'].last().to_dict()

    def where(self, src, page):
        if src not in self.docs:
            self.docs[src] = pymupdf.open(stream=Path(RAW, '银行流水', src).read_bytes(), filetype='pdf')
        if (src, page) not in self.rows:
            rows, cur = {}, None
            lines = [l for b in self.docs[src][int(page) - 1].get_text('dict')['blocks'] if b['type'] == 0 for l in b['lines']]
            for l in sorted(lines, key=lambda l: l['bbox'][0]):       # 页面是横过来的：x 是行的上下位置
                t = ''.join(s['text'] for s in l['spans'])
                m = re.match(r'\s*\|\s*(\d*)\s*\|', t)
                if not m:
                    cur = None if '──' in t else cur
                elif m.group(1):
                    cur = int(m.group(1))
                    rows[cur] = pymupdf.Rect(l['bbox'])
                elif re.match(r'\s*\|\s*\|\s*\|', t):
                    # 页首尚无序号的行接在上一页末笔之后。
                    if cur is None and rows and None not in rows:
                        continue
                    rows.setdefault(cur, pymupdf.Rect(l['bbox']))
                    rows[cur] |= pymupdf.Rect(l['bbox'])
            self.rows[(src, page)] = rows
        return self.docs[src], self.rows[(src, page)]

    def add(self, out, bids):
        pages, errors = {}, []
        for row in self.bank.loc[bids].itertuples():
            src, page = row.src, int(row.page)
            pages.setdefault((src, page), []).append(int(row.seq))
            end = getattr(row, 'page_end', None)
            if end and pd.notna(end):
                for p in range(page + 1, int(end) + 1):
                    pages.setdefault((src, p), []).append(None)
            elif self.last.get((src, page)) == row.seq:
                # 旧解析表还没有 page_end，只查下一页开头是否有续行。
                try:
                    doc, _ = self.where(src, page)
                    while page < len(doc):
                        page += 1
                        _, rows = self.where(src, page)
                        if None not in rows:
                            break
                        pages.setdefault((src, page), []).append(None)
                        if len(rows) > 1:
                            break
                except Exception as e:
                    errors.append(f'{src} 第{page}页 {e}')
        for src, page in sorted(pages):
            try:
                doc, rows = self.where(src, page)
                out.insert_pdf(doc, from_page=page - 1, to_page=page - 1)
                shape = out[-1].new_shape()
                for q in dict.fromkeys(pages[src, page]):
                    if q not in rows:
                        errors.append(f'{src} 第{page}页找不到' + ('续行' if q is None else f'第{q}行'))
                        continue
                    r = rows[q]
                    shape.draw_rect(pymupdf.Rect(r.x0, 26, r.x1, 816))
                shape.finish(color=None, fill=(1, 0.9, 0.1), fill_opacity=0.4)
                shape.commit()
            except Exception as e:
                errors.append(f'{src} 第{page}页 {e}')
        if errors:
            raise ValueError('，'.join(errors))


def add_image(out, path):
    """照片转正后放进一页 A4。"""
    im = Image.open(path).convert('RGB')
    if im.height > im.width:
        im = im.rotate(90, expand=True)
    im.thumbnail((2400, 2400))
    buf = io.BytesIO()
    im.save(buf, 'JPEG', quality=85)
    page = out.new_page(width=A4[1], height=A4[0])
    page.insert_image(pymupdf.Rect(20, 20, A4[1] - 20, A4[0] - 20), stream=buf.getvalue(), keep_proportion=True)


def build_pdf(v, ev, st, path, is_real):
    # 直接在封面后附页，避免把每份封面重新复制进一个空文档。
    out = pymupdf.open(stream=cover(v, ev, is_real), filetype='pdf')
    toc = [[1, '凭证', 1]]

    def part(title, fn):
        n = len(out)
        try:
            fn()
        except Exception as e:
            issue = f'{v["no"]} {dated(v["date"])} {v["party"]} {v["amount"]:,.2f} 元，{title} 没能完整放进合订本，请看原件（{e}）'
            print('!! ' + issue)
            v['notes'].append(issue)
            if v['state'] == '齐':
                v['state'] = '看一眼'
        if len(out) > n:
            toc.append([1, title, n + 1])
    raw = lambda data: out.insert_pdf(pymupdf.open(stream=data, filetype='pdf'))
    if v['bids']:
        part('中行流水', lambda: st.add(out, v['bids']))
    for d in v['docs']:
        if d.get('written') is False:
            continue
        if d['path'].lower().endswith('.pdf'):
            def put(d=d):
                with pymupdf.open(d['path']) as p:
                    k = d.get('page')
                    out.insert_pdf(p, from_page=(k or 1) - 1, to_page=(k - 1) if k else len(p) - 1)
            part(d['label'].replace('_', ' '), put)
        elif d['path'].lower().endswith(('.jpg', '.jpeg', '.png', '.bmp')):
            part(d['label'], lambda d=d: add_image(out, d['path']))
    for name, t, total in v['tables']:
        part(name, lambda: raw(table_pdf(name, t, total)))
    out.set_toc(toc)
    n = len(out)
    data = out.tobytes(garbage=4, deflate=True)      # 同一张流水、同一套字体只存一份，不压缩会大一倍多
    out.close()
    Path(path).write_bytes(data)
    return n


# ====================== 五、写文件夹 ======================
clean = lambda s: re.sub(r'\s+', ' ', re.sub(r'[\\/:*?"<>|#%\r\n\t]', ' ', str(s))).strip(' .')


NOTE = '.整理记录.json'
HALF = '.正在生成'       # 还没做完的文件夹里有这个记号，断电、中断以后靠它认出来
# 程序自己写出来的文件。每次生成的内容会略有不同，不能靠内容认；原件的副本不在这里，那些按内容认得出
OURS = re.compile(r'(00 合订本（可打印）|目录|\d\d 送货单.*|1688 订单明细|美团订单明细|退款明细|(销项)?发票清单.*|.*未入账流水|.*(未入账|待核对)发票)\.(pdf|xlsx)')
LEFT = '_没归到凭证的资料'


def md5(path):
    with open(path, 'rb') as f:
        return hashlib.file_digest(f, 'md5').hexdigest()


def ids_of(v):
    return [f'b{i}' for i in v['bids']] + [f'a{i}' for i in v['aids']]


def stable_ids(v, bank, alipay):
    keys = []
    for kind, ids, frame in [('中行', v['bids'], bank), ('支付宝', v['aids'], alipay)]:
        if not ids:
            continue
        day = frame['date' if kind == '中行' else 'time']
        refs = frame.get('ref' if kind == '中行' else '支付宝流水号', {})
        amounts, balances = frame['amount'], frame.get('balance')
        for i in ids:
            ref = refs.get(i, '') or (frame.get('trade_no', {}).get(i, '') if kind == '支付宝' else '')
            keys.append(f'{kind}|{day[i]}|{ref}|{cents(amounts[i])}|{cents(balances[i]) if balances is not None else ""}')
    if keys:
        return keys
    for name, t, _ in v['tables']:
        if '发票号' not in t:
            continue
        col = '购买方' if name == '销项发票清单' else '开票公司'
        for no, co, x in zip(t['发票号'], t[col], t['价税合计']):
            if pd.notna(no) and str(no).strip() not in ('', '-'):
                keys.append(f'票|{name}|{str(no).strip()}')
            keys.append(f'往来|{name}|{norm_name(co)}|{cents(x)}')
    if v.get('inv_no') and not any(k.startswith('票|') for k in keys):
        keys.append('摘要票号|' + v['inv_no'])
    for _, ac, dr, cr in v['lines']:
        if ac.startswith(('1122', '1123', '2241', '2202')) and '-' in ac:
            keys.append(f'公司|{ac.split()[0]}|{norm_name(ac.split("-", 2)[-1])}|{cents(dr)-cents(cr)}')
    if not keys:
        # 计提等没有辅助核算、票号，取整张的分录，避免仅凭相同凭证号或合计。
        detail = sorted((norm_name(ac), cents(dr), cents(cr)) for _, ac, dr, cr in v['lines'])
        keys.append(f'分录|{v["summary"]}|{norm_name(v["party"])}|{detail}')
    return list(dict.fromkeys(keys))


def read_note(root):
    note = Path(root, NOTE)
    if note.is_file():
        try:
            data = json.loads(note.read_text(encoding='utf-8-sig'))
            if isinstance(data, dict) and isinstance(data.get('files'), dict):
                return data
        except (ValueError, OSError):
            pass
    return None


def walk_files(root):
    def failed(error):
        raise error
    for d, _, fs in os.walk(root, onerror=failed):
        for f in fs:
            yield os.path.join(d, f)


def added_by_hand(root, warn=True):
    """没有整理记录时先全部保留，等这次的文件写完后再按内容排除。"""
    if not os.path.isdir(root):
        return []
    last = read_note(root)
    unknown = last is None
    half = os.path.exists(os.path.join(root, HALF))
    if unknown:
        if warn and half:
            print(f'{os.path.basename(root)} 是上次没做完的，这次重新整理，中途放进去的文件会保留')
        elif warn:
            print(f'!! {os.path.basename(root)} 没有可用的整理记录，和新生成的资料不同的文件都会保留，请核对原文件夹')
        last = {'files': {}}
    out = []
    for p in walk_files(root):
        rel = os.path.relpath(p, root)
        if rel in (NOTE, HALF) or (half and OURS.fullmatch(os.path.basename(p))):
            continue
        h = md5(p)
        if last['files'].get(rel) == h:
            continue
        f = os.path.basename(p)
        stem, ext = os.path.splitext(f)
        name = f if rel not in last['files'] else f'{stem}（改过的）{ext}'
        folder = os.path.dirname(rel) or '凭证资料根目录'
        original = last.get('origins', {}).get(rel, folder)
        info = last.get('folders', {}).get(rel.split(os.sep)[0], {})
        out.append({'path': p, 'name': name if name.startswith('补 ') else '补 ' + name,
                    'no': info.get('no', ''), 'ids': info.get('ids', []), 'keys': info.get('business') or info.get('keys'),
                    'origin': original, 'hash': h, 'unknown': unknown})
    return out


def unique_copy(source, dest):
    """同名同内容才合并，不覆盖另一份原件。"""
    dest = Path(dest)
    dest.parent.mkdir(parents=True, exist_ok=True)
    p, n = dest, 1
    while p.exists():
        if p.is_file() and md5(p) == md5(source):
            return p
        n += 1
        p = dest.with_name(f'{dest.stem}_{n}{dest.suffix}')
    shutil.copy2(source, p)
    unlock(p)
    return p


def supplement_text(x):
    """仅在草稿被拆开时读补件中的文字。照片、无文字扫描件仍可用文件名。"""
    name = x.get('name', '')
    if not x.get('path'):
        return name
    path = Path(x['path'])
    suffix = path.suffix.lower()
    try:
        if suffix == '.pdf':
            with pymupdf.open(path) as doc:
                return name + ' ' + ' '.join(p.get_text() for p in doc)
        if suffix in ('.txt', '.csv'):
            try:
                return name + ' ' + path.read_text(encoding='utf-8-sig')
            except UnicodeDecodeError:
                return name + ' ' + path.read_text(encoding='gb18030')
        if suffix in ('.xlsx', '.xls'):
            with pd.ExcelFile(path) as book:
                return name + ' ' + ' '.join(str(c) for sheet in book.sheet_names
                    for c in book.parse(sheet, header=None, dtype=str, keep_default_na=False).values.flat if c)
        if suffix == '.docx':
            from xml.etree import ElementTree
            with zipfile.ZipFile(path) as z:
                return name + ' ' + ''.join(ElementTree.fromstring(z.read('word/document.xml')).itertext())
    except Exception as e:
        print(f'!! {x.get("origin", "")} {path.name} 补件内容读不出，请核对原件（{e}）')
    return name


def split_destination(x, hits):
    text = unicodedata.normalize('NFKC', supplement_text(x))
    tokens = set(re.findall(r'[A-Za-z0-9]+(?:-[A-Za-z0-9]+)*', text))
    tokens.update(re.findall(r'(?<!\d)\d+(?!\d)', text))
    numbers = {k.split('|')[-1] for k in x['keys'] if k.startswith(('票|', '摘要票号|'))}
    written = numbers & tokens
    # 陌生票号不可靠公司名兜底，多个票号也必须全在同一张凭证。
    explicit = set(re.findall(r'(?:发票号(?:码)?|票号)\s*[:：]?\s*([A-Za-z0-9-]+)|(?<!\d)(\d{20})(?!\d)', text))
    if any((a or b) not in written for a, b in explicit):
        return None
    if written:
        hits = [v for v in hits if written <= {k.split('|')[-1] for k in v['keys']
                                               if k.startswith(('票|', '摘要票号|'))}]
    else:
        companies = {k.split('|')[2] for k in x['keys'] if k.startswith(('公司|', '往来|'))}
        names = {c for c in companies if c and c in norm_name(re.sub(r'\s+', '', text))}
        hits = [v for v in hits if names and names <= {k.split('|')[2] for k in v['keys']
                                                       if k.startswith(('公司|', '往来|'))}]
    return hits[0] if len(hits) == 1 else None


def original_voucher(x, vouchers):
    # 有稳定记录就绝不退回到行号。旧版只记行号，遇到拆成多张的情况也不猜。
    field = 'keys' if x.get('keys') is not None else 'ids'
    ids = set(x[field])
    if ids:
        if field == 'keys' and not any(k.startswith(('中行|', '支付宝|')) for k in ids):
            invoices = {k for k in ids if k.startswith(('票|', '摘要票号|'))}
            ranked = []
            for v in vouchers:
                overlap = ids.intersection(v.get('keys', []))
                if not overlap or (invoices and not invoices.intersection(overlap)):
                    continue
                ranked.append(((len(invoices.intersection(overlap)), len(overlap)), v))
            if not ranked:
                return None
            if len(ranked) > 1 or (invoices and ranked[0][0][0] < len(invoices)):
                return split_destination(x, [v for _, v in ranked])
            best = max(score for score, _ in ranked)
            matches = [v for score, v in ranked if score == best]
            return matches[0] if len(matches) == 1 else None
        hits = [v for v in vouchers if ids.intersection(v.get('keys', []) if field == 'keys' else ids_of(v))]
        if len(hits) == 1 and field == 'keys' and not ids.issubset(hits[0]['keys']):
            return None
        if len(hits) == 1 and field == 'ids' and len(ids_of(hits[0])) == len(ids):
            # 旧版流水行号会变。单张对单张时，原文件夹名末尾的金额也要对得上。
            m = re.search(r' (-?\d+\.\d\d)$', x.get('origin', ''))
            if m and cents(m[1]) != cents(hits[0]['amount']):
                return None
    else:
        hits = [v for v in vouchers if x['no'] and v['no'] == x['no']]
    return hits[0] if len(hits) == 1 else None


def give_back(extra, vouchers, root, left=None, origins=None):
    for x in extra:
        best = original_voucher(x, vouchers)
        if best is not None:
            if any(d['kind'] == '手工补的' and d['label'] == x['name'] and d.get('hash') == x.get('hash') for d in best['docs']):
                continue
            best['docs'].append({'path': x['path'], 'kind': '手工补的', 'label': x['name'], 'amount': None, 'why': '手工放进来的', 'use': '',
                                 'hash': x.get('hash') or md5(x['path']), 'source': x})
            best['notes'].append(f'手工补了资料：{x["name"][2:]}')
            if best['state'] == '缺资料':
                best['state'] = '看一眼'
        else:
            dest = unique_copy(x['path'], Path(root, LEFT, x['name']))
            x['saved'] = str(dest.relative_to(root))
            origin = x.get('origin', os.path.dirname(x['path']))
            reason = f'手工补的，原来在“{origin}”，分不清归哪张凭证，请看一眼'
            if left is not None:
                left.append((dest.name, reason))
            if origins is not None:
                origins[str(dest.relative_to(root))] = origin
            print(f'!! {dest.name} {reason}')


def verify_hand(root, extra):
    if not extra:
        return
    present = None
    lost = {}
    for x in extra:
        if 'saved' in x:
            dest = Path(root, x['saved'])
            if dest.is_file() and md5(dest) == x['hash']:
                continue
        else:
            if present is None:
                present = {md5(p) for p in walk_files(root) if os.path.relpath(p, root) != NOTE}
            if x['hash'] in present:
                continue
        lost[f'{x["origin"]} / {x["name"]}'] = None
    if lost:
        text = '手工补的资料没有全部放回，已停止替换，旧资料保留：' + '、'.join(lost)
        print('!! ' + text)
        raise RuntimeError(text)


def spare_name(base):
    path, n = base, 1
    while os.path.exists(path):
        n += 1
        path = f'{base}_{n}'
    return path


def directory_id(folder):
    """同盘改名不改变目录的文件标识，整夹复制会改变。"""
    p = Path(folder)
    if not p.is_dir() or p.is_symlink() or (hasattr(p, 'is_junction') and p.is_junction()):
        return None
    s = p.stat()
    if s.st_ino:
        return [s.st_dev, s.st_ino, getattr(s, 'st_birthtime_ns', None)]


def registered(final, update=None, installed=None):
    final = Path(final)
    file = final.with_name('.' + final.name + '.换目录.json')
    entries = {}
    if file.exists():
        try:
            data = json.loads(file.read_text(encoding='utf8'))
            for name, ident in data.items():
                if (re.fullmatch(re.escape(final.name) + r'_(旧|生成中)(?:_\d+)?', name)
                        and ident and directory_id(final.parent / name) == ident):
                    entries[name] = ident
        except (ValueError, AttributeError, TypeError):
            print(f'!! {file.name} 目录登记读不出，保留原备份，请手工核对')
    if update or installed:
        if update:
            entries.update(update)
        if installed:
            entries['已就位'] = [Path(installed).name, directory_id(final)]
        with tempfile.NamedTemporaryFile('w', encoding='utf8', dir=file.parent, delete=False) as tmp:
            json.dump(entries, tmp, ensure_ascii=False)
        os.replace(tmp.name, file)
    return entries


def recover(final):
    """上次断在两次改名之间，优先把备份换回来。剩余目录也要逐份检查。"""
    parent = Path(final).parent
    parent.mkdir(parents=True, exist_ok=True)
    pending = sorted(str(parent / name) for name in registered(final))
    if pending and not os.path.isdir(final):
        prior = next((p for p in pending if '_旧' in os.path.basename(p)), pending[0])
        os.rename(prior, final)
        pending.remove(prior)
        print(f'!! 上次整理没有完成，已从 {os.path.basename(prior)} 恢复，手工补的资料会重新核对')
    elif not os.path.exists(final):
        # 整理记录和正式目录都丢失时，如果同一个生成目录回到了登记位置，
        # 只读复制抢救资料。不能改名或清除用户留底，更不能凭名字认领普通副本。
        record = parent / ('.' + Path(final).name + '.换目录.json')
        if record.is_file():
            try:
                name, ident = json.loads(record.read_text(encoding='utf8'))['已就位']
                if (re.fullmatch(re.escape(Path(final).name) + r'_生成中(?:_\d+)?', name)
                        and ident and directory_id(parent / name) == ident and not (parent / name / NOTE).exists()):
                    shutil.copytree(parent / name, final)
                    print(f'!! {name} 缺少整理记录，已复制到未归资料核对，原目录保留')
            except (ValueError, KeyError, TypeError):
                pass
    # 将中断时登记过的半成品改列为备份，腾出原生成目录名给这一次运行。
    for i, directory in enumerate(pending):
        if '_生成中' in Path(directory).name:
            backup = spare_name(str(final) + '_旧')
            registered(final, {Path(backup).name: directory_id(directory)})
            os.rename(directory, backup)
            pending[i] = backup
    return pending


def clear_folder(directory, checked):
    """只删刚才逐份核对过的文件。核对以后才放进来、或又改过的，连同所在的文件夹一起留着。"""
    for path, stamp in checked:
        s = os.stat(path)
        if (s.st_mtime_ns, s.st_size) != stamp:
            raise OSError(f'{os.path.basename(path)} 刚刚又改过')
        unlock(path)
        os.remove(path)
    for folder, _, _ in os.walk(directory, topdown=False):
        os.rmdir(folder)            # 里面还有东西就删不掉


def swap_in(root, final, extra=(), pending=(), refresh=None):
    """改名后从备份再取一次补件。未核实的目录绝不删除。"""
    root, final = str(root), str(final)
    required = list(extra)
    if not refresh:
        required += [x for directory in [final, *pending] for x in added_by_hand(directory, warn=False)]
    verify_hand(root, required)
    backup = spare_name(final + '_旧')
    had_old = os.path.isdir(final)
    identities = {Path(root).name: directory_id(root)}
    if had_old:
        identities[Path(backup).name] = directory_id(final)
    entries = registered(final, identities)
    old = [*pending] + ([backup] if had_old else [])
    def owned(directory):
        ident = entries.get(Path(directory).name)
        return (ident and Path(directory).resolve().parent == Path(final).resolve().parent
                and ident == directory_id(directory))
    def key(x):
        return x['origin'], x['name'], x['hash']
    renamed = installed = False
    try:
        if had_old:
            os.rename(final, backup)
            renamed = True
        known = {key(x) for x in required}
        late = []
        for directory in old:
            if not owned(directory):
                raise RuntimeError(f'{directory} 与登记的目录不符，已保留，请核对')
            late.extend(x for x in added_by_hand(directory, warn=False) if key(x) not in known)
        if late:
            if refresh:
                refresh(late)
            else:
                give_back(late, [], root)
            required += late
            verify_hand(root, required)
        os.rename(root, final)
        installed = True
        verify_hand(final, required)
    except BaseException:
        if renamed and owned(backup):
            if installed:
                os.rename(final, root)
            if not refresh and not os.path.exists(final):
                os.rename(backup, final)
        saved = backup if renamed and owned(backup) else final
        print(f'!! 未能替换 {os.path.basename(final)}，旧资料保留在 {saved}，请核对补件并关闭打开的文件后再试')
        raise
    confirmed = {key(x) for x in required}
    for directory in old:
        try:
            checked = [(p, (os.stat(p).st_mtime_ns, os.stat(p).st_size)) for p in walk_files(directory)]
            if not owned(directory) or any(key(x) not in confirmed for x in added_by_hand(directory, warn=False)):
                print(f'!! {directory} 还有未确认的文件，已保留备份，请核对后重跑')
                continue
            clear_folder(directory, checked)
        except OSError as e:
            print(f'!! {directory} 里还有文件没并进来，已留着，再跑一次就会并进去（{e}）')
    registered(final, installed=root)


def write(vouchers, ev, root, is_real):
    st = Statement(ev.bank)
    try:
        return write_folders(vouchers, ev, root, is_real, st)
    finally:
        for doc in st.docs.values():
            doc.close()


def write_folders(vouchers, ev, root, is_real, st):
    index = []
    for v in vouchers:
        row = [v['no'], v['date'], v['kind'], v['summary'], v['party'], v['amount'], v['state'], '', 0, 0, '']
        if v['bids'] or v['aids'] or v['docs'] or v['tables']:
            day = '' if is_real or re.match('[收付]-', v['no']) else dated(v['date'], '%m-%d')
            name = clean(f'{v["no"]} {day} {v["summary"][:24]} {v["party"][:16]} {v["amount"]:.2f}')
            d = spare_name(os.path.join(root, name))
            name = os.path.basename(d)
            os.makedirs(d)
            for k, x in enumerate(v['docs'], 1):
                to = os.path.join(d, x['label'] if x['kind'] == '手工补的' else f'{k:02d} {clean(x["label"].replace("_", " "))}{os.path.splitext(x["path"])[1].lower()}')
                if x['kind'] == '手工补的':
                    to = unique_copy(x['path'], to)
                    x['copy'] = str(to)
                    if 'source' in x:
                        x['source']['saved'] = os.path.relpath(to, root)
                elif not os.path.isfile(x['path']):
                    issue = f'{v["no"]} {dated(v["date"])} {v["party"]} 缺少原件 {x["label"]}'
                    print('!! ' + issue)
                    v['notes'].append(issue)
                    if v['state'] != '对不上':
                        v['state'] = '缺资料'
                    x['written'] = False
                    continue
                elif x.get('page'):
                    try:
                        with pymupdf.open(x['path']) as p, pymupdf.open() as one:
                            if not 1 <= x['page'] <= len(p):
                                raise ValueError(f'没有第 {x["page"]} 页')
                            one.insert_pdf(p, from_page=x['page'] - 1, to_page=x['page'] - 1)
                            one.save(to, garbage=4, deflate=True)
                    except (ValueError, RuntimeError, pymupdf.FileDataError) as e:
                        issue = f'{v["no"]} {x["label"]} {x["amount"]:,.2f} 元，原件打不开或页码不对（{e}）'
                        print('!! ' + issue)
                        v['notes'].append(issue)
                        if v['state'] != '对不上':
                            v['state'] = '看一眼'
                        x['written'] = False
                        continue
                else:
                    shutil.copy2(x['path'], to)
                    unlock(to)
                x['written'] = os.path.isfile(to)
            for t_name, t, _ in v['tables']:
                t.to_excel(os.path.join(d, f'{t_name}.xlsx'), index=False)
            row[9] = build_pdf(v, ev, st, os.path.join(d, '00 合订本（可打印）.pdf'), is_real)
            row[10] = name
            row[8] = sum(bool(x.get('written')) for x in v['docs'])
        row[6] = v['state']
        row[7] = '；'.join([t[2:] if t.startswith('缺：') else t for ok, t in v['checks'] if not ok] + list(dict.fromkeys(v['notes'])))
        index.append(row)
    return index


def write_index(index, left, path, month, is_real):
    wb = Workbook()
    ws = wb.active
    ws.title = '目录'
    head = ['凭证号', '日期', '类型', '摘要', '对方', '金额', '资料齐不齐', '说明', '单据张数', '合订本页数', '打开文件夹']
    ws.append(head)
    fill = {'缺资料': 'FFD9D9', '对不上': 'FFC7A0', '看一眼': 'FFF2CC', '齐': 'DFF0D8', '内部结转': 'F2F2F2'}
    for r in index:
        ws.append([r[0], dated(r[1]), *r[2:10], '打开' if r[10] else ''])
        n = ws.max_row
        ws.cell(n, 6).number_format = '#,##0.00'
        ws.cell(n, 7).fill = PatternFill('solid', fgColor=fill[r[6]])
        ws.cell(n, 8).alignment = Alignment(wrap_text=True, vertical='center')
        if r[10]:
            c = ws.cell(n, 11)
            c.hyperlink, c.font = r[10] + '/', Font(color='0563C1', underline='single')
    for k, w in zip('ABCDEFGHIJK', (10, 11, 10, 30, 30, 16, 11, 70, 9, 10, 11)):
        ws.column_dimensions[k].width = w
    for c in ws[1]:
        c.font = Font(bold=True)
    ws.freeze_panes, ws.auto_filter.ref = 'A2', ws.dimensions
    w2 = wb.create_sheet('没归到凭证的资料')
    w2.append(['文件', '为什么'])
    for a, b in left:
        w2.append([a, b])
    w2.column_dimensions['A'].width, w2.column_dimensions['B'].width = 70, 80
    w3 = wb.create_sheet('说明')
    for x in [f'{month[:4]} 年 {int(month[-2:])} 月凭证资料。每张凭证一个文件夹，点"打开"就能看到。',
              '凭证号是会计凭证序时簿里的。' if is_real else '这个月的账还没做完，凭证号是 AI 草稿编号；凭证序时簿来了重新整理一次，就会换成正式凭证号。',
              '文件夹里的"00 合订本"是凭证、银行流水（标黄的是这张凭证的）、报销单、发票、订单清单合在一起的，可以直接打印。其余是原始文件。', '',
              '齐：该有的资料都有，金额也对上了（收货款、付货款只需要银行流水，货物发票在入库凭证里）', '看一眼：有发票是按类型归过来的（比如出差的一堆小票），请看看对不对',
              '缺资料：说明里写了缺哪一项', '对不上：金额有差，说明里写了差多少', '内部结转：自己结转、计提的凭证，本来就没有外部资料']:
        w3.append([x])
    w3.column_dimensions['A'].width = 110
    check = wb.create_sheet('请核对')
    check.append(['资料', '请核对'])
    check.column_dimensions['A'].width, check.column_dimensions['B'].width = 18, 110
    for label, module in [('入库', stockin), ('收入', sales)]:
        problems = getattr(module, 'problems', None)
        if not problems:
            continue
        try:
            rows = problems(month)
            if isinstance(rows, pd.DataFrame):
                rows = rows.to_dict('records')
            if isinstance(rows, (str, dict)):
                rows = [rows]
            for problem in rows or []:
                if isinstance(problem, dict):
                    problem = '，'.join(f'{k} {x}' for k, x in problem.items())
                elif isinstance(problem, (list, tuple)):
                    problem = '，'.join(map(str, problem))
                check.append([label, str(problem)])
        except Exception as e:
            print(f'!! {month} {label}的核对清单没读出来，请另看凭证草稿（{e}）')
            check.append([label, '核对清单没读出来，请另看凭证草稿'])
    wb.save(path)


def near_misses(rows, vouchers):
    """没配上的流水，看看几天内有没有同一家、还没配到流水的凭证。只有一张的，多半是金额写错了。返回 {流水: 说明}"""
    result = {}
    for i, r in rows.iterrows():
        name, amount = norm_name(r['cp_name']), abs(cents(r['amount']))
        hits = []
        for v in vouchers if name else ():
            if v['bids'] or v['aids'] or not any(x[1].startswith(BANK) for x in v['lines']) or abs((v['date'] - r['date']).days) > 5:
                continue
            for _, ac, dr, cr in v['lines']:
                have = cents(dr) if r['amount'] < 0 else cents(cr)
                if have > 0 and norm_name(ac.split('-', 2)[-1]) == name and have != amount:
                    hits.append((v['no'], have))
        if len(hits) == 1:
            result[i] = f'没配到凭证，但 {hits[0][0]} 有这家 {hits[0][1]/100:,.2f} 元，可能是金额写错了，不一定是漏记'
    return result


def unposted_invoices(month, vouchers, ev, dest):
    """只扣实际挂入正式凭证的行，拆票同号也按公司和金额逐行扣。"""
    posted = Counter()
    for v in vouchers:
        for name, t, _ in v['tables']:
            if '发票号' in t:
                col = '购买方' if name == '销项发票清单' else '开票公司'
                posted.update((name, str(n), norm_name(co), cents(x))
                              for n, co, x in zip(t['发票号'], t[col], t['价税合计']))
    sales_rows = [g for _, _, _, g in getattr(ev, 'sales', [])]
    summary = getattr(ev, 'summary', None)
    stock_rows = [summary] if summary is not None else [t for _, _, t, _ in getattr(ev, 'stock', []) if t is not None]
    out = []
    for label, groups, cols in [('销项', sales_rows, ['数电发票号码', '购买方名称', '价税合计']),
                                ('供应商', stock_rows, ['inv', 'co', 'tot'])]:
        rows, uncertain = [], []
        name = '销项发票清单' if label == '销项' else '发票清单'
        # 只看尚没有附件解释的分录。金额对调或未分户的凭证，不能断言没记账。
        sale = label == '销项'
        open_companies, open_amounts, mentioned = set(), set(), set()
        unspecified = False
        for v in vouchers:
            if not (re.search('收入' if sale else '入库|在途|暂估', v['summary']) or
                    any(ac.startswith(('5001', '6001', '5051', '6051') if sale else ('1405', '1402'))
                        and (cr if sale else dr) for _, ac, dr, cr in v['lines'])):
                continue
            owed = invoice_companies(v, sale)
            covered = 0
            for title, table, amount in v['tables']:
                if title == name:
                    covered += cents(amount)
                    for c, x in zip(table['购买方' if sale else '开票公司'], table['价税合计']):
                        owed[norm_name(c)] -= cents(x)
            remaining = sum(cents(x[2 if sale else 3]) for x in v['lines']) - covered
            if not remaining and not any(owed.values()):
                continue
            mentioned.update(invoice_refs(v))
            open_companies.update(c for c, x in owed.items() if x)
            open_amounts.update(x for x in owed.values() if x)
            open_amounts.add(remaining)
            unspecified |= not owed and bool(remaining)
        for group in groups:
            for no, co, total in group[cols].itertuples(index=False, name=None):
                if pd.isna(total):
                    continue  # 原表金额有问题的另见“请核对”
                key = (name, str(no), norm_name(co), cents(total))
                if posted[key]:
                    posted[key] -= 1
                else:
                    unclear = unspecified or str(no) in mentioned or norm_name(co) in open_companies or cents(total) in open_amounts
                    (uncertain if unclear else rows).append([str(no) if pd.notna(no) else '未填票号', co, cents(total) / 100])
        for entries, tag, why in [(rows, '未入账', '会计的账里还没有这一笔'), (uncertain, '待核对', '没能配到凭证，请看一眼')]:
            if not entries:
                continue
            dest.mkdir(parents=True, exist_ok=True)
            file = f'{label}{tag}发票.xlsx'
            pd.DataFrame(entries, columns=['发票号', '公司', '价税合计']).to_excel(dest / file, index=False)
            total = sum(cents(r[2]) for r in entries) / 100
            if len(entries) > 10:
                out.append((file, f'{why}，{label}发票另有 {len(entries)} 张，合计 {total:,.2f} 元，请看明细'))
            else:
                out.extend((file, f'{why}，{label}发票 {no} {co} {x:,.2f} 元') for no, co, x in entries)
            print(f'!! {month} {entries[0][1]}{"等" if len(entries)>1 else ""} {label}发票 {len(entries)} 张合计 {total:,.2f} 元，{why}，请核对 {file}')
    return out


def audit_orders(month, vouchers, ev, is_real=False):
    od = getattr(ev, 'od1688', None)
    if od is None or od.empty:
        return []
    filed = {}
    for v in vouchers:
        for name, t, _ in v['tables']:
            if name == '1688 订单明细':
                for no in t['订单编号'].astype(str).unique():
                    filed.setdefault(no, []).append(v)
    expected = {i for a in ev.ali_m['aid'] for i in ev.by1688.get(a, [])}
    assigned = {a for v in vouchers for a in v['aids']}
    pending = Counter(i for a in ev.ali_m['aid'] if a not in assigned for i in ev.by1688.get(a, []))
    out = []
    for i, r in od.iterrows():
        no = str(r['订单编号'])
        hits = filed.get(no, [])
        if is_real and not hits and pending[i] == 1:
            continue  # 跟着未入账的付款一起列，明细在流水表第二页。
        if len(hits) == 1 or (i not in expected and (dated(r.paid, '%Y-%m') != month or r.cents <= 0)):
            continue
        why = '订单重复归到 ' + '、'.join(v['no'] for v in hits) if hits else '已付款订单没有归到凭证'
        note = f'{dated(r.paid)} {r.seller} {r.cents/100:,.2f} 元，1688 订单 {no} {why}，请核对付款和订单明细'
        print('!! ' + note)
        out.append((no, note))
        for v in hits or [v for v in vouchers if any(i in ev.by1688.get(a, []) for a in v['aids'])]:
            v['notes'].append(note)
            if v['state'] == '齐':
                v['state'] = '看一眼'
    return out


def unfiled(month, vouchers, ev, root, used, is_real):
    out, waiting = [], set()
    forms = expense_vouchers.form_paths(month)
    dest = Path(root, LEFT)
    reason = '会计的账里还没有这一笔'

    def keep(path, why, sub=''):
        p = Path(path)
        if not p.is_file():
            out.append((p.name, why + '，找不到原件'))
            print(f'!! {month} {p.name} {why}，找不到原件')
            return
        h = md5(p)
        if h in used or h in waiting:
            return
        saved = unique_copy(p, dest / sub / p.name)
        waiting.add(h)
        out.append((str(saved.relative_to(dest)), why))

    unpaid = list(ev.exp.get('unpaid', []))
    for x in ev.exp['vouchers']:
        if unpaid_form(x):
            docs = [d for d in x['docs'] if d['kind'] == '报销单']
            unpaid.append(dict(party=x['party'], photos=[d['path'] for d in docs], date=x['date'],
                               amount=sum(cents(d['amount']) for d in docs) / 100))
        if is_real:
            for d in x['docs']:
                if not unpaid_form(x) or d['kind'] != '报销单':
                    keep(d['path'], f'{reason}，{dated(x["date"])} {x["party"]} {d["label"]}')
    for x in unpaid:
        why = f'还没付款，等付款那个月再归。{dated(x.get("date"))} {x["party"]} {x["amount"]:,.2f} 元'
        print(f'!! {month} 报销单{why}')
        for photo in x['photos']:
            p = forms.get(photo, photo if os.path.isabs(photo) else os.path.join(RAW, os.path.basename(photo)))
            keep(p, why, '还没付款的报销单')
    if is_real:
        out.extend(unposted_invoices(month, vouchers, ev, dest))
        for no, rows, note in getattr(ev, 'unmatched_stock', []):
            temp = NEW(no, None, '')
            add_stock(temp, rows, [])
            dest.mkdir(parents=True, exist_ok=True)
            name = f'发票清单_{clean(no)}.xlsx'
            temp['tables'][0][1].to_excel(dest / name, index=False)
            if '同额' in note:
                out.append((name, note))
        # 简单的流水凭证没有附件。账还没做到的行也要留一份可核对的明细。
        for label, frame, key, date, ids in [('中行', ev.bank, None, 'date', 'bids'), ('支付宝', ev.ali_m, 'aid', 'time', 'aids')]:
            if frame.empty:
                continue
            done = {i for v in vouchers for i in v[ids]}
            todo = frame[(frame[date].dt.strftime('%Y-%m') == month) & ~(frame[key] if key else frame.index).isin(done)]
            if todo.empty:
                continue
            dest.mkdir(parents=True, exist_ok=True)
            name = f'{label}未入账流水.xlsx'
            cols = {date: '日期', 'cp_name': '对方户名', 'amount': '金额', 'balance': '余额',
                    'ref': '流水号', '支付宝流水号': '支付宝流水号', 'src': '原件', 'page': '页码'}
            detail = []
            wrong = {} if key else near_misses(todo, vouchers)
            canceled = set() if key else {i for x in reversal_pairs(ev.bank).items() if not done.intersection(x) for i in x}
            for _, r in todo.iterrows():
                info = f'{reason}，{dated(r[date])} {r.cp_name} {r.amount:,.2f} 元'
                if r.name in wrong:
                    info = info.replace(reason, wrong[r.name])
                if r.name in canceled:
                    info = info.replace(reason, '付了又冲正，正好抵消，账上没记也不影响')
                if key:
                    mt = [ev.mt_ali[r.aid]] if r.aid in ev.mt_ali else []
                    order_ids = ev.by1688.get(r.aid, [])
                    if order_ids:
                        items = ev.od1688.loc[order_ids]
                        parties = list(dict.fromkeys(items.seller))
                        info = (f'{reason}，{r.time:%Y-%m-%d %H:%M:%S} {parties[0]}'
                                f'{"等" if len(parties)>1 else ""} {r.amount:,.2f} 元，1688 订单 {len(items)} 张，见订单明细')
                        for item in items.itertuples():
                            detail.append([r.get('支付宝流水号', r.get('trade_no', '')), r.time, item.订单编号,
                                           item.seller, item.cents/100, item.paid])
                    why = getattr(ev, 'reasons', {}).get(r.aid)
                    if why:
                        info += '，' + why
                else:
                    mt = ev.mt_bank.get(r.name, [])
                if mt:
                    info += '，美团订单 ' + '、'.join(ev.odmt.loc[mt, '订单编号'].astype(str))
                out.append((name, info))
                print(f'!! {label} {info}，请核对 {name}')
            with pd.ExcelWriter(dest / name) as writer:
                todo[[k for k in cols if k in todo]].rename(columns=cols).to_excel(writer, index=False)
                if detail:
                    pd.DataFrame(detail, columns=['支付宝流水号', '入账时间', '订单编号', '卖家', '实付款', '付款时间']).to_excel(
                        writer, sheet_name='订单明细', index=False)
    return out, waiting


def leftovers(month, vouchers, ev, root, slips_used, is_real=False):
    """这一批收到的文件，逐个看有没有去处。返回 [(文件, 为什么)]，没去处的复制一份到 _没归到凭证的资料。"""
    written = [d for v in vouchers for d in v['docs'] if d.get('written')]
    used = {md5(d['path']) for d in written}
    named = {os.path.basename(d['path']) for d in written}
    out, waiting = unfiled(month, vouchers, ev, root, used, is_real)
    single = r'^(发票|雪糕发票|报销单|社保汇总表|公积金明细|送货单|工资表|不认识|打不开)'   # 这几种应该跟着某张凭证；其余是总表、来往文件
    n_used, n_table, left, seen = 0, 0, [], {}
    for b in batch_dirs(month):
        for d, _, fs in os.walk(b):
            if os.path.basename(d) == '货单图':
                continue
            for f in sorted(fs, key=lambda f: (f not in named, f)):
                p, h = os.path.join(d, f), md5(os.path.join(d, f))
                if h in waiting:
                    continue
                if h in used and h not in seen:
                    n_used += 1
                elif not re.search(single, what(p)[0]):
                    n_table += 1
                elif h in seen:
                    left.append((f, f'和"{seen[h]}"是同一个文件，可能发错了', p))
                else:
                    said = [int(x) for x in re.findall(r'(?<!\d)(\d{1,2})月', f)]
                    reason = '会计的账里还没有这一笔' if is_real and what(p)[0] == '报销单' else '没找到它属于哪张凭证'
                    left.append((f, f'是 {said[0]} 月的资料' if said and int(month[-2:]) not in said else reason, p))
                seen.setdefault(h, f)
    # 送货单按页算：没用上的页，看它对应哪笔付款
    files = {f: os.path.join(d, f) for b in batch_dirs(month) for d, _, fs in os.walk(b) for f in fs if f in set(ev.slips['文件'])}
    left = [x for x in left if x[0] not in files]
    for f, g in ev.slips[ev.slips['文件'].isin(files) & ~ev.slips.index.isin(slips_used)].groupby('文件', sort=False):
        left.append((f, '；'.join(slip_note(r, ev.bank) for r in g.itertuples()), files[f]))
    for f, why, p in left:
        saved = unique_copy(p, Path(root, LEFT, f))
        out.append((saved.name, why))
    print(f'收到的文件：{n_used} 个放进了凭证，{n_table} 个是总表或来往文件（已按凭证拆开用），{len(out)} 个没归出去')
    return out


def slip_note(r, bank):
    h = bank[(bank['cp_norm'] == norm_name(r.供应商)) & (bank['amount'].map(cents) == -cents(r.合计))]
    return f'第{r.页}页 {r.日期} {r.合计:,.2f}' + (f'，是 {h["date"].iloc[0]:%Y-%m-%d} 付的' if len(h) else '')


def slip_key(path, page):
    return f'{md5(path)}:{int(page)}'


def previous_slips(month, slips):
    if slips.empty:
        return set()
    priors = {p.with_suffix('') for p in Path(ROOT, 'out').glob('凭证资料_*')
              if re.fullmatch(r'凭证资料_20\d\d-(?:0[1-9]|1[012])(?:\.zip)?', p.name)
              and p.stem < f'凭证资料_{month}'}
    taken, legacy = set(), {}
    for prior in sorted(priors):
        note = historical_record(prior)
        if note and isinstance(note.get('slips'), list) and all(isinstance(s, str) for s in note['slips']):
            taken.update(note['slips'])
        elif note:
            for f in note['files']:
                if isinstance(f, str) and LEFT not in f and '送货单 ' in f:
                    legacy[f[f.rfind('送货单 '):]] = prior.name
    used = set()
    for i, r in slips.iterrows():
        if not isinstance(r['path'], str) or not os.path.isfile(r['path']):
            continue
        label = clean(f'送货单 {r["供应商"]} {r["日期"]}') + '.pdf'
        try:
            key = slip_key(r['path'], r['页'])
        except OSError as e:
            used.add(i)
            print(f'!! {r["文件"]} 第{r["页"]}页 {r["供应商"]} {r["日期"]} {r["合计"]:,.2f} 元，读不到原件，请核对送货单（{e}）')
            continue
        if key in taken:
            used.add(i)
        elif label in legacy:
            used.add(i)
            print(f'!! {r["文件"]} 第{r["页"]}页 {r["供应商"]} {r["日期"]} {r["合计"]:,.2f} 元，{legacy[label]} 有同名送货单，请确认是否已用')
    return used


def historical_record(prior):
    note = read_note(prior)
    if note is None and prior.with_suffix('.zip').exists():
        try:
            with zipfile.ZipFile(prior.with_suffix('.zip')) as z:
                key = f'{prior.name}/{NOTE}'
                note = json.loads(z.read(key)) if key in z.namelist() else {'files': z.namelist()}
                if not isinstance(note, dict) or not isinstance(note.get('files'), (dict, list)):
                    raise ValueError('缺少文件记录')
        except (KeyError, ValueError, OSError, zipfile.BadZipFile) as e:
            note = None
            print(f'!! {prior.name}.zip 整理记录打不开，请核对送货单是否已用（{e}）')
    if note is None and prior.is_dir():
        print(f'!! {prior.name} 缺少有效整理记录，请核对送货单有没有用过')
        try:
            note = {'files': list(walk_files(prior))}
        except OSError as e:
            print(f'!! {prior.name} 文件目录打不开，请核对送货单原件（{e}）')
    return note


def main():
    month = sys.argv[1]
    final = os.path.join(ROOT, 'out', f'凭证资料_{month}')
    pending = recover(final)
    ev = Evidence(month)
    vs = load_vouchers()
    is_real = (vs['month'] == month).any()
    vouchers = real(month, ev) if is_real else draft(month, ev)
    labels = Path(PARSED, 'bank_labeled.csv')
    if not is_real and labels.exists():
        try:
            lab = read_table(labels, ['bid', 'link_method'], ['bid'])
            ev.ambiguous = set(lab.loc[lab['link_method'] == 'amount-ambiguous', 'bid'])
            ev.swapped = set(lab.loc[lab['link_method'] == 'amount-swapped', 'bid'])
        except Exception as e:
            print(f'!! {month} {labels.name} 流水配对没读到，请核对（{e}）')
    used = previous_slips(month, ev.slips)
    alipay = ev.ali.set_index('aid')
    for v in vouchers:
        v['keys'] = stable_ids(v, ev.bank, alipay)
        if re.search('入库|冲暂估', v['summary']):
            attach_slips(v, ev.slips, used)
        finish(v, ev)
    root = spare_name(final + '_生成中')
    extra = [x for directory in [final, *pending] for x in added_by_hand(directory)]
    os.makedirs(root)
    Path(root, HALF).touch()
    registered(final, {Path(root).name: directory_id(root)})
    left, origins = audit_orders(month, vouchers, ev, is_real), {}
    give_back([x for x in extra if not x['unknown']], vouchers, root, left, origins)
    index = write(vouchers, ev, root, is_real)
    used.difference_update(d['slip_index'] for v in vouchers for d in v['docs'] if 'slip_index' in d and not d.get('written'))
    left += leftovers(month, vouchers, ev, root, used, is_real)
    index_path = os.path.join(root, '目录.xlsx')
    write_index(index, left, index_path, month, is_real)
    if any(x['unknown'] for x in extra):
        generated = {md5(p) for p in walk_files(root) if p != index_path and os.path.basename(p) != HALF}
        unknown = [x for x in extra if x['unknown'] and x['hash'] not in generated]
        # 若只差目录本身，内容相同就不保留第二份。补件会改变目录第二页。
        if unknown and {x['hash'] for x in unknown} != {md5(index_path)}:
            give_back(unknown, [], root, left, origins)
            write_index(index, left, index_path, month, is_real)
    folders = {}
    for r, v in zip(index, vouchers):
        if r[10]:
            info = {'no': v['no'], 'ids': ids_of(v), 'keys': v['keys'] if ids_of(v) else []}
            if not info['keys']:
                info['business'] = v['keys']
            folders[r[10]] = info
    slips = [slip_key(d['path'], d['page']) for v in vouchers for d in v['docs'] if d['kind'] == '送货单' and d.get('written')]
    def record():
        files = {os.path.relpath(p, root): md5(p) for p in walk_files(root)
                 if not os.path.basename(p).startswith('补 ') and os.path.relpath(p, root) != NOTE}
        with open(os.path.join(root, NOTE), 'w', encoding='utf-8') as f:
            json.dump(dict(files=files, folders=folders, slips=slips, origins=origins), f, ensure_ascii=False)

    def refresh(late):
        # 原目录已经改名。先前的补件从生成中的副本读取，只重做涉及的合订本。
        give_back(late, vouchers, root, left, origins)
        st = Statement(ev.bank)
        try:
            for row, v in zip(index, vouchers):
                new = [d for d in v['docs'] if d['kind'] == '手工补的' and 'copy' not in d]
                if not new:
                    continue
                folder = Path(root, row[10])
                for d in new:
                    d['copy'] = str(unique_copy(d['path'], folder / d['label']))
                    d['source']['saved'] = os.path.relpath(d['copy'], root)
                    if md5(d['copy']) != d['hash']:
                        raise RuntimeError(f'{d["path"]} 补件没有完整复制')
                    d['written'] = True
                for d in v['docs']:
                    if 'copy' in d:
                        d['path'] = d['copy']
                row[9] = build_pdf(v, ev, st, folder / '00 合订本（可打印）.pdf', is_real)
                row[6], row[8] = v['state'], row[8] + len(new)
                row[7] = '；'.join(filter(None, [row[7], *(f'手工补了资料：{d["label"][2:]}' for d in new)]))
        finally:
            for doc in st.docs.values():
                doc.close()
        write_index(index, left, index_path, month, is_real)
        record()
        extra.extend(late)

    Path(root, HALF).unlink()
    record()
    swap_in(root, final, extra, pending, refresh)
    root = final
    made = [os.path.relpath(p, root) for p in walk_files(root)]
    if extra:
        print('手工补的资料已按内容核对，分不清归属的请看目录第二页')
    z = root + '.zip'
    with zipfile.ZipFile(z, 'w', zipfile.ZIP_DEFLATED, compresslevel=1) as zf:
        for f in made:
            zf.write(os.path.join(root, f), os.path.join(os.path.basename(root), f))
    n = pd.Series([r[6] for r in index]).value_counts().to_dict()
    print(f'写入 {root}：{len(index)} 张凭证，{sum(1 for r in index if r[10])} 个文件夹，{len(made)} 个文件，{os.path.getsize(z) / 1e6:.0f} MB；', '，'.join(f'{k} {x}' for k, x in n.items()))


if __name__ == '__main__':
    try:
        main()
    except OSError as e:
        print(f'!! {sys.argv[1]} 凭证资料没能全部整理好，请检查文件是否被占用或磁盘是否已满（{e}）')
        raise
