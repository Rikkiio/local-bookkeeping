"""月底入库凭证：供应商发票汇总表（Excel）→ 本月入库 / 冲暂估 / 在途 凭证草稿。

示例规则如下
  借 库存商品-示例仓（不含税，按类型汇总）或 在途物资-公司；借 待认证进项税额
  贷 预付账款-开票公司（价税合计，按"公司名称"合并，不是按"供应商"简称）
  表里"凭证号"相同的合成一张
雪糕（冰甲、冰乙）不在汇总表里，按发票 PDF 单独一张，进"库存商品-雪糕"。

用法: python src/stockin.py 2026-11
"""
import os, re, sys, unicodedata
from collections import Counter, defaultdict
from contextlib import redirect_stdout
from io import StringIO
import pandas as pd
import delivery
from common import ROOT, batch_dirs, load_vouchers, load_partners, month_files, norm_name
from alipay_vouchers import Names
from generate import tidy
from invoices import money_cents, read_table

STOCK, TAX = '14059001 库存商品-示例仓', '22219001 应交税费-待认证进项税额'
ICE = '14059002 库存商品-雪糕'
SUMMARY = ['kind', 'sup', 'co', 'inv', 'net', 'tax', 'tot', 'vno']
CHECK = ['发票号', '公司', '价税合计', '问题']


def _cents(values):
    return (values * 100).round().astype('int64')


def _summary_files(month):
    """沿用公共月份判定，补回同名文件。先看收件批次，同批再看修改时间。"""
    # 公共函数按文件名去重。这里会逐票重选，避免先报“用较新的一份”再报合并。
    with redirect_stdout(StringIO()) as log:
        files = month_files(month, '发票汇总', ('.xlsx', '.xls'))
    for line in log.getvalue().splitlines():
        if not (line.startswith('!! 收到两份 ') and '用较新的一份' in line):
            print(line)
    paths = {p: -1 for p in files if not os.path.basename(p).startswith('~$')}
    names = set(map(os.path.basename, paths))
    if not names:
        return []
    dirs = batch_dirs(month)
    for order, top in enumerate(dirs):
        for folder, _, fs in os.walk(top):
            for name in names.intersection(fs):
                paths[os.path.join(folder, name)] = order
    # 当月之外收到、文件名明确标了该月的补件，公共函数已经选为较新版本。
    for f in files:
        if f in paths and paths[f] == -1 and any(os.path.basename(x) == os.path.basename(f) and x != f for x in paths):
            paths[f] = len(dirs)

    def received(f):
        try:
            return paths[f], os.stat(f).st_mtime_ns, f
        except OSError:
            return paths[f], 0, f
    return sorted(paths, key=received)


def _voucher_no(value):
    m = re.fullmatch(r'记\s*-?\s*(\d+)', unicodedata.normalize('NFKC', str(value)).strip())
    return '记-' + m[1].lstrip('0').zfill(3) if m else value


def _read_summary(path):
    cols = '类型 供应商 公司名称 发票单号 金额 税额 价税合计 凭证号'.split()
    d = read_table(path, cols, aliases={'供应商名称': '供应商', '发票号码': '发票单号'})[cols].copy()
    d.columns = SUMMARY
    d['vno'] = d['vno'].map(_voucher_no, na_action='ignore')
    for col in ('net', 'tax', 'tot'):
        d[col] = d[col].map(money_cents).astype(float) / 100
    d['inv'] = d['inv'].map(str, na_action='ignore')
    totals = d.loc[d['kind'] == '合计', 'tot'].dropna()
    d = d[d['kind'] != '合计'].copy()
    if len(totals) == 1:
        d.attrs['total'] = round(totals.iloc[0] * 100)
    d.attrs['source'] = path
    d.attrs['rows'] = d.index.tolist()
    return d.reset_index(drop=True)


def _detail(d):
    return int(_cents(d['tot'].dropna()).sum())


def _total(d):
    total = d.attrs.get('total')
    if total is None or any(total == _detail(e) for col in ('vno', 'kind') for _, e in d.groupby(col)):
        return _detail(d)   # 有时表尾只填其中一张凭证或一类的小计
    return total


def _version_diff(old, new):
    def content(d):
        return {no: Counter((str(r.kind), str(r.sup), str(r.co), str(r.vno),
                             *(money_cents(x) for x in (r.net, r.tax, r.tot)))
                            for r in g.itertuples()) for no, g in d.groupby('inv')}
    a, b = content(old), content(new)
    changed = {no for no in a.keys() & b.keys() if a[no] != b[no]}
    return '，'.join(label + ' ' + '、'.join(sorted(ids)) for label, ids in
                    [('新增', b.keys()-a.keys()), ('删去', a.keys()-b.keys()), ('改动', changed)] if ids) or '票号和内容相同'


def _source(d):
    path = d.attrs['source']
    return os.path.join(os.path.basename(os.path.dirname(path)), os.path.basename(path))


def _describe(d):
    missing = int(d['tot'].isna().sum())
    note = f'，另有 {missing} 行价税合计不明' if missing else ''
    return f"{_source(d)}（{len(d)} 行，{_detail(d)/100:,.2f} 元{note}）"


def load_summary(month, notify=True):
    try:
        fs = _summary_files(month)
    except FileNotFoundError:
        return None
    if not fs:
        return None
    chosen, notes = [], []
    same = '同名' if len(set(map(os.path.basename, fs))) < len(fs) else ''

    def warn(msg):
        why = f'{month} 入库{same}汇总表{msg}，请核对'
        notes.append(('', '', None, why))
        if notify:
            print('!! ' + why)

    for f in fs:
        try:
            d = _read_summary(f)
        except Exception as exc:
            warn(f' {os.path.basename(f)} 读不出来（{exc}），这份没进凭证')
            continue
        ids = set(d['inv'].dropna())
        overlaps = []
        for j, old in enumerate(chosen):
            prior = set(old['inv'].dropna())
            common = ids & prior
            if common or d['inv'].isna().any() or old['inv'].isna().any():
                overlaps.append((j, common, len(prior)))
        if not overlaps:
            chosen.append(d)
            continue
        j, common, n = max(overlaps, key=lambda x: len(x[1]))
        old = chosen[j]
        if (len(overlaps) == 1 and 2 * len(common) > max(n, len(ids))
                and d['inv'].notna().all() and old['inv'].notna().all()):
            warn(f'采用后收到的 {_describe(d)}，替换 {_describe(old)}，{_version_diff(old, d)}')
            chosen[j] = d
        else:
            why = '重叠票号 ' + '、'.join(sorted(common)) if common else '缺发票单号'
            warn(f'分不清是否补录，{why}，保留 {_describe(old)}，未采用 {_describe(d)}，'
                 f'未并入的票号 {"、".join(sorted(ids - set(old["inv"].dropna()))) or "无"}')
    if not chosen:
        result = pd.DataFrame(columns=SUMMARY)
        result.attrs['error'] = notes[0][-1]
    elif len(chosen) == 1:
        result = chosen[0]
    else:
        warn('合并了 ' + '、'.join(_describe(d) for d in chosen))
        for d in chosen:
            if _total(d) != _detail(d):
                warn(f"{_describe(d)} 价税合计与表尾 {_total(d)/100:,.2f} 元对不上")
        result = pd.concat(chosen, ignore_index=True)
        result.attrs['rows'] = [row for d in chosen for row in d.attrs['rows']]
    result.attrs['sources'] = [source for d in chosen for source in [_source(d)] * len(d)]
    result.attrs['notes'] = notes
    return result


def voucher_lines(e, names, transit):
    """一个凭证号的所有发票 → [(摘要, 科目, 借, 贷)]"""
    def label(k):
        return '在途未入库' if '在途' in k else ('冲暂估（票已回）' if '冲暂估' in k else '本月入库')
    e = e.assign(lab=e['kind'].map(label))
    order = [x for x in ('本月入库', '冲暂估（票已回）', '在途未入库') if (e['lab'] == x).any()]
    summary = '、'.join(order) + '-示例仓'
    out = []
    for x in order:
        g = e[e['lab'] == x]
        if x == '在途未入库':
            for co, n in g.groupby('co', sort=False)['net'].sum().items():
                out.append((x + '-示例仓', transit(co), round(n, 2), 0.0))
        else:
            out.append((x + '-示例仓', STOCK, round(g['net'].sum(), 2), 0.0))
    out.append((summary, TAX, round(e['tax'].sum(), 2), 0.0))
    for co, t in e.groupby('co', sort=False)['tot'].sum().items():
        out.append((summary, names.get(co) or f'1123 预付账款-(新增)-{co}', 0.0, round(t, 2)))
    return out


def anomalies(d, others=()):
    """同一个供应商简称对应多家开票公司、发票号重复等，列出来给会计看。"""
    out = []
    for inv, g in d.groupby('inv'):
        if len(g) > 1 and g['co'].map(norm_name).nunique() > 1:
            out.append((inv, '、'.join(map(str, g['co'].unique())), round(g['tot'].sum(), 2), '同一张发票号写了不同的公司'))
        elif len(g) > 1:
            for _, same in g.groupby(['kind', _cents(g['net']), _cents(g['tax']), _cents(g['tot'])]):
                if len(same) > 1:
                    why = f'同一张发票号、同样金额出现 {len(same)} 次，是否重复'
                    if same['vno'].nunique() > 1:
                        why += '？已按表记入 ' + '、'.join(map(str, same['vno'].unique()))
                    out.append((inv, same['co'].iloc[0], round(same['tot'].sum(), 2), why))
    # 同一个供应商简称，绝大多数发票是 A 公司、个别一张是 B 公司：多半是公司名填串行
    known = {(s, norm_name(c)) for o in others for s, c in zip(o['sup'], o['co'].astype(str))}
    for sup, g in d.groupby('sup'):
        n = g['co'].map(norm_name).value_counts()
        if n.iloc[0] < 2 or n.iloc[0] / n.sum() < 0.6:   # 像 AL2 这种本来就对应很多家
            continue
        for co in n.index[1:]:
            if n[co] == 1 and (sup, co) not in known:
                r = g[g['co'].map(norm_name) == co].iloc[0]
                out.append((r['inv'], r['co'], r['tot'], f'供应商"{sup}"的其他发票都是 {n.index[0]}，这张写的是 {co}，请核对公司名'))
    bad = d[_cents(d['net']) + _cents(d['tax']) != _cents(d['tot'])]
    for r in bad.itertuples():
        out.append((r.inv, r.co, r.tot, '金额 + 税额 ≠ 价税合计'))
    return out


def _transit_party(name, code=''):
    """序时簿有辅助列时直接用，老科目和汇总表也可能把五位编码写在名称前。"""
    name = norm_name(name.strip()) if isinstance(name, str) else ''
    m = re.fullmatch(r'(\d{5})-(.+)', name)
    if m:
        name, code = m[2], m[1]
    return name, str(code).strip() if re.fullmatch(r'\d{5}', str(code).strip()) else ''


def _transit_accounts(vs, month, partners=None):
    """冲在途和转库存共用原科目，优先保留上月实际挂账的写法。"""
    prev = str(pd.Period(month) - 1)
    codes, active = defaultdict(set), defaultdict(set)
    records = []
    for r in vs[vs['acct_code'].astype(str).str.startswith('1402')].itertuples():
        title = str(r.acct_name).strip()
        fallback, number = _transit_party(title.split('-', 1)[-1])
        name, code = _transit_party(getattr(r, 'aux_name', ''), getattr(r, 'aux_code', ''))
        name, code = name or fallback, code or number
        cents = round(r.dr * 100) if r.month == prev else 0
        if code:
            codes[name].add(code)
            if cents > 0:
                active[name].add(code)
        records.append((name, code, (str(r.acct_code), title), cents, r.month))

    listed = defaultdict(set)
    if any(len(v) > 1 for v in codes.values()):
        if partners is None:
            try:
                partners = load_partners()
            except FileNotFoundError:
                partners = pd.DataFrame(columns=['kind'])
        for r in partners[partners['kind'] == 'supplier'].itertuples():
            name, code = _transit_party(r.name, r.code)
            if code:
                listed[name].add(code)

    ambiguous = {}
    def key(name, code):
        # 只有名称时先看在途科目。遇到同名不同编码，再由往来名单区分。
        options = active[name] or codes[name]
        if not options:
            return name, ''
        if code:
            return name, code
        options = sorted(options & listed[name] or options)
        if len(options) > 1:
            ambiguous[name] = options
        return name, options[0]

    accounts, rank, balance = {}, {}, Counter()
    for name, code, account, cents, when in records:
        k = key(name, code)
        priority = (cents > 0, cents != 0, when, bool(code))
        if k not in rank or priority > rank[k]:
            accounts[k], rank[k] = account, priority
        if cents:
            balance[k] += cents

    def find(co):
        return accounts.get(key(*_transit_party(co)))

    return find, {accounts[k]: value for k, value in balance.items()}, ambiguous


def _summary_vouchers(month, d, issues):
    """只有实际写入凭证的行才交给整理资料和冲在途。按原行分别核算没进凭证的金额。"""
    issues.extend(d.attrs.get('notes', []))
    if 'error' in d.attrs:
        return []
    missing = d[['vno', 'kind', 'co', 'net', 'tax', 'tot']].isna()
    for col in ('kind', 'co'):
        missing[col] |= ~d[col].map(lambda x: isinstance(x, str))
    missing.columns = ['凭证号', '类型', '公司名', '金额', '税额', '价税合计']
    skipped = 0

    def exclude(i, why):
        nonlocal skipped
        r = d.loc[i]
        amount = None if pd.isna(r.tot) else r.tot
        if amount is not None:
            skipped += round(amount * 100)
        row = d.attrs['rows'][i] if 'rows' in d.attrs else i + 2
        inv = r.inv if pd.notna(r.inv) else f'表中第 {row} 行'
        co = r.co if pd.notna(r.co) else (r.sup if pd.notna(r.sup) else '')
        source = d.attrs['sources'][i] if 'sources' in d.attrs else '汇总表'
        issues.append((inv, co, amount, f'这张没进凭证，因为{why}（{month}，{source} 第 {row} 行）'))

    for i, row in missing[missing.any(axis=1)].iterrows():
        exclude(i, '没填' + '、'.join(row.index[row]))
    valid = d[~missing.any(axis=1)]
    prev = load_summary((pd.Period(month) - 1).strftime('%Y-%m'), notify=False)
    issues.extend(anomalies(valid, [prev] if prev is not None else []))
    vs = load_vouchers()
    hist = vs[vs['month'] < month]
    partners = load_partners()
    names = Names(hist, partners)
    find, _, ambiguous = _transit_accounts(vs, month, partners)

    def transit(co):
        account = find(co)
        return ' '.join(account) if account else f'1402(新增) 在途物资-{co}'

    out, posted = [], 0
    for v, e in valid.groupby('vno', sort=False):
        lines = voucher_lines(e, names, transit)
        if ambiguous:
            for r in e[e['kind'].str.contains('在途')].itertuples():
                name, code = _transit_party(r.co)
                if not code and name in ambiguous:
                    first, *others = ambiguous[name]
                    issues.append((r.inv, r.co, r.tot, f'{v} 同名在途往来先用 {first}，其他候选 {"、".join(others)}，请看一眼'))
        dr = sum(round(a * 100) for _, _, a, _ in lines)
        cr = sum(round(b * 100) for _, _, _, b in lines)
        if dr != cr:
            for i in e.index:
                exclude(i, f'{v} 借方 {dr/100:,.2f} 元、贷方 {cr/100:,.2f} 元，差 {abs(dr-cr)/100:,.2f} 元')
            continue
        posted += cr
        out.append((v, lines, e, []))
    detail, total = _detail(d), _total(d)
    if total != posted + skipped or detail != posted + skipped or d['tot'].isna().any():
        diff = abs(total - posted - skipped)
        issues.append(('', '', total / 100, f'{month} 汇总表价税合计没对上，请核对。表中 {total/100:,.2f} 元，明细 {detail/100:,.2f} 元，进凭证 {posted/100:,.2f} 元，列出没进的 {skipped/100:,.2f} 元，差 {diff/100:,.2f} 元'))
    return out


def build(month):
    d = load_summary(month)
    return d, [(v, lines) for v, lines, _, _ in _summary_vouchers(month, d, [])] if d is not None else []


def icecream(month, names, summary=None, issues=None):
    """返回 (凭证行, [发票])"""
    from invoices import parse_invoice
    if summary is None:
        summary = load_summary(month)
    seen = set(summary['inv'].dropna().astype(str).str.strip()) if summary is not None else set()
    rows = []
    try:
        files = month_files(month, '.', ('.pdf',))
    except FileNotFoundError:
        return [], []
    for f in files:
        if re.search('流水|货单|送货', f):
            continue
        try:
            p = parse_invoice(f)
        except Exception as e:
            if issues is not None:
                issues.append((os.path.basename(f), '', None, f'{month} 这份 PDF 打不开（{type(e).__name__}），请确认是不是雪糕票'))
            continue
        if not re.search('冰甲|冰乙', p['seller']) or p['number'] in seen:
            continue
        if p['date'] and not p['date'].startswith(month):
            continue
        if not p['ok'] or not p['number'] or not p['date']:
            if issues is not None:
                why = '金额读不出或金额加税额和价税合计不一致' if not p['ok'] else '没读到发票号或开票日期'
                issues.append((p['number'] or os.path.basename(f), p['seller'], p['total'], f"{p['date'] or month} 雪糕发票{why}，没进凭证，请看 {os.path.basename(f)}"))
            continue
        seen.add(p['number'])
        rows.append({**p, 'path': f})
    if not rows:
        return [], []
    if names is None:
        vs = load_vouchers()
        names = Names(vs[vs['month'] < month], load_partners())
    s = '雪糕入库'
    return ([(s, ICE, round(sum(p['amount'] for p in rows), 2), 0.0), (s, TAX, round(sum(p['tax'] for p in rows), 2), 0.0)]
            + [(s, names.get(p['seller']) or p['seller'], 0.0, p['total']) for p in rows]), rows


def last_transit(month, summary=None):
    """上月挂在途的，本月到货转库存。"""
    vs = load_vouchers()
    find, balance, _ = _transit_accounts(vs, month)
    if summary is None:
        summary = load_summary(month)
    cancel = Counter()
    if summary is not None and not summary.empty:
        x = summary.dropna(subset=['kind', 'vno', 'co', 'net', 'tax', 'tot'])
        x = x[x['kind'].astype(str).str.contains('冲在途')]
        for co, cents in zip(x['co'], _cents(x['net'])):
            cancel[find(co)] += cents
    index = pd.MultiIndex.from_tuples(sorted(balance), names=['acct_code', 'acct_name'])
    g = pd.Series([balance[k] - abs(cancel[k]) for k in index], index=index, dtype='int64', name='dr')
    return g[g > 0] / 100


def vouchers_of(month, issues=None):
    """返回 (汇总表, [(凭证号, 凭证行, 这张凭证用到的汇总表的行, 发票 PDF)])"""
    if issues is None:
        issues = []
    d = load_summary(month)
    vouchers = _summary_vouchers(month, d, issues) if d is not None else []
    if d is not None and 'error' in d.attrs:
        return d, []
    posted = pd.concat([e for _, _, e, _ in vouchers]) if vouchers else pd.DataFrame(columns=SUMMARY)
    ice, pdfs = icecream(month, None, d if d is not None else posted, issues)
    if ice:
        vouchers.append(('雪糕入库', ice, None, pdfs))
    if d is None:
        return None, vouchers   # 缺汇总表时仍可单独记雪糕，不能确定本月已冲多少在途。
    lt = last_transit(month, posted)
    if len(lt):
        rows = []
        for (c, n), x in lt.items():
            rows.append(('上月在途本月入库', f'{c} {n}', 0.0, x))
        vouchers.append(('上月在途', [('上月在途本月入库', STOCK, round(sum(r[3] for r in rows), 2), 0.0)] + rows, None, []))
    return d, vouchers


def problems(month):
    issues = []
    vouchers_of(month, issues)
    return issues


def main():
    month = sys.argv[1]
    issues = []
    d, vouchers = vouchers_of(month, issues)
    if d is None and not vouchers and not issues:
        print(f'没有 {month} 的供应商发票汇总表，入库凭证先不出')
        return
    vouchers = [(v, lines) for v, lines, _, _ in vouchers]
    vs = load_vouchers()
    end = pd.Period(month).end_time.strftime('%Y-%m-%d')
    out = []
    for v, lines in vouchers:
        for j, (s, ac, a, b) in enumerate(lines):
            out.append({'记账日期': end if j == 0 else '', '凭证号': v if j == 0 else '', '摘要': s, '科目': ac, '借方金额': a or None, '贷方金额': b or None})
    path = os.path.join(ROOT, 'out', f'入库凭证草稿_{month}.xlsx')
    an = pd.DataFrame(issues, columns=CHECK)
    with delivery.excel_writer(path) as w:
        pd.DataFrame(out, columns=['记账日期', '凭证号', '摘要', '科目', '借方金额', '贷方金额']).to_excel(w, sheet_name='凭证草稿', index=False)
        an.to_excel(w, sheet_name='请核对', index=False)
    tidy(path)
    delivery.save(month, '入库', lambda: delivery.invoice_rows('入库', out, issues))
    if issues:
        for inv, co, amount, why in issues:
            if not inv and not co and amount is None:
                continue  # 选表时已经逐份提示过
            value = f'{amount:,.2f} 元' if amount is not None else '金额不明'
            print(f'!! {month} 入库 {co} {inv} {value}，{why}，请核对')
        print(f'!! {month} 入库有 {len(issues)} 条需要核对，请看入库凭证草稿的“请核对”')
    total = f'{d["tot"].sum():,.2f}' if d is not None else '（没有汇总表）'
    print('写入', path, f'{len(vouchers)} 张 {len(out)} 行；价税合计 {total}；请核对 {len(an)} 条')
    # 当月已有会计凭证时回测：按（公司, 贷方金额）比
    g = vs[(vs['month'] == month) & (vs['acct_code'] == '1123') & vs['summary'].str.contains('示例仓')]
    if len(g):
        act = Counter((norm_name(a), round(c * 100) - round(b * 100)) for a, b, c in zip(g['aux_name'], g['dr'], g['cr']))
        pred = Counter((norm_name(ac.split('-', 2)[-1]), round(b * 100)) for v, ls in vouchers for s, ac, a, b in ls if b and '示例仓' in s)
        print(f'回测：会计 {sum(act.values())} 行，AI {sum(pred.values())} 行，相同 {sum((act & pred).values())}')
        print('  只有会计', [(n, x / 100) for n, x in act - pred], '\n  只有 AI', [(n, x / 100) for n, x in pred - act])


if __name__ == '__main__':
    main()
