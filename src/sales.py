"""销项发票（电子税务局"全量发票查询"导出，会计加了"类型"列）→ 收入凭证草稿。

借 应收账款-门店公司（价税合计，同一家合并） / 贷 主营业务收入 + 销项税额；每个类型一张。
"不入账"是本月红冲抵消的，跳过。实际使用时需与独立凭证对账。

用法: python src/sales.py 2026-11
"""
import os, re, sys, zipfile
import pandas as pd
import delivery
import common
from common import ROOT, batch_dirs, load_vouchers, load_partners, month_files, norm_name
from invoices import money_cents, read_table, table_dates
from generate import tidy

REV, OUT_TAX = '50019101 主营业务收入-销售收入', '222100010099 应交税费-应交增值税-销项税额'
KIND = {'冰甲': '雪糕收入', '冰乙': '雪糕收入', '服务费': '服务费收入'}
MONEY = ['金额', '税额', '价税合计']
NUMBER = '数电发票号码'
CHECK = ['发票号', '公司', '价税合计', '问题']


def _withheld(month, dirs):
    """只沿同名收件包回溯相同相对路径，不影响独立补件或撤回之后的重发。"""
    paths = {os.path.normpath(p) for p in common.WITHHELD.get(month, ())}
    if not paths:
        return paths
    batches = set(map(os.path.normpath, dirs))
    for top in batches:
        m = re.fullmatch(r'(.+)_(\d+)', top)
        if not m or m[1] not in batches:
            continue
        # 兼容公共清单只标记了撤回前最后一版的情况。
        for path in tuple(paths):
            if not path.startswith(top + os.sep):
                continue
            for earlier in batches:
                suffix = re.fullmatch(re.escape(m[1]) + r'_(\d+)', earlier)
                if earlier == m[1] or (suffix and int(suffix[1]) < int(m[2])):
                    paths.add(earlier + path[len(top):])
    return paths


def _files(month):
    # 同名补件也要读。没有年月、甚至改过名字的文件，用工作表名认，别读几十万行商品明细。
    try:
        dirs = batch_dirs(month)
        found = month_files(month, '全量发票|销项', ('.xlsx',), folder=True)
    except FileNotFoundError:
        return []
    withheld = _withheld(month, dirs)  # month_files 扫描后才有本次撤回清单
    files = {f: None for f in found if os.path.normpath(f) not in withheld}
    for top in dirs:
        for folder, _, names in os.walk(top):
            for name in sorted(names):
                if name.startswith('~$') or not name.lower().endswith('.xlsx'):
                    continue
                f = os.path.join(folder, name)
                if f not in files and os.path.normpath(f) not in withheld:
                    try:
                        with zipfile.ZipFile(f) as book:
                            if '发票基础信息'.encode() not in book.read('xl/workbook.xml'):
                                continue
                    except (OSError, KeyError, zipfile.BadZipFile):
                        if not re.search('全量发票|销项', name):
                            continue
                    files[f] = None
    return sorted(files, key=lambda f: os.stat(f).st_mtime_ns)


def _info(r, why):
    co = r.购买方名称 if pd.notna(r.购买方名称) else ''
    total = r.价税合计 if pd.notna(r.价税合计) else None
    return (r[NUMBER], co, total, why)


def load_sales(month, issues=None):
    if issues is None:
        issues = []
    tables = []
    for f in _files(month):
        if os.path.basename(f).startswith('~$'):
            continue
        try:
            s = read_table(f, [NUMBER, '类型', '购买方名称', '开票日期', *MONEY],
                           ['门店名称'], sheet_name='发票基础信息1')
        except Exception as e:
            issues.append((os.path.basename(f), '', None, f'{month} 这份销项表没读到（{e}），没进凭证，请检查“发票基础信息1”工作表'))
            continue
        if '门店名称' not in s:
            s['门店名称'] = None
        for col in MONEY:
            s[col] = s[col].map(money_cents).astype(float) / 100
        for col in [NUMBER, '类型', '购买方名称']:
            s[col] = s[col].map(str, na_action='ignore')
        s['_row'] = s.index
        for i, r in s[s[NUMBER].isna() & (s['购买方名称'].notna() | s['开票日期'].notna() |
                                         (s['价税合计'].notna() & ~s['类型'].isin(['合计', '总计'])))].iterrows():
            r = r.copy()
            r[NUMBER] = f'第 {i} 行'
            issues.append(_info(r, f'{os.path.basename(f)} 没填发票号码，这张没进凭证'))
        s = s[s[NUMBER].notna()].copy()
        s['_source'] = os.path.join(os.path.basename(os.path.dirname(f)), os.path.basename(f))
        tables.append(s)
    if not tables:
        return None
    s = pd.concat(tables, ignore_index=True)
    s['_date'] = table_dates(s['开票日期']).dt.strftime('%Y-%m-%d')
    # 文件按修改时间排好，同号留最后一份。序号和日期的写法不同不算改票。
    copies = s[s.duplicated(NUMBER, keep=False)]
    content = copies.drop(columns=['序号', '_source', '_row', '开票日期'], errors='ignore').copy()
    content[MONEY] = (content[MONEY] * 100).round()
    versions = content.drop_duplicates()[NUMBER]
    different = versions[versions.duplicated()]
    for no, group in copies[copies[NUMBER].isin(different)].groupby(NUMBER, sort=False):
        r = group.iloc[-1]
        files = '、'.join(f'{x} 第 {i} 行' for x, i in zip(group['_source'], group['_row']))
        issues.append(_info(r, f'{r.开票日期} 同一发票号码内容不同（{files}），采用 {r["_source"]} 最后一条，请核对'))
    s = s.drop_duplicates(NUMBER, keep='last')
    in_month = s['_date'].str.startswith(month, na=False)
    empty = s['类型'].isna()
    unreadable = s[MONEY].isna().any(axis=1)
    no_company = s['购买方名称'].fillna('').str.strip().eq('') & (s['类型'] != '不入账')
    cents = (s[MONEY] * 100).round().astype('Int64')
    bad = cents['金额'] + cents['税额'] != cents['价税合计']
    for i, r in s[~in_month | empty | unreadable | no_company | bad].iterrows():
        day = f"{r['_source']} 第 {r['_row']} 行 " + (r['_date'] if pd.notna(r['_date']) else '开票日期没认出来')
        missing = []
        if not in_month[i]:
            missing.append(f'开票日期不在 {month} 或没认出来')
        if empty[i]:
            missing.append('没填类型')
        if no_company[i]:
            missing.append('没填购买方名称')
        if unreadable[i]:
            missing.append('、'.join(k for k in MONEY if pd.isna(r[k])) + '看不清')
        if missing:
            issues.append(_info(r, f'{day} 这张没进凭证，因为' + '、'.join(missing)))
        if not unreadable[i] and bad[i]:
            issues.append(_info(r, f'{day} 金额 {r.金额:,.2f} 元加税额 {r.税额:,.2f} 元，和价税合计 {r.价税合计:,.2f} 元对不上'))
    return s[in_month & ~(empty | unreadable | no_company)].drop(columns=['_source', '_row', '_date'])


def _vouchers(month, s, issues):
    """返回 [(类型, 摘要, 凭证行[(科目, 借, 贷)], 这张凭证的发票)]，和名单外的新公司"""
    if s is None or s.empty:
        return [], set()
    vs = load_vouchers()
    vs = vs[vs['month'] < month]
    code = {norm_name(r.aux_name): f'1122 {r.acct_name}' for r in vs[vs['acct_code'] == '1122'].itertuples() if isinstance(r.aux_name, str)}
    p = load_partners()
    for r in p[p['kind'] == 'customer'].itertuples():
        code.setdefault(r.norm, f'1122 应收账款-{r.code}-{r.name}')
    out, new = [], set()
    for kind, g in s[s['类型'] != '不入账'].groupby('类型', sort=False):
        summ = KIND.get(kind, '销售收入')
        lines, added = [], set()
        cents = (g[MONEY] * 100).round().astype('int64')
        for co, t in cents['价税合计'].groupby(g['购买方名称'], sort=False).sum().items():
            ac = code.get(norm_name(co))
            if ac is None or '(新增)' in ac:
                added.add(co)
                ac = f'1122 应收账款-(新增)-{co}'
            lines.append((ac, t / 100, 0.0))
        lines += [(REV, 0.0, cents['金额'].sum() / 100), (OUT_TAX, 0.0, cents['税额'].sum() / 100)]
        dr = sum(round(x[1] * 100) for x in lines)
        cr = sum(round(x[2] * 100) for x in lines)
        if dr != cr:
            issues.append((kind, '、'.join(g['购买方名称'].unique()), dr / 100,
                           f'{month} “{kind}”这类没出凭证，借方 {dr/100:,.2f} 元、贷方 {cr/100:,.2f} 元，差 {abs(dr-cr)/100:,.2f} 元'))
            continue
        new.update(added)
        out.append((kind, summ, lines, g))
    return out, new


def vouchers_of(month):
    return _vouchers(month, load_sales(month), [])


def problems(month):
    issues = []
    _vouchers(month, load_sales(month, issues), issues)
    return issues


def main():
    month = sys.argv[1]
    issues = []
    s = load_sales(month, issues)
    if s is None and not issues:
        print(f'没有 {month} 的销项发票清单，收入凭证先不出')
        return
    vouchers, new = _vouchers(month, s, issues)
    end = pd.Period(month).end_time.strftime('%Y-%m-%d')
    out, n = [], len(vouchers)
    for k, (kind, summ, lines, _) in enumerate(vouchers, 1):
        for j, (ac, dr, cr) in enumerate(lines):
            out.append({'记账日期': end if j == 0 else '', '凭证号': f'收入-{k}（{kind}）' if j == 0 else '', '摘要': summ, '科目': ac,
                        '借方金额': dr or None, '贷方金额': cr or None})
    path = os.path.join(ROOT, 'out', f'收入凭证草稿_{month}.xlsx')
    with delivery.excel_writer(path) as w:
        pd.DataFrame(out, columns=['记账日期', '凭证号', '摘要', '科目', '借方金额', '贷方金额']).to_excel(w, sheet_name='凭证草稿', index=False)
        pd.DataFrame({'新公司（要先在亿企加应收明细）': sorted(new)}).to_excel(w, sheet_name='新增往来', index=False)
        pd.DataFrame(issues, columns=CHECK).to_excel(w, sheet_name='请核对', index=False)
    tidy(path)
    delivery.save(month, '收入', lambda: delivery.invoice_rows('收入', out, issues))
    if issues:
        for no, co, amount, why in issues:
            value = f'{amount:,.2f} 元' if amount is not None else '金额不明'
            print(f'!! {month} 销项 {co} {no} {value}，{why}，请核对')
        print(f'!! {month} 收入有 {len(issues)} 条需要核对，请看收入凭证草稿的“请核对”')
    b = pd.concat([g for _, _, _, g in vouchers]) if vouchers else pd.DataFrame(columns=MONEY)
    print('写入', path, f'{n} 张 {len(out)} 行；价税合计 {b["价税合计"].sum():,.2f} 收入 {b["金额"].sum():,.2f} 税额 {b["税额"].sum():,.2f}；新公司 {len(new)}')


if __name__ == '__main__':
    main()
