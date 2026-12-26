"""支付宝账户的凭证草稿（亿企导入表一行只有一个对方，1688 一笔付款要拆几十个卖家，所以直接出凭证）。

示例规则：
  1688 批量付款     借 预付账款-各卖家 / 贷 其他货币资金-支付宝    摘要"支付阿里货款"
  支付宝付美团      借 预付账款-真实供应商（按美团订单）         摘要"支付××货款"，同一天合一张
  卖家退款          借 支付宝 / 贷 预付账款-卖家                 摘要"阿里货款退回"
  美团退款          借 支付宝 / 贷 预付账款-原付款的供应商       摘要"货款退回"（找不到原付款的记待处理财产损溢-售后）
  阿里供应链服务费  借 预付账款-示例供应链服务商   摘要"支付阿里退货快递费"
  充值（中行转入）  不出凭证：中行那边的"银行互转"已经记了

用法:
  python src/alipay_vouchers.py 2026-09     生成 out/支付宝凭证草稿_2026-09.xlsx，并和示例月参考凭证逐行比
"""
import os, re, sys
from collections import Counter
import pandas as pd
from common import ROOT, load_vouchers, load_partners, norm_name
from ali import load_alipay, load_1688, match_1688, match_1688_single, match_meituan_alipay, meituan_refunds
from generate import short_name

ALIPAY = '10129101 其他货币资金-支付宝'
AFTER_SALE = '19019101 待处理财产损溢-售后'


class Names:
    """卖家/供应商名 -> '1123 预付账款-编码-名称'。优先用历史凭证里会计用过的，其次往来名单。"""
    def __init__(self, vouchers, partners):
        self.m = {}
        for n in vouchers.loc[vouchers['acct_code'] == '1123', 'acct_name'].unique():
            mm = re.match(r'预付账款-(\d{5})-(.+)$', n)
            if mm:
                self.m[norm_name(mm.group(2))] = f'1123 {n}'
        for r in partners[partners['kind'] == 'supplier'].itertuples():
            self.m.setdefault(r.norm, f'1123 预付账款-{r.code}-{r.name}')

    def get(self, name):
        return self.m.get(norm_name(name))


def build(month):
    all_rows, od, issues = load_alipay(), load_1688(), {}
    a = all_rows[all_rows['time'].dt.strftime('%Y-%m') == month].copy()
    vs = load_vouchers()
    names = Names(vs[vs['month'] < month] if (vs['month'] < month).any() else vs, load_partners())
    singles = match_1688_single(all_rows, od, issues=issues)
    m1688 = match_1688(all_rows, od, issues, singles)
    mmt = match_meituan_alipay(all_rows, issues)
    back = meituan_refunds(all_rows)
    vouchers, review = [], []

    def acct(name):
        x = names.get(name)
        if x is None:
            review.append((name, '往来名单里没有这个卖家，需要先在亿企里新增预付账款明细'))
            return f'1123 预付账款-(新增)-{name}'
        return x

    # 1688 批量付款：一笔一张
    for r in a[a['aid'].isin(m1688)].itertuples():
        lines = [(acct(s), round(x, 2), 0.0) for s, x in m1688[r.aid]]
        vouchers.append((r.time.normalize(), '支付阿里货款', lines + [(ALIPAY, 0.0, round(-r.amount, 2))], ''))
    for r in a[a['aid'].isin(issues)].itertuples():
        who = '、'.join(n for n, _ in m1688.get(r.aid, [])) or r.cp_name or '1688'
        review.append((f'{r.time} {who} 付款 {-r.amount:,.2f}', issues[r.aid]))
    # 美团（支付宝付）：同一天合一张，摘要用当天第一笔的供应商
    mt = a[a['aid'].isin(mmt) & (a['amount'] < 0)]
    for d, g in mt.groupby(mt['time'].dt.normalize()):
        cos = [mmt[x] for x in g['aid']]
        per = Counter()
        for co, x in zip(cos, g['amount']):
            per[co] += -x
        lines = [(acct(co), round(x, 2), 0.0) for co, x in per.items()]
        vouchers.append((d, f'支付{short_name(cos[0])}货款', lines + [(ALIPAY, 0.0, round(-g['amount'].sum(), 2))], ''))
    # 退款、服务费、其他
    rest = a[~a['aid'].isin(m1688) & ~a['aid'].isin(mt['aid']) & (~a['aid'].isin(issues) | a['aid'].isin(singles)) & (a['type'] != '充值（大额充值）')
             & ~(a['type'].eq('在线支付') & a['trade_no'].str.startswith('P'))]
    sellers = {norm_name(x) for x in od['seller']}
    for r in rest.itertuples():
        amt = round(abs(r.amount), 2)
        d = r.time.normalize()
        person = '*' in r.cp_name or (2 <= len(r.cp_name) <= 4 and not re.search(r'公司|店|中心', r.cp_name))
        if r.aid in singles or (r.amount < 0 and norm_name(r.cp_name) in sellers):

            co = r.cp_name or od.at[singles[r.aid], 'seller']
            vouchers.append((d, '支付阿里货款', [(acct(co), amt, 0.0), (ALIPAY, 0.0, amt)], ''))
        elif r.amount > 0 and person:
            # 个人转来的退款：会计反馈先挂"待处理财产损溢-售后"，等售后表出来再核对
            vouchers.append((d, '售后退款', [(ALIPAY, amt, 0.0), (AFTER_SALE, 0.0, amt)], ''))
        elif r.aid in back:
            vouchers.append((d, '货款退回', [(ALIPAY, amt, 0.0), (acct(back[r.aid]), 0.0, amt)], ''))
        elif '三快' in r.cp_name and r.amount > 0:
            vouchers.append((d, '售后退款', [(ALIPAY, amt, 0.0), (AFTER_SALE, 0.0, amt)], ''))
        elif '阿里巴巴供应链' in r.cp_name and r.amount < 0:
            vouchers.append((d, '支付阿里退货快递费', [(acct(r.cp_name), amt, 0.0), (ALIPAY, 0.0, amt)], ''))
        elif r.amount > 0 and r.cp_name and (names.get(r.cp_name) or norm_name(r.cp_name) in sellers):
            vouchers.append((d, '阿里货款退回', [(ALIPAY, amt, 0.0), (acct(r.cp_name), 0.0, amt)], ''))
        else:
            review.append((f'{r.time} {r.type} {r.cp_name or "(无对方)"} {r.amount:,.2f} {r.memo}', 'AI 判断不了怎么记'))

    vouchers.sort(key=lambda v: v[0])
    rows = []
    for i, (d, s, lines, note) in enumerate(vouchers, 1):
        for j, (ac, dr, cr) in enumerate(lines):
            rows.append({'记账日期': d.strftime('%Y-%m-%d') if j == 0 else '', '凭证号': f'支-{i:03d}' if j == 0 else '',
                         '摘要': s, '科目': ac, '借方金额': dr or None, '贷方金额': cr or None})
    return pd.DataFrame(rows, columns=['记账日期', '凭证号', '摘要', '科目', '借方金额', '贷方金额']), pd.DataFrame(review, columns=['内容', '原因']).drop_duplicates()


def compare(month, sheet):
    """按（科目名, 借/贷金额）逐行比会计当月的支付宝凭证（不含银行互转）。"""
    vs = load_vouchers()
    vs = vs[vs['month'] == month]
    al = vs[vs['vid'].isin(vs.loc[vs['acct_code'] == '10129101', 'vid'])]
    al = al[al['summary'] != '银行互转']
    key = lambda name, dr, cr: (norm_name(re.sub(r'^\d+ ', '', name)), round((dr or 0) * 100), round((cr or 0) * 100))
    act = Counter(key(f'{c} {n}', d, c2) for c, n, d, c2 in zip(al['acct_code'], al['acct_name'], al['dr'], al['cr']))
    pred = Counter(key(r['科目'], r['借方金额'] if pd.notna(r['借方金额']) else 0, r['贷方金额'] if pd.notna(r['贷方金额']) else 0)
                   for _, r in sheet.iterrows())
    both = sum((act & pred).values())
    return both, sum(act.values()), sum(pred.values())


def main():
    month = sys.argv[1]
    sheet, review = build(month)
    path = os.path.join(ROOT, 'out', f'支付宝凭证草稿_{month}.xlsx')
    with pd.ExcelWriter(path) as w:
        sheet.to_excel(w, sheet_name='凭证草稿', index=False)
        review.to_excel(w, sheet_name='待确认', index=False)
    both, na, np_ = compare(month, sheet)
    msg = (f'{month}: 支付宝凭证 {sheet["凭证号"].ne("").sum()} 张、{len(sheet)} 行；待确认 {len(review)} 条\n'
           f'和会计当月支付宝凭证逐行比（科目+金额）：会计 {na} 行，AI {np_} 行，完全相同 {both} 行')
    open(os.path.join(ROOT, 'out', f'eval_alipay_{month}.txt'), 'w', encoding='utf-8').write(msg)
    print(msg)
    if len(review):
        print(f'!! {month} 支付宝凭证草稿有 {len(review)} 条待确认，请看待确认表')


if __name__ == '__main__':
    main()
