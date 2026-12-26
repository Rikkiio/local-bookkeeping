"""支付宝 → 亿企日记账导入表（和中行导入表同样 7 列）。

将批量付款按平台订单拆分，再导入日记账。
所以 1688 一笔批量付款拆成每个卖家一行，余额按拆分后的顺序逐行往下减，最后一行等于支付宝账单上的余额。

用法: python src/alipay_import.py 2026-11   → out/亿企导入_支付宝_2026-11.xlsx + 待确认
"""
import os, re, sys
import pandas as pd
import delivery
from common import ROOT, norm_name, load_partners, load_vouchers
from ali import load_alipay, load_1688, match_1688, match_1688_single, match_meituan_alipay, meituan_refunds, check_balance
from generate import short_name
from yiqi_export import COLS


def build(month):
    a = load_alipay()
    od = load_1688()
    issues = {}
    singles = match_1688_single(a, od, issues=issues)
    m1688, mmt = match_1688(a, od, issues, singles), match_meituan_alipay(a, issues)
    back = meituan_refunds(a)
    sellers = {norm_name(x) for x in od['seller']}
    vs = load_vouchers()
    known = {norm_name(x) for x in vs.loc[vs['acct_code'] == '1123', 'aux_name'].dropna()} | sellers
    known |= set(load_partners().query('kind == "supplier"')['norm'])
    prev = a[a['time'].dt.strftime('%Y-%m') < month]
    opening = prev['balance'].iloc[-1] if len(prev) else None
    rows, review, details = [], [], []
    same_payment = set()
    if issues.keys() & m1688.keys():
        repeated = a.assign(cents=(a['amount'] * 100).round()).duplicated(['time', 'cents'], keep=False)
        same_payment = set(a.loc[repeated, 'aid'])
    bal = None
    for r in a[a['time'].dt.strftime('%Y-%m') == month].itertuples():
        first = len(rows) + 2  # 第 1 行是表头，一笔批付可能拆成多行
        where = f"{getattr(r, 'source', '支付宝')} 第 {getattr(r, 'row_no', r.aid+2)} 行 {r.time} {r.cp_name} {r.amount:,.2f} 元"
        if bal is None:
            bal = round(r.balance * 100) - round(r.amount * 100)
            assert opening is None or round(opening * 100) == bal, f'{where} 账户余额与上月期末余额接不上'
        person = '*' in r.cp_name or (2 <= len(r.cp_name) <= 4 and not re.search('公司|店|厂|行', r.cp_name))
        parts, why = [(r.cp_name, r.amount)], ''
        if r.aid in m1688:
            parts, s = [(n, -round(x, 2)) for n, x in m1688[r.aid]], '支付阿里货款'
        elif r.aid in singles:
            parts, s = [(r.cp_name or od.at[singles[r.aid], 'seller'], r.amount)], '支付阿里货款'
        elif r.aid in mmt:
            parts, s = [(mmt[r.aid], r.amount)], f'支付{short_name(mmt[r.aid])}货款'
        elif r.aid in issues and '三快' in r.cp_name:
            s = ''
        elif r.type.startswith('充值'):
            s = '银行互转'
        elif r.aid in back:
            parts, s = [(back[r.aid], r.amount)], '货款退回'
        elif '三快' in r.cp_name and r.amount > 0:
            s = '售后退款'
        elif '阿里巴巴供应链' in r.cp_name and r.amount < 0:
            s = '支付阿里退货快递费'
        elif r.amount < 0 and norm_name(r.cp_name) in sellers:
            s = '支付阿里货款'
        elif r.amount > 0 and person:
            s = '售后退款'
        elif r.amount > 0 and norm_name(r.cp_name) in known:
            s = '阿里货款退回'
        else:
            s, why = '', 'AI 判断不了，请填摘要'
        if r.trade_no.startswith('P') and r.type == '在线支付' and r.aid not in m1688 and '三快' not in r.cp_name:
            s, why = '支付阿里货款', '1688 订单里凑不出这个金额，没有拆卖家'
        if r.aid in issues:
            why = issues[r.aid]
            if r.aid in m1688:
                # 旧归档按原流水的时间、金额、户名查提醒。撞上同秒同额时只让它按 aid 取。
                who = '、'.join(n for n, _ in parts) if r.aid in same_payment else r.cp_name
                review.append([first, r.time, who, r.amount, s, why])
                why = ''
            elif '三快' in r.cp_name and r.aid not in mmt:
                print(f'!! {where}，{why}')
        assert sum(round(x * 100) for _, x in parts) == round(r.amount * 100)
        for n, x in parts:
            bal += round(x * 100)
            rows.append([r.time.strftime('%Y%m%d'), s, x if x > 0 else None, -x if x < 0 else None, bal / 100, n or None, None])
            source = ('1688订单' if r.aid in m1688 else '美团订单' if r.aid in mmt or r.aid in back else '')
            if not source and s == '支付阿里货款' and not why:
                direct = od[(od['seller'].map(norm_name) == norm_name(n)) & (od['cents'] == round(-x * 100))
                            & ((od['paid'] - r.time).abs() <= pd.Timedelta(minutes=10))]
                source = '1688订单' if len(direct) else '卖家名单'
            details.append((getattr(r, '支付宝流水号', '') or r.trade_no, r.goods or r.memo or r.type,
                            source, why or issues.get(r.aid, '')))
            if why:
                review.append([first, r.time, n, x, s, why])
        assert bal == round(r.balance * 100), f'{where} 账户余额应为 {bal/100:,.2f} 元，表中 {r.balance:,.2f} 元'
    table = pd.DataFrame(rows, columns=COLS)
    table.attrs['details'] = details
    table.attrs['failed'] = a.attrs.get('failed', [])
    return table, pd.DataFrame(review, columns=['导入文件行号', '时间', '对方户名', '金额', 'AI 填的摘要', '原因'])


def main():
    month = sys.argv[1]
    try:
        t, rv = build(month)
    except AssertionError as e:
        print(f'!! {month} 支付宝余额对不上，导入表没出，请核对流水 {e}')
        raise SystemExit(1)
    if not len(t):
        if any(month.replace('-', '') in name.replace('-', '') for name in t.attrs.get('failed', [])):
            print(f'!! {month} 支付宝账单没有可用的流水，导入表没出，请检查原件')
            raise SystemExit(1)
        print(f'没有 {month} 的支付宝流水，先不出')
        return
    path = os.path.join(ROOT, 'out', f'亿企导入_支付宝_{month}.xlsx')
    with delivery.excel_writer(path) as writer:
        t.to_excel(writer, index=False)
    if len(rv):
        with delivery.excel_writer(os.path.join(ROOT, 'out', f'亿企导入_支付宝_待确认_{month}.xlsx')) as writer:
            rv.to_excel(writer, index=False)
        print(f'!! {month} 支付宝有 {len(rv)} 笔需要核对，详见支付宝待确认表')
    delivery.save(month, '支付宝', lambda: delivery.alipay_rows(t, rv))
    print('写入', path, len(t), '行；待确认', len(rv), '；期末余额', t['余额'].iloc[-1])
    print(t['支付摘要'].value_counts().to_string())

    from collections import Counter
    vs = load_vouchers()
    g = vs[vs['vid'].isin(vs.loc[(vs['acct_code'] == '10129101') & (vs['month'] == month), 'vid']) & (vs['acct_code'] == '1123')]
    if len(g):
        act = Counter((norm_name(x), round(d * 100) - round(c * 100)) for x, d, c in zip(g['aux_name'], g['dr'], g['cr']))
        x = t[~t['支付摘要'].isin(['银行互转', '售后退款'])]
        pred = Counter((norm_name(n), (0 if pd.isna(o) else round(o * 100)) - (0 if pd.isna(i) else round(i * 100))) for n, i, o in zip(x['对方户名'], x['收入金额'], x['支出金额']))
        print(f'回测 预付账款行：会计 {sum(act.values())}，AI {sum(pred.values())}，相同 {sum((act & pred).values())}')
        print('  只有会计', [(n, x / 100) for n, x in act - pred][:12], '\n  只有 AI', [(n, x / 100) for n, x in pred - act][:12])


if __name__ == '__main__':
    main()
