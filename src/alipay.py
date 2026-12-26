"""尝试解析支付宝"余额收支流水证明"PDF（排版是窄列，字会折行）。

用法: python src/alipay.py
输出 data/parsed/alipay.csv，并用余额连续性校验是否读全、读准。
"""
import os, re, glob
import pandas as pd
from pypdf import PdfReader
from common import ROOT

START = re.compile(r'^(\d+) (\d{4}-\d{2}-\d{2})$')
MONEY = re.compile(r'(-?[\d,]+\.\d{2}) ([\d,]+\.\d{2})(?:\s|$)')
TYPES = ['在线支付', '退款（交易退款）', '充值（大额充值）', '提现', '转账', '充值', '退款', '服务费', '收费']
COMPANY = re.compile(r'[一-鿿（）()]{4,}?(?:有限公司|有限责任公司|公司)')


def parse(path):
    lines = []
    for p in PdfReader(path).pages:
        lines += [l.strip() for l in (p.extract_text() or '').splitlines() if l.strip()]
    recs, cur = [], None
    for l in lines:
        m = START.match(l)
        if m:
            cur = {'seq': int(m.group(1)), 'date': m.group(2), 'raw': []}
            recs.append(cur)
        elif cur is not None:
            cur['raw'].append(l)
    rows = []
    for r in recs:
        joined = ''.join(r['raw'])
        spaced = ' '.join(r['raw'])
        m = MONEY.search(spaced)
        flat = joined.replace(' ', '')
        typ = next((t for t in TYPES if t in flat), '')
        body = flat
        for t in TYPES + ['其它']:
            body = body.replace(t, '|')
        names = COMPANY.findall(body.replace('|', '\n'))
        names = [n for n in names if '\n' not in n]
        rows.append(dict(seq=r['seq'], date=r['date'], type=typ,
                         cp_name=names[0] if names else '',
                         amount=float(m.group(1).replace(',', '')) if m else None,
                         balance=float(m.group(2).replace(',', '')) if m else None,
                         note=flat[-40:]))
    return pd.DataFrame(rows)


def check_chain(df):
    """流水按时间倒序：上一行(更早)余额 + 本行金额 = 本行余额。"""
    d = df.sort_values('seq', ascending=False).reset_index(drop=True)
    bad = 0
    for i in range(1, len(d)):
        if d.loc[i, 'amount'] is None or abs(d.loc[i - 1, 'balance'] + d.loc[i, 'amount'] - d.loc[i, 'balance']) > 0.005:
            bad += 1
    return bad


def main():
    out = []
    report = []
    for f in sorted(glob.glob(os.path.join(ROOT, 'data', 'raw', '银行流水', '支付宝-*.pdf'))):
        df = parse(f)
        df['src'] = os.path.basename(f)
        out.append(df)
        report.append(f"{os.path.basename(f)}: {len(df)} 笔，金额没读到 {df['amount'].isna().sum()}，"
                      f"余额对不上 {check_chain(df)}，对方没读到 {(df['cp_name'] == '').sum()}，类型 {df['type'].value_counts().to_dict()}")
    df = pd.concat(out, ignore_index=True)
    df.to_csv(os.path.join(ROOT, 'data', 'parsed', 'alipay.csv'), index=False, encoding='utf-8-sig')
    with open(os.path.join(ROOT, 'scratch', 'alipay.txt'), 'w', encoding='utf-8') as fh:
        fh.write('\n'.join(report) + '\n\n')
        fh.write(df.drop(columns=['note']).head(40).to_string())


if __name__ == '__main__':
    main()
