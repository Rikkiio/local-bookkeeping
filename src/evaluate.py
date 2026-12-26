"""用历史月份数据预测目标月，与当月的参考凭证对比。

用法: python src/evaluate.py [测试月份，默认 2026-09]
输出: out/eval_<月>.txt（报告）、out/pred_<月>.csv（逐笔明细）
"""
import os, sys
import pandas as pd
from common import ROOT, load_partners
from classify import Classifier

TEST = sys.argv[1] if len(sys.argv) > 1 else '2026-09'


def main():
    lab = pd.read_csv(os.path.join(ROOT, 'data', 'parsed', 'bank_labeled.csv'), keep_default_na=False,
                      dtype={'acct_code': str}, parse_dates=['date'])
    lab['amount'] = lab['amount'].astype(float)
    lab['month'] = lab['date'].dt.strftime('%Y-%m')
    train, test = lab[lab['month'] < TEST], lab[lab['month'] == TEST]
    clf = Classifier(load_partners()).fit(train)
    from meituan import match
    clf.meituan = match(lab)
    pred = clf.predict(test)

    has = pred['acct_code'] != ''           # 有标准答案的流水
    p = pred[has].copy()
    p['ok_title'] = p['pred_code'] == p['acct_code']
    p['ok_full'] = p['ok_title'] & (p['pred_name'] == p['acct_name'])
    p['abs_amt'] = p['amount'].abs()
    nonfee = ~p['type'].isin(['收费', '代发收费'])

    lines = []
    P = lines.append
    P(f'测试月份 {TEST}，训练月份 {sorted(train["month"].unique())}')
    P(f'流水总数 {len(pred)}，有会计标准答案的 {has.sum()}（其余是冲正、退汇等对不上的）')
    P('')
    def block(name, d):
        n = len(d)
        P(f'[{name}] {n} 笔，金额 {d["abs_amt"].sum():,.2f}')
        P(f'   科目+明细全对   {d["ok_full"].mean():.1%}   （按金额 {d.loc[d.ok_full, "abs_amt"].sum() / d["abs_amt"].sum():.1%}）')
        P(f'   一级科目对      {d["ok_title"].mean():.1%}')
        P(f'   判断不了        {(d["pred_source"] == "unknown").mean():.1%}')
    block('全部', p)
    block('不含手续费', p[nonfee])
    P('')
    P('按判断来源：')
    g = p.groupby('pred_source').agg(笔数=('ok_full', 'size'), 全对率=('ok_full', 'mean'))
    P(g.to_string())
    P('')
    P('按会计实际科目（不含手续费）：')
    p['title'] = p['acct_name'].str.split('-').str[0]
    g = p[nonfee].groupby('title').agg(笔数=('ok_full', 'size'), 全对率=('ok_full', 'mean'))
    P(g.sort_values('笔数', ascending=False).to_string())
    P('')
    P('错误和判断不了的明细（不含手续费）：')
    bad = p[nonfee & ~p['ok_full']]
    P(bad[['date', 'type', 'cp_name', 'purpose', 'amount', 'acct_name', 'pred_name', 'pred_source']].to_string())

    os.makedirs(os.path.join(ROOT, 'out'), exist_ok=True)
    with open(os.path.join(ROOT, 'out', f'eval_{TEST}.txt'), 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))
    pred.to_csv(os.path.join(ROOT, 'out', f'pred_{TEST}.csv'), index=False, encoding='utf-8-sig')
    print('\n'.join(lines[:30]))


if __name__ == '__main__':
    main()
