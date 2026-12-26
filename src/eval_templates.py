"""检验多行拆分：用之前月份学模板，拆测试月份的凭证，和会计实际凭证逐行比。

用法: python src/eval_templates.py 2026-09
"""
import os, sys
import pandas as pd
from common import ROOT, load_vouchers, norm_name
from templates import Templates, BANK

TEST = sys.argv[1] if len(sys.argv) > 1 else '2026-09'


def main():
    lab = pd.read_csv(os.path.join(ROOT, 'data', 'parsed', 'bank_labeled.csv'), keep_default_na=False,
                      dtype={'acct_code': str}, parse_dates=['date'])
    lab['amount'] = lab['amount'].astype(float)
    lab['cp_norm'] = lab['cp_name'].map(norm_name)
    vs = load_vouchers()
    month = lab['date'].dt.strftime('%Y-%m')
    t = Templates().fit(lab[month < TEST], vs[vs['vid'] < TEST])
    test = lab[(month == TEST) & (lab['vid'] != '')]
    v = vs.set_index('vid')
    out = []
    for vid, g in test.groupby('vid'):
        actual = v.loc[[vid]]
        if len(actual) <= 2 or g['cp_norm'].nunique() != 1:
            continue
        lines, method = t.expand(g)
        act = sorted((r.acct_code, round(r.dr, 2), round(r.cr, 2)) for r in actual.itertuples() if r.acct_code != BANK)
        pred = sorted((c, round(d, 2), round(cr, 2)) for c, _, d, cr in lines) if lines else None
        acct_ok = pred is not None and sorted(x[0] for x in pred) == sorted(x[0] for x in act)
        maxdiff = None
        if acct_ok:
            maxdiff = max(abs(a[1] - p[1]) + abs(a[2] - p[2]) for a, p in zip(act, pred))
        out.append(dict(vid=vid, summary=actual['summary'].iloc[0], method=method, 科目一致=acct_ok,
                        金额完全一致=acct_ok and maxdiff < 0.005, 最大差额=maxdiff))
    df = pd.DataFrame(out)
    path = os.path.join(ROOT, 'out', f'eval_templates_{TEST}.txt')
    with open(path, 'w', encoding='utf-8') as f:
        f.write(df.to_string())
        f.write(f'\n\n多行凭证 {len(df)} 张；能拆的 {df.method.notna().sum()}；科目一致 {df.科目一致.sum()}；金额完全一致 {df.金额完全一致.sum()}\n')
    print(open(path, encoding='utf-8').read())


if __name__ == '__main__':
    main()
