"""当月第一次出现、往来名单和历史凭证里都没有的单位 → 要先在亿企里新增明细，导入时才认得出。

用法: python src/new_names.py 2026-11   → out/需新增往来_2026-11.xlsx
"""
import os, re, sys
import pandas as pd
from common import ROOT, PARSED, OWN_NAME, load_bank, load_vouchers, norm_name
from classify import customer_payment, is_verification
from new_partners import month_suppliers, base_partners
from generate import tidy
from parse import read_table


def _column(path, col, sheet=0):
    try:
        return read_table(path, [col], sheet_name=sheet)[col]
    except Exception as e:
        print(f'!! {os.path.basename(path)} 未用于新增往来，请核对「{col}」列（{e}）')
        return pd.Series(dtype=str)


def main():
    month = sys.argv[1]
    p, ready = base_partners()
    vs = load_vouchers()
    past = vs[vs['month'] < month]
    have = {}
    for kind, role, code in [('应收（门店）', 'customer', '1122'), ('预付/费用单位', 'supplier', '1123')]:
        have[kind] = set(p.loc[p['kind'] == role, 'name'].map(norm_name))
        for r in past[past['acct_code'] == code].itertuples():
            have[kind].add(norm_name(r.aux_name) or norm_name(str(r.acct_name).rsplit('-', 1)[-1]))
    # 名单中已登记的费用单位、以前用过的其他明细仍沿用原来的口径。
    other = set(p.loc[p['kind'] == 'other', 'name'].map(norm_name))
    other.update(norm_name(n.rsplit('-', 1)[-1]) for n in past.loc[~past['acct_code'].isin(['1122', '1123']), 'acct_name'].astype(str))
    other.difference_update(have['应收（门店）'], have['预付/费用单位'])
    supplied = month_suppliers(month)
    rows = {}
    def add(kind, name, src):
        if ('customer' if kind == '应收（门店）' else 'supplier') not in ready:
            return
        k = norm_name(name)
        if (k and k != norm_name(OWN_NAME) and k not in have[kind] and k not in other
                and re.search('公司|行|店|部|厂|坊|中心|商', k)):
            rows.setdefault((kind, k), [kind, name, set()])[2].add(src)
    b = load_bank()
    rows_of_month = b[b['date'].dt.strftime('%Y-%m') == month]
    b = b[(b['date'].dt.strftime('%Y-%m') == month) & (b['type'] != '实时缴税') & ~b['cp_name'].str.contains('支付宝|三快|住房公积金')]
    fp, summ = os.path.join(ROOT, 'out', f'亿企导入_{month}.xlsx'), {}   # 导入表怎么写的，就按什么身份查（每行流水对应一行）
    if os.path.exists(fp):
        t = _column(fp, '支付摘要')
        if len(t) == len(rows_of_month):
            summ = dict(zip(rows_of_month.index, t))
        elif len(t):
            print(f'!! {os.path.basename(fp)} 行数和中行流水不一致，请核对新增往来')
    for r in b.itertuples():
        if r.type == '冲正' or is_verification(r):
            continue
        if r.amount < 0 and r.cp_norm in have['应收（门店）']:
            if customer_payment(r.purpose, r.cp_norm in supplied) != 'customer-supplier':
                continue
        if r.amount > 0 and (r.cp_norm in have['预付/费用单位'] or r.cp_norm in supplied):
            s = summ.get(r.Index, '')     # 供应商退钱给我们，用的是已有的预付明细，不用新增门店
            if re.search('退|返还|客诉|售后', s or r.purpose) or (s and not re.search('收到货款|保证金', s)):
                continue
        add('应收（门店）' if r.amount > 0 else '预付/费用单位', r.cp_name, '中行流水')
    for f, src in [('亿企导入_支付宝', '支付宝')]:
        fp = os.path.join(ROOT, 'out', f'{f}_{month}.xlsx')
        if os.path.exists(fp):
            for n in _column(fp, '对方户名').unique():
                if norm_name(n) != norm_name(OWN_NAME) and '三快' not in n:
                    add('预付/费用单位', n, src)
    for f, src, kind in [('入库凭证草稿', '发票汇总表', '预付/费用单位'), ('收入凭证草稿', '销项发票', '应收（门店）')]:
        fp = os.path.join(ROOT, 'out', f'{f}_{month}.xlsx')
        if os.path.exists(fp):
            for a in _column(fp, '科目', '凭证草稿'):
                if '(新增)-' in a:
                    add(kind, a.split('(新增)-', 1)[1], src)
    d = pd.DataFrame([[k, n, '、'.join(sorted(s))] for k, n, s in rows.values()], columns=['类别', '单位名称', '出现在']).sort_values(['类别', '单位名称'])
    path = os.path.join(ROOT, 'out', f'需新增往来_{month}.xlsx')
    d.to_excel(path, sheet_name='需新增往来', index=False)
    tidy(path)
    print('写入', path, d['类别'].value_counts().to_dict())


if __name__ == '__main__':
    main()
