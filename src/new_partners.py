"""从发票补充往来名单中尚不存在的门店和供应商。
从销项发票（购买方 → 门店）和供应商发票汇总（供应商、开票公司）补，写 data/parsed/partners_new.csv，编码写"(新增)"。

用法: python src/new_partners.py
"""
import glob, os, re
import pandas as pd
from common import ROOT, PARSED, norm_name, month_files
from parse import read_table, parse_partners


def base_partners():
    path = os.path.join(PARSED, 'partners.csv')
    try:
        old = read_table(path, ['kind', 'name'])
    except Exception as e:
        print(f'!! partners.csv 读不出来，请核对往来单位名单（{e}）')
        old = pd.DataFrame(columns=['kind', 'name'])
    ready = set(old['kind'])
    if not old.empty and not {'customer', 'supplier'} <= ready:
        # 旧简表允许只有标题或空行。只核实缺的那类是否确实交了空表。
        raw = os.path.join(ROOT, 'data', 'raw', '往来单位名单.xls')
        if os.path.isfile(raw):
            try:
                source = parse_partners(raw)
                ready.update(source.attrs['read_kinds'] - set(source['kind']))
            except Exception as e:
                print(f'!! 往来单位名单.xls 无法核实空表，请检查原件（{e}）')
    missing = [name for k, name in [('customer', '门店客户'), ('supplier', '供应商')] if k not in ready]
    if missing:
        print(f'!! 往来单位名单.xls 没读到{"、".join(missing)}名单，暂停列出这类新增往来，请核对名单后重跑')
    return old, ready


def _supplier_names(path):
    try:
        d = read_table(path, ['公司名称'])
        return d.loc[d['公司名称'].ne(''), '公司名称'].unique()
    except Exception as e:
        print(f'!! {os.path.basename(path)} 读不到供应商公司名称，请核对发票汇总表（{e}）')
        return []


def month_suppliers(month):
    """partners_new 含其他月份，判断客户本月是否开始供货要单独查当月汇总表。"""
    try:
        files = month_files(month, '发票汇总', ('.xlsx', '.xls'))
    except FileNotFoundError:
        return set()
    return {norm_name(n) for f in files for n in _supplier_names(f) if norm_name(n)}


def main():
    old, ready = base_partners()
    have = {k: set(old[old['kind'] == k]['name'].map(norm_name)) for k in ('customer', 'supplier')}
    rows = []
    def add(kind, name, remark=''):
        if kind in ready and isinstance(name, str) and norm_name(name) and norm_name(name) not in have[kind]:
            have[kind].add(norm_name(name))
            rows.append(dict(kind=kind, code='(新增)', name=name.strip(), tax_id='', remark=remark if isinstance(remark, str) else ''))
    for f in glob.glob(os.path.join(ROOT, 'data', 'raw', '**', '*全量发票*.xlsx'), recursive=True):
        try:
            s = read_table(f, ['数电发票号码', '类型', '购买方名称', '门店名称'], sheet_name='发票基础信息1')
            s = s[s['数电发票号码'].ne('') & (s['类型'] != '服务费')]
            s = s[['购买方名称', '门店名称']]
        except Exception as e:
            print(f'!! {os.path.basename(f)} 读不到门店名称，请核对销项发票（{e}）')
            continue
        for r in s.drop_duplicates('购买方名称').itertuples():
            add('customer', r.购买方名称, r.门店名称)
    for f in glob.glob(os.path.join(ROOT, 'data', 'raw', '**', '*发票汇总*.xlsx'), recursive=True):
        for n in _supplier_names(f):
            add('supplier', n)
    pd.DataFrame(rows, columns=['kind', 'code', 'name', 'tax_id', 'remark']).to_csv(os.path.join(PARSED, 'partners_new.csv'), index=False, encoding='utf-8-sig')
    print('名单外新增', pd.Series([r['kind'] for r in rows]).value_counts().to_dict())


if __name__ == '__main__':
    main()
