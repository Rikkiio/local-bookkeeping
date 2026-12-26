"""只用临时订单和流水。python -E -X utf8 tests/test_f2_orders.py"""
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
import random
import shutil
import sys
import tempfile
from time import perf_counter
from unittest.mock import patch

import pandas as pd
import openpyxl

sys.dont_write_bytecode = True
base = Path(__file__).resolve().parents[1]
(base / 'test_data').mkdir(exist_ok=True)
tmp = tempfile.TemporaryDirectory(dir=base / 'test_data')
root = Path(tmp.name)
shutil.copytree(base / 'src', root / 'src', ignore=shutil.ignore_patterns('__pycache__'))
sys.path.insert(0, str(root / 'src'))
import ali, alipay_import, alipay_vouchers, common, link, meituan

A, B, C = ['模拟' + n + '号供货公司' for n in '123']
MT = '模拟三快收款公司'
day = pd.Timestamp('2026-12-12 10:00:00')
month = '2026-12'


def subsets():
    # 从小到大枚举位掩码，等同原算法优先保留最早出现的那组。
    rng = random.Random(12)
    for n in range(1, 12):
        c = [(i, rng.randint(1, 16), rng.choice([A, B, C])) for i in range(n)]
        first, totals = {}, {}
        for mask in range(1, 1 << n):
            hit = [i for i in range(n) if mask >> i & 1]
            shares = tuple(sum(c[i][1] for i in hit if c[i][2] == co) for co in [A, B, C])
            first.setdefault(sum(shares), hit)
            totals.setdefault(sum(shares), set()).add(shares)
        for target in range(1, max(first) + 2):
            hit = link.subset_sum([(i, v) for i, v, _ in c], target)
            assert hit == first.get(target)
            if hit:
                assert link.different_seller_totals(c, hit) == (len(totals[target]) > 1)
    assert link.subset_sum([(1, 5), (2, 4)], 4, max_n=1) is None
    assert link.subset_sum([(1, -1), (2, 5)], 4) == [1, 2]
    assert not link.different_seller_totals([(1, 7, A), (2, 5, A), (3, 2, A+' '), (4, 3, B)], [1, 4])
    # 第 60 单才凑够。互质的分值，不靠整元缩小目标。
    ns = [rng.randrange(310001, 330000) for _ in range(59)]
    ns.append(20000000 - sum(ns))
    c = [(i, v, str(i)) for i, v in enumerate(ns)]
    start = perf_counter()
    hit = link.subset_sum(list(enumerate(ns)), 20000000, 60)
    assert hit == list(range(60)) and not link.different_seller_totals(c, hit)
    assert perf_counter() - start < 2


def payments(entries):
    rows, balance = [], 50000
    for aid, (no, co, value, goods) in enumerate(entries):
        balance -= value
        rows.append([aid, day + pd.Timedelta(seconds=aid), '在线支付', no, co, -value/100, balance/100, goods, ''])
    return pd.DataFrame(rows, columns='aid time type trade_no cp_name amount balance goods memo'.split())


def imports(a, od):
    with (patch.object(alipay_import, 'load_alipay', return_value=a), patch.object(alipay_import, 'load_1688', return_value=od),
          patch.object(alipay_vouchers, 'load_alipay', return_value=a), patch.object(alipay_vouchers, 'load_1688', return_value=od)):
        table, review = alipay_import.build(month)
        lines, asks = alipay_vouchers.build(month)
    return table, review, lines, asks


def batch():
    od = pd.DataFrame({'seller': [A, B, C], 'cents': [6010, 6010, 4000],
                       'paid': [day + pd.Timedelta(seconds=i) for i in range(3)]})
    p = ('P1', '', 10010, '')
    table, rv, lines, asks = imports(payments([p]), od)
    assert table['对方户名'].tolist() == [A, C] and table['余额'].tolist() == [439.9, 399.9]
    assert len(rv) == len(asks) == 1 and rv.iloc[0]['金额'] == -100.10
    for why in (rv.iloc[0]['原因'], asks.iloc[0]['原因']):
        assert '这笔不止一种凑法，请看一眼' in why and '100.10' in why
    # 后入账的明确单付也要先扣掉。照原来每个卖家一行，余额逐行相接。
    table, rv, lines, asks = imports(payments([p, ('D1', A, 6010, '')]), od)
    assert rv.empty and asks.empty
    assert table.values.tolist() == [
        ['20261212', '支付阿里货款', None, 60.10, 439.9, B, None],
        ['20261212', '支付阿里货款', None, 40, 399.9, C, None],
        ['20261212', '支付阿里货款', None, 60.10, 339.8, A, None]]
    assert lines['借方金额'].dropna().tolist() == [60.1, 40, 60.1]
    assert imports(payments([p]), od.assign(seller=[A, A, C]))[1].empty
    assert '凑不出' in imports(payments([p]), od.iloc[:1])[1].iloc[0]['原因']
    many = pd.concat([od] * 21, ignore_index=True)
    assert '超过' in imports(payments([p]), many)[1].iloc[0]['原因']


def platforms():
    directory = Path(meituan.DIR)
    directory.mkdir(parents=True)
    wb = openpyxl.Workbook()
    wb.active.append(['店铺', '公司名称'])
    wb.active.append(['甲店', A])
    extra = wb.create_sheet()
    extra.append(['店铺', '公司名称', None, '店铺', '公司名称'])
    extra.append(['甲店', C, None, '乙店', B])
    extra.append(['空店', '（空白）', None, '(空白)', A])
    extra.cell(1048576, 4).number_format = '0.00'
    wb.save(directory / '美团平台对应公司名称表.xlsx')
    rows = [['10', '201', '甲店', '对公支付', 88], ['11', '202', '乙店', '支付宝', 88],
            ['12', '203', '甲店', '支付宝', 88], ['13', '204', '空店', '支付宝', 11],
            ['14', '205', '乙店', '网银', 88], ['12', '203', '甲店', '支付宝', 88]]
    pd.DataFrame(rows, columns='订单编号 交易单号 店铺 支付方式 订单实付'.split()).assign(付款时间=day).to_excel(
        directory / '美团订单明细.xlsx', index=False, engine='openpyxl')
    log = StringIO()
    with redirect_stdout(log):
        od = meituan.load_orders()
    assert log.getvalue().count('!! ') == 1 and A in log.getvalue() and C in log.getvalue()
    assert od.loc[[0, 1, 3], 'company'].tolist() == [A, B, '空店']
    bank = pd.DataFrame(dict(bid=[0, 1], date=day.normalize(), cp_name=MT, type='B2B支付', amount=-88))
    assert not meituan.match_orders(bank, od)
    bank['ref'] = ['201', '14']
    assert meituan.match_orders(bank, od) == {0: [0], 1: [4]}
    bank['ref'] = ['202', '201']
    assert meituan.match_orders(bank, od) == {1: [0]}
    conflict = pd.concat([od, od.iloc[:1].assign(支付方式='支付宝')], ignore_index=True)
    assert not meituan.match_orders(bank, conflict)
    one = ('A1', MT, 8800, '美团订单-11')
    two = ('A2', MT, 8800, '美团订单-203')
    p = payments([one, two, two, ('A4', MT, 1100, '美团订单-204')])
    hits = ali.match_meituan_alipay_orders(p, od)
    assert {k: od.at[i, '订单编号'] for k, i in hits.items()} == {0: '11', 1: '12', 3: '13'}
    empty = ali.load_1688()
    with patch.object(meituan, 'load_orders', return_value=od):
        table, rv, lines, asks = imports(p, empty)
        assert table['对方户名'][:2].tolist() == [B, A]
        assert len(rv) == len(asks) == 2 and '空店' in rv.iloc[-1]['原因']
        assert lines['借方金额'].dropna().tolist() == [88, 88]
        no_id = ('X', MT, 8800, '美团采购')
        assert not ali.match_meituan_alipay_orders(payments([('D', MT, 8800, '交易单号-201')]), od)
        assert '多家' in imports(payments([no_id]), empty)[1].iloc[0]['原因']
        assert imports(payments([no_id, one]), empty)[0]['对方户名'].tolist() == [A, B]


def missing_files():
    # 三种资料都没给，或给的文件损坏，也能让后面的表继续做。
    assert alipay_import.build(month)[0].empty
    for folder, name in [('银行流水', '示例支付宝-202612.xls'), ('阿里平台', '订单.xlsx'), ('美团平台', '订单明细.xlsx')]:
        f = Path(ali.B2) / folder / name
        f.parent.mkdir(parents=True, exist_ok=True)
        f.write_bytes(b'broken')
    log = StringIO()
    with redirect_stdout(log):
        assert alipay_import.build(month)[0].empty
    assert len([x for x in log.getvalue().splitlines() if x.startswith('!! ')]) == 3


if __name__ == '__main__':
    with tmp:
        parsed = Path(common.PARSED)
        parsed.mkdir(parents=True)
        pd.DataFrame(columns='date dr cr acct_code acct_name aux_name month'.split()).to_csv(parsed/'vouchers.csv', index=False)
        pd.DataFrame([['supplier', f'{9000+i:05d}', n] for i, n in enumerate([A, B, C])],
                     columns=['kind', 'code', 'name']).to_csv(parsed/'partners.csv', index=False)
        with patch.object(meituan, 'load_orders', return_value=pd.DataFrame(columns=[
                '订单编号', '交易单号', 'company', '支付方式', 'cents', 'paid'])):
            batch()
        platforms()
        subsets()
        with (patch.object(ali, 'B2', str(root/'模拟损坏')),
              patch.object(meituan, 'DIR', str(root/'模拟损坏'/'美团平台'))):
            missing_files()
    print('OK')
