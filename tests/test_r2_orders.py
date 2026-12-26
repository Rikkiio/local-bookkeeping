"""美团店铺、单付占单与批付未拆原因，全部使用虚构订单。"""
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
import shutil
import sys
import tempfile
from unittest.mock import patch
import pandas as pd

sys.dont_write_bytecode = True
base = Path(__file__).resolve().parents[1]
A, B = '模拟市云帆Ａ（东岸）供货公司', '模拟山砂包装公司'
when = pd.Timestamp('2026-12-06 12:00:00')
month = '2026-12'


def payments(rows):
    df = pd.DataFrame(rows, columns='trade_no cp_name amount goods'.split())
    df['balance'] = 5000 + df.amount.cumsum()
    return df.assign(type='在线支付', time=when, aid=range(len(df)), memo='')


def meituan_orders():
    folder = Path(meituan.DIR)
    folder.mkdir(parents=True)
    path = folder/'美团平台对应公司名称表.xlsx'
    pd.DataFrame([['公司 名称', '店\n铺', '', '店铺', '公司　名称'], [A, ' 甲店', '', '乙店　', B]]).to_excel(
        path, startrow=9, index=False, header=False)
    cols = ['付款\n时间', '订单 实付', '店铺', '订单编号', '支付方式', '公司名称']
    rows = [[when, '１，０２５．１１', '甲店　', ' 001 ', ' 支付宝 ', '云帆A(东岸)供货公司'],
            [when, 50, '乙店', '002', '中行', None]]
    f = folder/'美团订单明细.xlsx'
    pd.DataFrame(rows, columns=cols).to_excel(f, startrow=3, index=False)
    p = payments([('T', '三快模拟收款方', -1025.11, '美团订单号001')])
    with redirect_stdout(StringIO()) as log, patch.object(alipay_import, 'load_alipay', return_value=p):
        od = meituan.load_orders()
        table, rv = alipay_import.build(month)
    assert od.company.tolist() == [A, B] and od.cents.tolist() == [102511, 5000]
    assert table['对方户名'].tolist() == [A] and rv.empty and '!! ' not in log.getvalue(), (table, rv, log.getvalue())
    rows[0][-1] = ' '+B+'　'
    rows[1][-1] = A
    pd.DataFrame(rows, columns=cols).to_excel(f, startrow=3, index=False)
    with redirect_stdout(StringIO()) as log, patch.object(alipay_import, 'load_alipay', return_value=p), \
            patch.object(alipay_vouchers, 'load_alipay', return_value=p):
        table, rv = alipay_import.build(month)
        draft, review = alipay_vouchers.build(month)
        od = meituan.load_orders()
    assert table['对方户名'].tolist() == [B] and B in draft.loc[0, '科目']
    for text in (log.getvalue(), rv.loc[0, '原因'], review.loc[0, '原因']):
        assert all(x in text for x in ('001', '甲店', A, B, '看一眼'))
    assert '!! ' in log.getvalue() and '1,025.11' in log.getvalue()
    bank = pd.DataFrame([dict(bid=4, type='B2B支付', date=when.normalize(), amount=-50, ref='002', cp_name='三快模拟收款方')])
    issues = {}
    assert meituan.match_orders(bank, od, issues) == {4: [1]} and '乙店' in issues[4]
    same = od.assign(支付方式='支付宝', cents=102511, company_issue='')
    p['goods'] = ''
    issues = {}
    assert ali.match_meituan_alipay_orders(p, same, issues) == {0: 0}
    assert all(x in issues[0] for x in ('001', '002', '看一眼', A, B))
    same.loc[0, 'paid'] += pd.Timedelta(seconds=3)
    issues = {}
    assert ali.match_meituan_alipay_orders(p, same, issues) == {0: 1} and not issues
    pd.DataFrame([rows[0]], columns=cols[:-1]+['订单　实付']).to_excel(folder/'坏订单明细.xlsx', index=False)
    with redirect_stdout(StringIO()) as log:
        assert len(meituan.load_orders()) == 2
    assert '坏订单明细.xlsx' in log.getvalue() and '重名列 订单实付' in log.getvalue()


def single():
    folder = Path(ali.B2)/'阿里平台'
    folder.mkdir(parents=True)
    cols = ['实付款（元）', '卖家 公司名', '订单\n编号', '支付宝交易号', '订单付款时间']
    orders = [['１，０８２．５０', A+'　', ' 001', 'X1', when],
              [1082.5, A, '002', 'X2', when+pd.Timedelta(minutes=1)],
              [1082.5, A, '003', 'X3', when+pd.Timedelta(minutes=2)]]
    pd.DataFrame(orders, columns=cols).to_excel(folder/'模拟订单.xlsx', startrow=2, index=False)
    with redirect_stdout(StringIO()) as log:
        od = ali.load_1688()
        assert od['订单编号'].tolist() == ['001', '002', '003'] and od.seller.tolist() == [A]*3
        assert od.cents.tolist() == [108250]*3
        a = payments([('D1', A, -1082.5, ''), ('D2', A, -1082.5, '订单号001'), ('X3', A, -1082.5, '')])
        od.index = [7, 10, 15]
        assert ali.match_1688_single(a, od) == {0: 10, 1: 7, 2: 15}
        assert ali.match_1688_single(a, od, used=[10]) == {1: 7, 2: 15}
        a.loc[1, 'goods'] = ''
        a.loc[1, 'time'] = when+pd.Timedelta(minutes=1)
        assert ali.match_1688_single(a, od) == {0: 7, 1: 10, 2: 15}
        assert ali.match_1688_single(a, od.iloc[:1]) == {0: 7}
    assert '!! ' not in log.getvalue()
    # 同额单付先占用，批量拆分、整理资料、导入表共用相同的订单行号。
    a = payments([('P1', '', -1082.50, ''), ('X1', A, -1082.5, '')])
    od = od.iloc[:2].copy()
    od.loc[10, 'seller'] = B
    assert ali.match_1688_orders(a, od) == {0: [10]}
    assert ali.match_1688_single(a, od, [10]) == {1: 7}
    with patch.object(alipay_import, 'load_alipay', return_value=a), patch.object(alipay_import, 'load_1688', return_value=od):
        table, rv = alipay_import.build(month)
    assert rv.empty and table.values.tolist() == [
        ['20261206', '支付阿里货款', None, 1082.5, 3917.5, B, None],
        ['20261206', '支付阿里货款', None, 1082.5, 2835, A, None]]
    tie = payments([('D', A, -1082.50, '')])
    issues = {}
    assert ali.match_1688_single(tie, od.assign(seller=A, paid=when), issues=issues) == {0: 7}
    assert all(x in issues[0] for x in ('001', '002', '看一眼'))


def unsplit():
    p = payments([('P1', '', -60.1, ''), ('P2', '', -90, '')])
    two = pd.DataFrame(dict(seller=[A, B], paid=when, cents=6010))
    reasons = ali.unsplit_reasons(p, two)
    assert list(reasons) == [1] and '凑不出' in reasons[1] and '90.00' in reasons[1]
    many = pd.concat([two]*35, ignore_index=True)
    reasons = ali.unsplit_reasons(p, many)
    assert len(reasons) == 2 and all('70 张' in x and '超过 60' in x for x in reasons.values())
    with patch.object(alipay_import, 'load_alipay', return_value=p), patch.object(alipay_import, 'load_1688', return_value=many):
        table, rv = alipay_import.build(month)
    assert rv['原因'].tolist() == list(reasons.values()) and table['余额'].tolist() == [4939.9, 4849.9]


if __name__ == '__main__':
    with tempfile.TemporaryDirectory(dir=base) as tmp, pd.option_context('io.excel.xlsx.writer', 'openpyxl'):
        src = Path(tmp)/'src'
        shutil.copytree(base/'src', src, ignore=shutil.ignore_patterns('__pycache__'))
        sys.path.insert(0, str(src))
        import ali, alipay_import, alipay_vouchers, common, meituan
        parsed = Path(common.PARSED)
        parsed.mkdir(parents=True)
        pd.DataFrame([['supplier', '09001', A], ['supplier', '09002', B]],
                     columns=['kind', 'code', 'name']).to_csv(parsed/'partners.csv', index=False)
        pd.DataFrame(columns='date month dr cr acct_code acct_name aux_name'.split()).to_csv(parsed/'vouchers.csv', index=False)
        single()
        unsplit()
        meituan_orders()
        pd.DataFrame(columns=['实付款(元)', '卖家公司名', '订单编号']).to_excel(Path(ali.B2)/'阿里平台'/'坏订单.xlsx', index=False)
        with redirect_stdout(StringIO()) as log:
            assert len(ali.load_1688()) == 3
        assert '坏订单.xlsx' in log.getvalue() and '缺列 订单付款时间' in log.getvalue()
    print('OK')
