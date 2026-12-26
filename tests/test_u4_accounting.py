"""归档按票号、订单号、各家分录和税额判断。"""
import contextlib
import io
from pathlib import Path
import shutil
import sys
import tempfile
from types import SimpleNamespace
from unittest.mock import patch

import pandas as pd

sys.dont_write_bytecode = True
ROOT = Path(__file__).resolve().parents[1]
MONTH, DAY = '2026-12', pd.Timestamp('2026-12-30')
A, B, C = '虚构甲商行', '虚构乙商行', '虚构丙商行'


def stock(no, company, inv, tax=13, total=113):
    rows = pd.DataFrame([['本月入库', company, company, inv, total-tax, tax, total]],
                        columns='kind sup co inv net tax tot'.split())
    return no, [('入库', '1405 库存商品', total-tax, 0), ('入库', '22219001 进项税额', tax, 0),
                ('入库', '1123 预付账款-09001-'+company, 0, total)], rows, []


def invoices(b, root):
    one = stock('记-21', A, '1234')
    two = stock('记-22', A, '5678', 3.29)
    make = lambda no, item: b.NEW(no, DAY, '入库', A, item[1])
    normal = [make('记-021', one), make('记-022', two)]
    log = io.StringIO()
    with contextlib.redirect_stdout(log):
        assert not b.link_stock([one,two], normal)
    assert not log.getvalue() and not any(v.get('review') for v in normal)
    assert normal[1]['tables'][0][1].values.tolist() == [['本月入库', A, A, '5678', 109.71, 3.29, 113]]
    vs = [make('记-021', two), make('记-022', one)]
    assert not b.link_stock([one, two], vs)
    assert [v['tables'][0][1]['发票号'].iloc[0] for v in vs] == ['5678', '1234']
    assert all(v['review'] for v in vs)
    three = stock('记-22', A, '9999')
    vs = [make('记-021', one), make('记-022', three)]
    vs[1]['summary'] = '入库 票号1234'
    assert not b.link_stock([one,three], vs)
    assert [v['tables'][0][1]['发票号'].iloc[0] for v in vs] == ['9999', '1234']
    v = make('记-021', one)
    v['summary'] = '入库 票号8888'
    assert b.link_stock([one], [v]) and not v['tables']
    second = stock('记-021', B, '2222', 26, 226)
    merged, = b.stock_groups([one, second])
    assert merged[0] == '记-021' and list(merged[2]['inv']) == ['1234','2222']
    # 三家公司合记，只有两家对调，已核实的一家不能说没记账。
    third = stock('记-023', C, '3333', 39, 339)
    v = b.NEW('记-031', DAY, '入库', '3家', stock('1', A, '', 26, 226)[1]+stock('2', B, '')[1]+third[1])
    rest = b.link_stock([one,second,third], [v])
    assert rest and list(v['tables'][0][1]['发票号']) == ['3333']
    ev = SimpleNamespace(stock=[one,second,third])
    left = str(b.unposted_invoices(MONTH,[v],ev,root))
    assert '没能配到凭证，请看一眼' in left and '3333' not in left and '还没有' not in left
    assert len(pd.read_excel(root/'供应商待核对发票.xlsx')) == 2
    v = b.NEW('记-031', DAY, '入库', '3家', one[1]+second[1]+third[1])
    assert not b.link_stock([one,second,third], [v])
    assert not b.unposted_invoices(MONTH,[v],ev,root) and len(v['tables'][0][1]) == 3

    def sales(company, tax, total, no, kind):
        return kind, '销售收入', [], pd.DataFrame([[company, company, no, DAY, total-tax, tax, total]],
                              columns='门店名称 购买方名称 数电发票号码 开票日期 金额 税额 价税合计'.split())
    entries = [sales(A,13,113,'0101','商品'), sales(A,6,106,'0102','服务'), sales(B,13,113,'0103','商品')]
    for lines in [[219], [113,106]]:
        v = b.NEW('记-101', DAY, '销售收入', '2家',
                  [('', '1122 应收账款-09001-'+A, amt,0) for amt in lines] +
                  [('', '1122 应收账款-09002-'+B,113,0), ('', '5001 主营业务收入',0,300), ('', '222100010099 销项税',0,32)])
        ev = SimpleNamespace(sales=entries)
        with contextlib.redirect_stdout(log):
            b.link_sales(entries,[v])
            assert not b.unposted_invoices(MONTH,[v],ev,root)
        assert list(v['tables'][0][1]['发票号']) == ['0101','0102','0103'] and not log.getvalue()
        ev.sales = entries + [sales(C,26,226,'0104','商品')]
        left = str(b.unposted_invoices(MONTH,[v],ev,root))
        assert '会计的账里还没有' in left and '0104' in left and '0103' not in left


def bank(b, root):
    rows = [[DAY,'记-021','本月入库','1123','预付账款-09001-'+A,A,0,113,MONTH,MONTH+'/记-021']]
    data = pd.DataFrame(rows, columns='date vno summary acct_code acct_name aux_name dr cr month vid'.split())
    pd.DataFrame([[1,MONTH+'/记-21','amount-swapped']], columns=['bid','vid','link_method']).to_csv(
        Path(b.PARSED,'bank_labeled.csv'), index=False)
    frame = pd.DataFrame([[DAY, A, A, -431.56, '转账支出', '采购款', '1/2/334455']],
                         index=[1], columns='date cp_name cp_norm amount type purpose ref'.split())
    ev = SimpleNamespace(bank=frame, exp={'vouchers':[], 'missing':[]}, stock=[], sales=[],
                         ali_m=pd.DataFrame(columns=['aid']), mt_bank={}, mt_ali={})
    with patch.object(b, 'load_vouchers', return_value=data):
        v, = b.real(MONTH,ev)
    assert not v['bids'] and ev.swapped == {1}
    left, _ = b.unfiled(MONTH,[v],ev,root,set(),True)
    assert '会计的账里还没有' in str(left) and '-431.56' in str(left)
    v['summary'] = '付款冲正'
    frame.loc[2] = [DAY,A,A,431.56,'冲正','冲正原流水号3344559','1/2/99']
    b.link_reversals(frame,{1,2},[v],lambda *_:0)
    assert not v['bids']
    frame.at[2,'purpose'] = '冲正原流水号334455'
    b.link_reversals(frame,{1,2},[v],lambda *_:0)
    assert v['bids'] == [1,2]


def payments(b, root):
    times = [DAY+pd.Timedelta(hours=h) for h in (9,15)]
    a = pd.DataFrame([[i,t,A,'在线支付',-83,'T'+str(i),'货款'] for i,t in enumerate(times)],
                     columns='aid time cp_name type amount trade_no goods'.split())
    od = pd.DataFrame([['104',A,8300,times[0]], ['105',A,8300,times[1]]], columns='订单编号 seller cents paid'.split())
    empty = pd.DataFrame(columns=['cp_name','amount'])
    with patch.object(b,'load_bank',return_value=empty), patch.object(b.ali,'load_alipay',return_value=a), \
         patch.object(b.ali,'load_1688',return_value=od), patch.object(b.meituan,'load_orders',return_value=pd.DataFrame()), \
         patch.object(b.expense_vouchers,'build',return_value={'vouchers':[]}), \
         patch.object(b.stockin,'vouchers_of',return_value=(None,[])), patch.object(b.sales,'vouchers_of',return_value=([],set())), \
         patch.object(b.ali,'payment_notes',return_value={1:'批付有多种凑法，请看一眼'},create=True):
        ev = b.Evidence(MONTH)
    ev.all1688 = od.rename(columns={'seller':'卖家'}).assign(实付款=83)
    def voucher(no):
        text = '支付阿里货款 订单号：'+no
        return b.NEW('记-'+no, DAY, text,A,[(text,b.ALIPAY,0,83),(text,'1123 预付账款-09001-'+A,83,0)])
    vs = [voucher('105'),voucher('104')]
    b.link_alipay(ev,vs,lambda *_:-83)
    assert [v['aids'] for v in vs] == [[1],[0]]
    for v in vs:
        b.finish(v,ev)
    assert vs[0]['state']=='看一眼' and '多种凑法' in str(vs[0]['notes'])
    assert vs[1]['state']=='齐' and not vs[1]['notes']
    wrong = voucher('105')
    wrong['aids'] = [0]
    b.finish(wrong,ev)
    assert wrong['state']=='对不上' and '104' in str(wrong['checks'])
    missing = voucher('999')
    b.link_alipay(ev,[missing],lambda *_:-83)
    assert not missing['aids'] and '999' in str(missing['ask'])
    ev.ali_m = a.iloc[:1].copy()
    ev.ali_m.loc[0,'amount'] = -166
    ev.by1688 = {0:[0,1]}
    log = io.StringIO()
    with contextlib.redirect_stdout(log):
        assert not b.audit_orders(MONTH,[],ev,True)
        left, _ = b.unfiled(MONTH,[],ev,root,set(),True)
    assert len(left)==1 and log.getvalue().count('!! ')==1 and '166.00' in str(left)
    detail = pd.read_excel(root/b.LEFT/'支付宝未入账流水.xlsx',sheet_name='订单明细',dtype=str)
    assert list(detail['订单编号']) == ['104','105']


if __name__ == '__main__':
    with tempfile.TemporaryDirectory(dir=ROOT) as tmp:
        root = Path(tmp)
        (root/'src').mkdir()
        shutil.copyfile(ROOT/'src/common.py', root/'src/common.py')
        sys.path[:0] = [str(root/'src'), str(ROOT/'src')]
        with patch('reportlab.pdfbase.ttfonts.TTFont'), patch('reportlab.pdfbase.pdfmetrics.registerFont'):
            import bundle
        Path(bundle.PARSED).mkdir(parents=True)
        invoices(bundle,root)
        bank(bundle,root)
        payments(bundle,root)
    print('OK')
