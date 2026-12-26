"""单付、批付、没拆开的原因、两种接口和订单去重。"""
import contextlib
import io
import shutil
import sys
import tempfile
from pathlib import Path
from unittest.mock import patch

import pandas as pd

sys.dont_write_bytecode = True
PROJECT = Path(__file__).resolve().parents[1]
MONTH, SELLER = '2026-12', '虚构星例商贸店'


def run(b, root):
    day = pd.Timestamp('2026-12-09 10:00:00')
    before = day - pd.Timedelta(hours=18)
    a = pd.DataFrame([(0,before,SELLER,'在线支付',-61.5,'A101','纸巾'),
                      (1,day,SELLER,'在线支付',-61.5,'A102','纸杯'),
                      (2,day,'','在线支付',-10,'P103','批付'),
                      (3,day,'','在线支付',-34,'P123','另一笔批付'),
                      (4,day,'虚构揽件店','在线支付',-9,'A7','退货运费')],
                     columns='aid time cp_name type amount trade_no goods'.split())
    od = pd.DataFrame([['102',SELLER,6150,day],['101',SELLER,6150,before],['103',SELLER,1000,day]],
                      columns='订单编号 seller cents paid'.split())
    # 用真的公共函数：两笔同额单付各配各的订单，一张订单只用一次
    links = b.order_links(a, od, {})
    assert links[2] == [2] and sorted(links[0] + links[1]) == [0, 1], links
    def single(a, od, used=()):      # 批付匹配里也会先调用它留出单付的订单
        return {k: v for k, v in {0:1, 1:0}.items() if v not in used}
    out = root / 'out'
    out.mkdir()
    pd.DataFrame(columns=['支付摘要']).to_excel(out/f'亿企导入_{MONTH}.xlsx',index=False)
    pd.DataFrame([['标题','',''],['金　额','时\n间','原因'],['－３４.００',day,' 模拟没拆单 ']]).to_excel(
        out/f'亿企导入_支付宝_待确认_{MONTH}.xlsx',header=False,index=False)
    bank = pd.DataFrame(dict(date=pd.to_datetime([]),cp_name=[],amount=[]))
    with patch.object(b.ali, 'match_1688_single', single, create=True), \
         patch.object(b.ali, 'unsplit_reasons', return_value={3:'订单超过上限'}, create=True), \
         patch.object(b, 'load_bank', return_value=bank), patch.object(b.ali,'load_alipay',return_value=a), \
         patch.object(b.ali,'load_1688', return_value=od), patch.object(b.meituan,'load_orders',return_value=pd.DataFrame()), \
         patch.object(b.expense_vouchers,'build',return_value={'vouchers':[]}), \
         patch.object(b.stockin, 'vouchers_of',return_value=(None,[])), patch.object(b.sales,'vouchers_of',return_value=([],set())):
        ev = b.Evidence(MONTH)
    assert ev.by1688 == {0:[1],1:[0],2:[2]} and ev.reasons[3] == '订单超过上限'
    assert b.payment_reasons(MONTH,ev)[3] == '模拟没拆单'
    with patch.object(b.ali,'match_1688_single', return_value={0:1,1:1}, create=True):
        issues = {}
        assert b.order_links(a,od,issues) == {0:[1],2:[2]} and '101' in issues[1]

    folder = Path(b.ali.B2,'阿里平台')
    folder.mkdir(parents=True)
    head = ['数　量','单价(元)','订单编号','实付款（元）','卖家公司名','货品标题','订单付款\n时间']
    rows = [[1,'１,２００.５０','101','６１.５０',SELLER+'　','纸巾',before],
            ['２','６','', '-', '', '附加品', ''],[1,61.50,'102',61.50,SELLER,'纸杯',day],[1,10,'103',10,SELLER,'测试',day]]
    for k in ('甲','乙'):
        pd.DataFrame([['订单清单'],head,*rows]).to_excel(folder/(k+'.xlsx'),header=False,index=False)
    pd.DataFrame([[*head,'数 量']]).to_excel(folder/'坏表.xlsx',header=False,index=False)
    log = io.StringIO()
    with contextlib.redirect_stdout(log):
        t = ev.all1688 = b.load_1688_rows()
    assert '坏表.xlsx' in log.getvalue() and '数量列重名' in log.getvalue()
    assert t['订单编号'].tolist() == ['101','101','102','103'] and t['卖家'].tolist()==[SELLER]*4
    assert t['单价'].tolist() == [1200.5,6,61.5,10] and pd.isna(t['实付款'].iloc[1])
    with patch.object(b,'load_vouchers',return_value=pd.DataFrame(columns=['month','acct_code','acct_name'])), \
         patch.object(b,'load_partners',return_value=pd.DataFrame(columns=['kind','name','code'])):
        vs = b.draft(MONTH, ev)
    log = io.StringIO()
    with contextlib.redirect_stdout(log):
        for v in vs:
            b.finish(v,ev)
    no = next(v for v in vs if v['aids']==[3])
    freight = next(v for v in vs if v['aids']==[4])
    assert no['summary']=='支付阿里货款（订单没对上）' and no['state']=='看一眼' and '订单超过上限' in str(no['notes'])
    assert freight['summary']=='支付阿里退货快递费' and freight['state']=='齐'
    assert log.getvalue().count('!! ')==1
    assert not b.audit_orders(MONTH,vs,ev)
    first = next(v for v in vs if v['aids']==[0])
    assert first['state']=='齐' and first['amount']==61.5 and not first['notes']
    assert '101' in str(b.audit_orders(MONTH,vs+[first],ev))
    assert '没有归到凭证' in str(b.audit_orders(MONTH,[v for v in vs if v is not first],ev))


if __name__ == '__main__':
    with tempfile.TemporaryDirectory(dir=PROJECT) as tmp:
        root = Path(tmp)
        (root/'src').mkdir()
        shutil.copyfile(PROJECT/'src/common.py', root/'src/common.py')
        sys.path[:0] = [str(root/'src'), str(PROJECT/'src')]
        with patch('reportlab.pdfbase.ttfonts.TTFont'), patch('reportlab.pdfbase.pdfmetrics.registerFont'):
            import bundle
        run(bundle, root)
    print('OK')
