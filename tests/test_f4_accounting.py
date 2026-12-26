"""核对美团、退款、发票清单、送货单、未入账和未付款的资料。"""
import contextlib
import io
import json
from pathlib import Path
import shutil
import sys
import tempfile
from types import SimpleNamespace
from unittest.mock import patch

sys.dont_write_bytecode = True
project = Path(__file__).resolve().parents[1]
month = '2026-12'


def test():
    with tempfile.TemporaryDirectory(dir=project) as tmp:
        root = Path(tmp)
        shutil.copytree(project / 'src', root / 'src', ignore=shutil.ignore_patterns('__pycache__'))
        sys.path.insert(0, str(root / 'src'))
        with patch('reportlab.pdfbase.ttfonts.TTFont'), patch('reportlab.pdfbase.pdfmetrics.registerFont'):
            import bundle as b
        import pandas as pd
        import alipay_import
        out, raw, parsed = root / 'out', Path(b.RAW), Path(b.PARSED)
        for folder in [out, raw, parsed]:
            folder.mkdir(parents=True)
        day = pd.Timestamp('2026-12-06')
        names = ['样本甲商贸有限公司', '样本乙商贸有限公司']
        b.load_vouchers = lambda: pd.DataFrame(columns=['month', 'acct_code', 'acct_name'])
        b.load_partners = lambda: pd.DataFrame(columns=['kind', 'name', 'code'])
        b.stockin_short = lambda s: s[:3]
        pd.DataFrame(columns=['支付摘要']).to_excel(out / f'亿企导入_{month}.xlsx', index=False)
        bank = pd.DataFrame({'date': pd.to_datetime([]), 'amount': [], 'cp_name': []})
        ali = pd.DataFrame([[0, day, '在线支付', '样本三快公司', -60.01, 400],
                            [1, day, '在线支付', '样本三快公司', -90.02, 309.98],
                            [2, day, '在线支付', '样本三快公司', -10.02, 299.96],
                            [3, day, '退款', '样*', 7, 306.96],
                            [4, day, '退款', '样本三快公司', 8, 314.96],
                            [5, day, '退款', names[0], 9, 323.96]],
                           columns=['aid', 'time', 'type', 'cp_name', 'amount', 'balance'])
        table = pd.DataFrame({'订单编号': ['A', 'B', 'C'], '供应商': [*names, names[0]], '实付款': [60.01, 90.02, 10.02]})
        ev = SimpleNamespace(bank=bank, ali=ali, ali_m=ali, stock=[], sales=[], exp={'vouchers': []},
                             by1688={}, mt_bank={}, mt_ali={0: 0, 1: 1, 2: 2}, odmt=table.rename(columns={'供应商': 'company'}),
                             orders=lambda *_: [('美团订单明细', table, 160.05)], slips=b.load_slips())
        imported = pd.DataFrame({'支付摘要': ['售后退款', '售后退款', '阿里货款退回'], '收入金额': [7, 8, 9],
                                 '对方户名': list(ali.cp_name[3:]), '余额': list(ali.balance[3:]), '入账日期': ['20261206'] * 3})
        with patch.object(alipay_import, 'build', return_value=(imported, None)):
            vs = b.draft(month, ev)
        v = vs[0]
        assert [l[2] for l in v['lines']] == [70.03, 90.02, 0]
        assert v['lines'][-1] == ('支付样本甲货款,支付样本乙货款', '10129101 其他货币资金-支付宝', 0, 160.05)
        assert [r['summary'] for r in vs[1:]] == ['售后退款', '售后退款', '阿里货款退回']
        assert [r['lines'][1][3] for r in vs[1:]] == [7, 8, 9]
        assert vs[1]['lines'][1][1].startswith('19019101') and names[0] in vs[3]['lines'][1][1]
        # 借方两家挂反，合计仍相同。
        v['lines'][0] = (*v['lines'][0][:2], 90.02, 0)
        v['lines'][1] = (*v['lines'][1][:2], 70.03, 0)
        b.finish(v, ev)
        assert v['state'] == '对不上' and names[0] in str(v['checks'])

        ev.ali_m = ali.iloc[:1]
        ev.orders = lambda *_: [('美团订单明细', table.iloc[:1], 60.01)]
        log = io.StringIO()
        with contextlib.redirect_stdout(log):
            one, = b.draft(month, ev)
            b.finish(one, ev)
        assert one['lines'] == [('支付样本甲货款', '1123 预付账款-(新增)-' + names[0], 60.01, 0.0),
                                ('支付样本甲货款', '10129101 其他货币资金-支付宝', 0.0, 60.01)]
        assert one['state'] == '齐' and not one['notes'] and not log.getvalue()

        def stock(no, co):
            lines = [('入库', '1123 预付账款-09001-' + co, 0, 123.45)]
            rows = pd.DataFrame([['入库', '测试', co, no, 120, 3.45, 123.45]],
                                columns='kind sup co inv net tax tot'.split())
            return (no, lines, rows, [])

        def voucher(no, co):
            return b.NEW(no, day, '入库', lines=stock(no, co)[1])
        va, vb = voucher('记-021', names[0]), voucher('记-022', names[1])
        b.link_stock([stock('记-022', names[1]), stock('旧号', names[0])], [va, vb])
        for v, co in zip([va, vb], names):
            assert v['tables'][0][1]['开票公司'][0] == co and not v.get('ask')
        va, vb = voucher('记-021', names[0]), voucher('记-022', names[1])
        b.link_stock([stock('旧号', '样本丙公司')], [va, vb])
        ev.orders = lambda *_: []
        for v in [va, vb]:
            b.finish(v, ev)
            assert v['state'] == '看一眼' and '同额' in str(v['notes'])

        path = raw / '送货.pdf'
        path.write_bytes(b'slip pages')
        slips = pd.DataFrame([[path.name, i, names[0], month, 123.45, '未通过', str(path)] for i in [1, 2]],
                             columns='文件 页 供应商 日期 合计 自检 path'.split())
        prior = out / '凭证资料_2026-11'
        prior.mkdir()
        (prior / b.NOTE).write_text(json.dumps(dict(files={}, slips=[b.slip_key(path, 1)])), encoding='utf8')
        used = b.previous_slips(month, slips)
        assert used == {0}
        v = voucher('记-021', names[0])
        b.attach_slips(v, slips, used)
        b.finish(v, ev)
        assert v['state'] == '看一眼' and [d['page'] for d in v['docs']] == [2]
        with patch.object(b, 'build_pdf', return_value=0):
            result = b.write([v, voucher('记-022', names[1]) | {'amount': 123.45, 'state': '齐'}], ev, out, True)
        assert len(result) == 2 and result[0][8] == 0 and '打不开' in result[0][7]

        ev.bank = pd.DataFrame([[day, '样本甲店', 50, 'amount-ambiguous'], [day, '样本乙', -67.89, '']],
                               columns=['date', 'cp_name', 'amount', 'link_method'])
        v = b.NEW('记-001', day, '收到货款')
        v['bids'] = [0]
        b.finish(v, ev)
        assert v['state'] == '看一眼' and '这笔只凭金额对上，还有别家同样的金额' in str(v['notes'])
        ev.ali_m = ali.iloc[:0]
        paid, unpaid = raw / '报销甲.jpg', raw / '报销乙.jpg'
        paid.write_bytes(b'paid')
        unpaid.write_bytes(b'not paid')
        ev.exp = {'unpaid': [dict(party='样本丁', date=pd.NaT, amount=51.02, photos=[unpaid.name], rows=[])],
                  'vouchers': [dict(party='样本乙', date=day, bids=[1], docs=[dict(path=str(paid), kind='报销单', label='报销单 67.89')])]}
        with patch.object(b.expense_vouchers, 'form_paths', return_value={unpaid.name: str(unpaid)}):
            left = b.leftovers(month, [v], ev, out, set(), True)
        assert (out / b.LEFT / paid.name).read_bytes() == b'paid'
        assert (out / b.LEFT / '还没付款的报销单' / unpaid.name).read_bytes() == b'not paid'
        assert '还没付款，等付款那个月再归' in str(left) and '51.02' in str(left)
        assert str(left).count('会计的账里还没有这一笔') == 2 and '67.89' in str(left)
        assert (out / b.LEFT / '中行未入账流水.xlsx').exists()
        b.stockin.problems = lambda m: [('测试甲厂', '45.00', m)]
        b.sales.problems = lambda m: pd.DataFrame([{'问题': '测试乙店重复'}])
        index = out / '目录.xlsx'
        b.write_index([['费-01', pd.NaT, '费用', '', '', 0, '看一眼', '', 0, 0, '']], left, index, month, False)
        check = str(pd.read_excel(index, sheet_name='请核对').values.tolist())
        assert '测试甲厂' in check and '测试乙店重复' in check and '45.00' in check


if __name__ == '__main__':
    test()
    print('OK')
