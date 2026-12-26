"""同额凭证、退款、补件、部分账、跨页和正常 PDF。"""
import contextlib
import io
import shutil
import sys
import tempfile
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import pandas as pd
import pymupdf

sys.dont_write_bytecode = True
PROJECT = Path(__file__).resolve().parents[1]
DAY = pd.Timestamp('2026-12-31')
MONTH = '2026-12'
A, B = '虚构甲门店', '虚构乙门店'


def run(b, root):
    out = root / 'out'
    out.mkdir()

    def sales(co, no, tax=13, kind='商品'):
        t = pd.DataFrame([[co, co, no, DAY, 113-tax, tax, 113]],
                         columns='门店名称 购买方名称 数电发票号码 开票日期 金额 税额 价税合计'.split())
        return kind, '销售收入' if kind == '商品' else '服务费收入', [], t

    def voucher(no, co, tax=13, text='销售收入'):
        return b.NEW(no, DAY, text, co, [(text, '1122 应收账款-09001-'+co, 113, 0),
                                          (text, '50019101 主营业务收入', 0, 113-tax),
                                          (text, '222100010099 销项税额', 0, tax)])

    s1, s2, s3 = sales(A, '0101'), sales(B, '0102'), sales(A, '0103', 6, '服务费')
    vs = [voucher('记-1', B), voucher('记-2', A, 6, '服务费收入'), voucher('记-3', A)]
    log = io.StringIO()
    with contextlib.redirect_stdout(log):
        b.link_sales([s1, s2, s3], vs)
    assert not log.getvalue() and not any(v.get('review') for v in vs)
    assert [v['tables'][0][1].iloc[0].tolist() for v in vs] == [
        [B,B,'0102','2026-12-31',100,13,113], [A,A,'0103','2026-12-31',107,6,113],
        [A,A,'0101','2026-12-31',100,13,113]]
    # 只有税额能区分，同一张表的两户分别有同额凭证。
    rev = [voucher('1', A, 7), voucher('2', A)]
    b.link_sales([s1, sales(A, '0104', 7)], rev)
    assert rev[0]['tables'][0][1]['发票号'].tolist() == ['0104']
    ties = [voucher('甲', A), voucher('乙', A)]
    b.link_sales([s1, sales(A, '0199')], ties)
    assert all(v['review'] and '0199' in str(v['ask']) and '0101' in str(v['ask']) for v in ties)
    branch = [b.NEW('记-11', DAY, '收到东店货款', lines=[('', '1122 应收账款', 0, 113)]),
              b.NEW('记-12', DAY, '收到西店货款', lines=[('', '1122 应收账款', 0, 113)])]
    branch[0]['bids'], branch[1]['bids'] = [1], [0]
    bank = pd.DataFrame([[DAY, '虚构总店', 113, x] for x in ['东店货款','西店货款']],
                        columns=['date','cp_norm','amount','purpose'])
    b.check_receipt_purpose(branch, bank)
    assert [v['bids'] for v in branch] == [[0], [1]] and all(v['review'] for v in branch)
    # 同号换业务；旧清单改动和附件必须跟着旧票号走。两个新去处各有一半时留待核对。
    for v in vs:
        v['keys'] = b.stable_ids(v, None, None)
    extra = dict(keys=vs[0]['keys'], no='记-3', ids=[], origin='记-3 原位置')
    assert b.original_voucher(extra, vs) is vs[0]
    assert b.original_voucher(extra, vs[1:]) is None
    assert b.original_voucher(dict(extra, keys=[]), vs) is vs[2]
    assert b.original_voucher(dict(extra, keys=vs[0]['keys']+vs[2]['keys']), vs) is None
    for name in ('签收.txt', '发票清单.xlsx'):
        p = out/name
        p.write_bytes(name.encode())
        x = dict(extra, path=str(p), name='补 '+name)
        left = []
        b.give_back([x], vs[1:], out, left)
        assert '记-3 原位置' in str(left) and (out/b.LEFT/x['name']).read_bytes() == p.read_bytes()
    accrual = b.NEW('记-03', DAY, '计提', A, [('计提','2241 其他应付款-09001-'+A,0,113)])
    assert b.stable_ids(accrual, None, None) != b.stable_ids(dict(accrual, lines=[('计提','2241 其他应付款-09001-'+B,0,113)]), None, None)
    g = pd.concat([s1[3], s2[3]], ignore_index=True)
    partial = [voucher('1', A)]
    joined = ('商品','销售收入',[],g)
    b.link_sales([joined], partial)
    ev = SimpleNamespace(sales=[joined], summary=pd.DataFrame([['0222',A,100]], columns=['inv','co','tot']))
    left = str(b.unposted_invoices(MONTH, partial, ev, out))
    assert '0102' in left and '0222' in left and '0101' not in left and '会计的账里还没有这一笔' in left
    ev.sales = [sales(B, str(i)) for i in range(11)]
    result = b.unposted_invoices(MONTH, [], ev, out)
    assert '另有 11 张' in result[0][1] and '1,243.00' in result[0][1]
    assert len(pd.read_excel(out/result[0][0])) == 11

    # 退款的付款人是平台，订单能查到实际卖家。
    ev.od1688 = pd.DataFrame([['1001', A], ['1002', B]], columns=['订单编号','seller'])
    ev.ali_m = pd.DataFrame([[i, DAY, '退款', '模拟平台', 29, 'NP100'+str(i+1)] for i in range(2)],
                            columns='aid time type cp_name amount memo'.split())
    refunds = [b.NEW(co, DAY, '阿里货款退回', co, [('', b.ALIPAY, 29, 0), ('', '1123 预付-09001-'+co, 0, 29)]) for co in (B,A)]
    b.link_alipay(ev, refunds, lambda *_: 29)
    assert [v['aids'] for v in refunds] == [[1],[0]]
    # 一张合订本一页一次写入标黄，续页和页内下一笔同页时也只插一页。
    bankdir = Path(b.RAW, '银行流水')
    bankdir.mkdir(parents=True)
    with pymupdf.open() as doc:
        for lines in [['| 1 |261231|A|','| 2 |261231|B|'], ['| | | | tail |','| | | | end |','| 3 |261231|C|']]:
            p = doc.new_page()
            for i, line in enumerate(lines):
                p.insert_text((40+i*20, 760), line, rotate=90)
        doc.save(bankdir/'mock.pdf')
    bank = pd.DataFrame([['mock.pdf', 1, 1, 1], ['mock.pdf',1,2,2], ['mock.pdf',2,3,2]],
                        columns='src page seq page_end'.split())
    for frame in (bank, bank.drop(columns='page_end')):
        st = b.Statement(frame)
        with pymupdf.open() as doc:
            st.add(doc, [1])
            assert len(doc) == 2 and 'tail' in doc[1].get_text()
            assert all(page.get_drawings()[0]['fill'][0] == 1 for page in doc)
            assert doc[0].get_drawings()[0]['rect'].x0 > 43
            assert doc[1].get_drawings()[0]['rect'].x1 < 74
        with pymupdf.open() as doc:
            st.add(doc, [0,1,2])
            assert len(doc) == 2 and len(st.docs) == 1
            assert all(len(p.get_contents()) <= 5 for p in doc)
        for f in st.docs.values():
            f.close()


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
