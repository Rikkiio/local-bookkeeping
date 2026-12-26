"""虚构对账。错科目、错公司、无法核实、退款的两种记法和同户合记。"""
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
import sys
import tempfile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT/'src'))
import delivery as d
import reconcile as rec

A, B = '模拟森河商贸公司', '模拟月桂商贸公司'
DAY = '2027-01-11'
VID = '2027-01/记-031'


def row(name, amount, summary, **extras):
    r = dict.fromkeys(d.BASE, '')
    r.update(日期=DAY, 对方户名=name, 金额=amount, 银行用途=summary, 我们写的摘要=summary, 导入文件行号=3, 待确认='否')
    return dict(r, **extras)


def line(code, detail, n, summary=''):
    return dict(vid=VID, date=DAY, acct_code=code, acct_name=detail, aux_name='', summary=summary,
                cr=max(n, 0), dr=max(-n, 0))


def alipay():
    for n, text in [(-1127.07, '支付阿里货款'), (99, '阿里货款退回')]:
        p = row(A, n, text, 订单公司=A if n < 0 else '')
        for code, title in [('1122', '应收账款'), ('1123', '预付账款')]:
            v = [line(d.ALIPAY, '支付宝', -n), line(code, title+'-09012-'+A, n)]
            checks, free = rec.compare_companies('支付宝', [p], {VID: v})
            assert not free and checks[0].status == ('一样' if code == '1123' else '不一样')
            if code == '1122':
                assert checks[0].who == rec.ACCOUNTANT and '1123' in checks[0].why and '1122' in checks[0].why
    v = [line(d.ALIPAY, '支付宝', -99), line('19019101', '待处理财产损溢-售后', 99)]
    assert rec.compare_companies('支付宝', [p], {VID: v})[0][0].status == rec.REFUND
    v = [line(d.ALIPAY, '支付宝', 300), line('1123', '预付账款-09012-'+A, -200),
         line('1122', '应收账款-09012-'+A, -100)]
    assert rec.compare_companies('支付宝', [row(A, -300, '支付阿里货款')], {VID: v})[0][0].status == '不一样'


def drafts():
    for kind, code, sign, name in [('收入', '1122', -1, '应收账款'), ('入库', '1123', 1, '预付账款')]:
        subject = name+'-09001-'+A
        drafts = [row(A, n, kind, 科目=code+' '+subject, 凭证号=str(i)) for i, n in enumerate((483.91, 1802))]
        for delta in (0, 0.01):
            actual = line(code, subject, (2285.91 + delta)*sign, kind)
            checks, free = rec.compare_companies(kind, drafts, {VID: [actual]})
            if delta:
                assert not any(c.status == '一样' for c in checks)
            else:
                assert not free and all(c.status == '一样' for c in checks)


def bank():
    for use, code, prefix in [('借款', '2241', '其他应付款-'), ('保证金', '224190030018', '其他应付款-保证金-')]:
        for name in (A, B, '门店'):
            p = row(A, 12345, use, 待确认='是' if use == '保证金' else '否')
            v = line(code, prefix+name, 12345, use)
            c, = rec.compare_bank([p], {d.key(p): v}, {VID: [v]})
            if name == A:
                assert c.status == '一样'
            elif name == B:
                assert c.status == '不一样' and c.who == rec.ACCOUNTANT and A in c.why and B in c.why
            else:

                assert c.status == ('一样' if use == '保证金' else rec.UNKNOWN), (use, c.status)
    ps = [row(A, -101.01, '支付货款'), row(B, -202.02, '支付货款')]
    vs = [line('1123', '预付账款-09001-'+A, -202.02), line('1123', '预付账款-09002-'+B, -101.01)]
    labels = {d.key(p): dict(vid=VID, link_method='amount-swapped') for p in ps}
    cs = rec.compare_bank(ps, labels, {VID: vs})
    assert all(c.who == rec.ACCOUNTANT and '看着像会计笔误，两家金额对调' in c.why for c in cs)
    assert [c.expected_amount for c in cs] == [-20202, -10101]


if __name__ == '__main__':
    log = StringIO()
    with tempfile.TemporaryDirectory(dir=ROOT), redirect_stdout(log):
        alipay()
        drafts()
        bank()
    assert not log.getvalue()
    print('OK')
