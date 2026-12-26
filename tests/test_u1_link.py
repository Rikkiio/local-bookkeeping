"""只在临时目录里构造流水和凭证。"""
import io
from contextlib import redirect_stdout
import tempfile
from test_r1_link import ROOT, frames, link, pd
from classify import Classifier
from yiqi_export import SummaryModel

DAY = '2026-12-08'
A, B, C = '模拟星岚商店', '模拟青穗商店', '模拟木星公司'


def matched(payments, jobs, reverse=False):
    b, v = frames([(DAY, *r) for r in payments], [(DAY, *j) for j in jobs])
    b['ref'] = [f'3/7/81010000{i+1}' for i in range(len(b))]
    if reverse:
        v = v.iloc[::-1].reset_index(drop=True)
    return link(b, v)


def references():
    payments = [(A, '采购一批', -105.38), (A, '采购二批', -202.30), (A, '采购三批', -307.68)]
    jobs = [('第三批 流水810100003', [('1123', A, -30768)]),
            ('一二批 流水810100001和810100002', [('1123', A, -30768)])]
    for reverse in (False, True):
        res = matched(payments, jobs, reverse)
        assert res.vid.tolist() == ['1', '1', '0'] and res.link_method.eq('ref').all()
    b, v = frames([(DAY, *r) for r in payments],
                  [(DAY, '货款', [('1123', A, -30768)]), (DAY, '货款', [('1123', A, -30768)])])
    v.loc[2, 'cr'] = 105.38
    v.loc[4] = v.loc[2]
    v.loc[4, 'cr'] = 202.30
    assert link(b, v).vid.tolist() == ['1', '1', '0']
    # 只有第二张的分录写了号，第一张不能先抢走。
    b['ref'] = ['1/2/001234561', '1/2/001234562', '1/2/001234563']
    v.loc[3, 'summary'] = '采购 流水号：001234561、001234562'
    assert link(b, v).vid.tolist() == ['1', '1', '0']
    for usage in ('借款', '代付'):
        payments = [(A, usage+'101店', 568.99), (B, usage+'102店', 568.99)]
        for prefix in ('流水81010000', '代付10'):
            jobs = [(prefix+str(n)+('店' if prefix == '代付10' else ''), [('2241', None, 56899)]) for n in (2, 1)]
            assert matched(payments, jobs).vid.tolist() == ['1', '0']


def months():
    first, second = '2026-12-28', '2027-01-02'
    b, v = frames([(first, A, '采购货款', -1866.75), (second, A, '采购货款', -1866.75)],
                  [('2026-12-31', '货款', [('1123', A, -186675)]), (second, '货款', [('1123', A, -186675)])])
    for vs in (v, v.iloc[::-1]):
        assert link(b, vs).vid.tolist() == ['0', '1']
    assert link(b, v.iloc[:2]).vid.tolist() == ['0', '']
    b['ref'] = ['D1022', 'J2001']
    v.loc[1, 'summary'] = '本笔流水号J2001'
    v.loc[2, 'summary'] = '流水D1022'
    assert link(b, v).vid.tolist() == ['1', '0']


def exceptions():
    log = io.StringIO()
    with redirect_stdout(log):
        missing = matched([(A, '采购', -90)], [('流水号810100009', [('1123', A, -9000)])])
        assert missing.vid.tolist() == [''] and '810100009' in log.getvalue()
        combo = matched([(A, '采购', -12), (A, '采购', -15), (A, '采购', -27)],
                        [('采购', [('1123', A, -2700)])])
        assert combo.link_method.tolist() == ['amount-ambiguous', 'amount-ambiguous', '']
        assert '单笔和合计' in log.getvalue()
        res = matched([(A, '货款', -101.01), (B, '货款', -202.02), (C, '货款', -123)],
                      [('采购', [('1123', A, -20202), ('1123', B, -10101), ('1123', C, -12300)])])
        assert res.link_method.tolist() == ['amount-swapped', 'amount-swapped', 'name+amount']
        assert res.vid.tolist() == ['0']*3 and '两家金额对调' in log.getvalue()
        lab = res.iloc[:2].assign(tpl_summary='错写', cp_name=res.cp_norm)
        model = Classifier(pd.DataFrame()).fit(lab)
        sm = SummaryModel().fit(lab, lab, pd.DataFrame([dict(vid='0', summary='支付星岚货款')]))
        assert not model.history and not sm.by_cp and not sm.pay_name
        b, v = frames([(DAY, A, '货款', -101.01), (DAY, B, '货款', -202.02)],
                      [(DAY, '采购', [('1123', A, -20202), ('1123', B, -10101)])])
        v.loc[0, 'cr'] = 101.01
        v.loc[3] = v.loc[0]
        v.loc[3, 'cr'] = 202.02
        assert link(b, v).link_method.eq('amount-swapped').all()
        unclear = matched([(A, '代付款', -12), (B, '代付款', -12)],
                          [('代付', [('2241', None, -1200)])]*2)
        assert 'amount-ambiguous' in unclear.link_method.tolist()
        assert A in log.getvalue() and B in log.getvalue()


if __name__ == '__main__':
    with tempfile.TemporaryDirectory(dir=ROOT):
        normal = io.StringIO()
        with redirect_stdout(normal):
            references()
            months()
            assert matched([(A, '货款', 25)], [('收款', [('1122', A, 2500)])]).link_method.tolist() == ['name+amount']
        assert not normal.getvalue(), normal.getvalue()
        exceptions()
    print('OK')
