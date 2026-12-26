"""费用付款。只用临时账套里的虚构单据，视觉模型不联网。"""
import sys
from unittest.mock import patch

sys.dont_write_bytecode = True
import pandas as pd
import test_f3_expenses as fx
from test_f3_expenses import MONTH, JAN, FEB, bank, bill, form, forms, main, sheet
from test_r3_expenses import run, PERSON


def with_refs(*rows):
    bank(*rows)
    path = fx.parsed / 'bank_boc.csv'
    b = pd.read_csv(path, keep_default_na=False)
    b['ref'] = [f'1/2/{810000001+i}' for i in range(len(b))]
    b.to_csv(path, index=False)


def test_reversed_expense():
    forms(form(1, PERSON, 113, MONTH+'-06'))
    for other in ['周转借款', '办公纸巾报销']:
        with_refs((MONTH+'-07', PERSON, 113, '办公纸巾报销'), (MONTH+'-08', PERSON, 113, other),
                  (MONTH+'-09', PERSON, -113, '冲正原流水号810000001', '冲正'))
        with patch.object(ev, 'load_invoices', return_value=[bill(1)]):
            log = main(ev, MONTH)
        fees = sheet('凭证草稿')
        if other == '周转借款':
            assert fees.empty and sheet('还没付款的报销单')['金额'].tolist() == [113]
            assert sheet('没用上的发票')['价税合计'].tolist() == [113] and '还没找到付款' in log
            assert pd.read_csv(fx.parsed/f'发票使用_{MONTH}.csv').empty
        else:
            assert fees.iloc[0]['记账日期'] == MONTH+'-08' and '!! ' not in log
            assert sheet('单据对发票')['可抵扣税额'].tolist() == [13]
            assert pd.read_csv(fx.parsed/f'费用付款_{MONTH}.csv')['bid'].tolist() == [2]


def test_reversed_receipt():
    forms(form(1, PERSON, 433, pages=0))
    with_refs((FEB+'-05', PERSON, -433, '借款'), (FEB+'-06', PERSON, 433, '冲正原流水号810000001', '冲正'),
              (FEB+'-07', PERSON, 433, '冲正原流水号999999999', '　冲正 '))
    r = ev.build(FEB)
    assert not r['vouchers'] and not r['confirmed'] and [u['amount'] for u in r['unpaid']] == [433]


def test_later_reversal():
    forms(form(1, PERSON, 113, pages=0))
    with_refs((MONTH+'-31', PERSON, 113, '报销'), (JAN+'-02', PERSON, -113, '冲正原流水号810000001', '冲正'),
              (JAN+'-03', PERSON, 113, '报销'))
    assert ev.net_payments(MONTH).empty
    assert ev.build(JAN)['confirmed'] == {3:'报销员工各项费用'}


def test_purchase_and_normal():
    forms(form(1, PERSON, 113, MONTH+'-06'))
    before = None
    for text in ['办公纸巾报销', '采购办公纸巾报销', '报销采购纸巾货款']:
        bank(*[(MONTH+'-07', PERSON, 113, s) for s in
               ('采购', '货款', '采购货款', '借款报销', '工资报销', text)])
        with patch.object(ev, 'load_invoices', return_value=[bill(1)]):
            assert '!! ' not in main(ev, MONTH)
        actual = {k: t.values.tolist() for k, t in pd.read_excel(
            fx.out/f'费用凭证草稿_{MONTH}.xlsx', sheet_name=None, keep_default_na=False).items()}
        assert actual['单据对发票'][0][7:] == [13, '金额相等']
        assert actual['凭证草稿'][0][4] == 100 and actual['凭证草稿'][-1][5] == 113
        assert before is None or actual == before
        before = actual
        paid = pd.read_csv(fx.parsed/f'费用付款_{MONTH}.csv')
        assert list(paid) == ['bid', 'summary'] and paid.values.tolist() == [[6, '报销员工各项费用']]


if __name__ == '__main__':
    run(globals())
