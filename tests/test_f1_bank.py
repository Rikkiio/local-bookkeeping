"""python -E -X utf8 tests/test_f1_bank.py。只用临时目录里的虚构流水。"""
import contextlib
from pathlib import Path
import shutil
import sys
import tempfile
import unittest
from unittest.mock import patch
import xlsxwriter

sys.dont_write_bytecode = True
ROOT = Path(__file__).resolve().parents[1]
TMP = ROOT / 'test_data'
TMP.mkdir(exist_ok=True)
work = tempfile.TemporaryDirectory(dir=TMP)
probe = Path(work.name) / 'repro'
probe.mkdir()
shutil.copyfile(ROOT / 'tests/repro/a1/bank_case.py', probe / 'bank_case.py')
sys.path.insert(0, str(probe))
import bank_case
from bank_case import tx, entries, table, pd, BOC, MT

bank_case.BASE = ROOT
SHOP, VENDOR = '示例星格百货有限公司', '示例云团日用有限公司'
DEC = '2026-12'


@contextlib.contextmanager
def example():
    init = xlsxwriter.Workbook.__init__
    def in_memory(self, filename=None, options=None):
        init(self, filename, dict(options or {}, in_memory=True))
    with patch.object(xlsxwriter.Workbook, '__init__', in_memory), bank_case.example() as c:
        try:
            yield c
        finally:
            # 每例重新导入按 __file__ 定位资料的模块及其调用方。
            for name in (ROOT / 'src').glob('*.py'):
                sys.modules.pop(name.stem, None)


def make(c, month=DEC):
    import yiqi_export
    with patch.object(sys, 'argv', ['yiqi_export.py', 'make', month]):
        yiqi_export.main()
    return pd.read_excel(c.out / f'亿企导入_{month}.xlsx', keep_default_na=False)


def run(scope):
    tests = [unittest.FunctionTestCase(f) for k, f in scope.items() if k.startswith('test_')]
    try:
        ok = unittest.TextTestRunner(verbosity=2).run(unittest.TestSuite(tests)).wasSuccessful()
    finally:
        work.cleanup()
    if not ok:
        sys.exit(1)
    print('OK')


def test_normal():
    with example() as c:
        c.partners(customers=[SHOP], suppliers=[VENDOR])
        c.bank('202612', [tx(261202, SHOP, 1234.56, '门店货款', wrap=True),
                          tx(261203, '', -2.5, '手续费', '收费'),
                          tx(261204, VENDOR, -200, '货款'),
                          tx(261205, '', -300, '代发', '代发划转')])
        c.run()
        assert c.book.columns.tolist() == '入账日期 支付摘要 收入金额 支出金额 余额 对方户名 备注'.split()
        assert c.book.values.tolist() == [
            [20261202, '收到货款', 1234.56, '', 501234.56, SHOP, ''],
            [20261203, '支付手续费', '', 2.5, 501232.06, '', ''],
            [20261204, '支付示例云团货款', '', 200, 501032.06, VENDOR, ''],
            [20261205, '支付11月工资', '', 300, 500732.06, '', '']]
        assert c.ask.empty and '!! ' not in c.log


def test_priority():
    with example() as c:
        bal = c.bank('202611', [tx(261101, SHOP, 100, '货款'), tx(261102, MT, -80, '订单', 'B2B支付')])
        c.template([['20261101', '收到货款', 100, None, 500100, SHOP, ''],
                    ['20261102', '支付甲店货款', None, 80, bal, MT, '']])
        c.orders([('2026-11-02 12:00:00', '示例甲店', '示例甲店有限公司', 80),
                  ('2026-11-30 12:00:00', '示例甲店', '示例甲店有限公司', 99),
                  ('2026-12-02 12:00:00', '示例乙店', VENDOR, 70)])
        c.bank('202612', [tx(261201, MT, -99, '订单', 'B2B支付'),
                          tx(261202, MT, -70, '订单', 'B2B支付'),
                          tx(261203, SHOP, 12345, '小树店保证金'), tx(261204, SHOP, 123, '小鱼店押金'),
                          tx(261205, SHOP, 50000, '借款'), tx(261209, MT, -50, '订单', 'B2B支付')], opening=bal)
        c.run()
        assert c.book['支付摘要'].tolist() == ['', '支付示例云团货款', '小树店保证金', '小鱼店保证金', '借款', '']
        assert c.ask['导入文件行号'].tolist() == [2, 4, 5, 7]
        assert '恰为示例金额' in c.ask.iloc[1]['原因']


def test_deposit_sample():
    with example() as c:
        bal = c.bank('202612', [tx(261201, SHOP, 12345, '示例丁店'), tx(261201, SHOP, 12345, '往来'),
                                tx(261202, VENDOR, 12345, '货款'), tx(261203, SHOP, 12345.01, '货款')])
        c.run()
        assert c.book['支付摘要'].tolist() == ['收到货款', '收到货款', '收到货款', '收到货款']
        assert c.ask['导入文件行号'].tolist() == [2, 3, 4]
        assert all('恰为示例金额，可能是门店保证金，请确认' in s for s in c.ask['原因'])
        before = c.book, c.ask
        c.bank('202701', [tx(270101, SHOP, 700, '货款')], opening=bal)
        c.run()
        assert before[0].equals(c.book) and before[1].equals(c.ask)


def test_special():
    with example() as c:
        c.bank('202612', [tx(261201, SHOP, 150, '', memo='NO123借款456'), tx(261202, '', -800, '12月工资', '代发划转'),
                          tx(261203, '', -900, '', '代发划转', memo='12月工资')])
        c.run()
        assert c.book['支付摘要'].tolist() == ['借款', '支付12月工资', '支付12月工资']
        assert c.ask.empty


if __name__ == '__main__':
    run(globals())
