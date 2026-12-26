"""两月同时回表，补件改变行号，找不到、撞号和旧回表均不能照抄旧行号。"""
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
import sys
import tempfile

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT/'src'))
import common
import delivery as d
import spotcheck as sc

DEC, JAN = '2026-12', '2027-01'
A, B = '模拟海星门店', '模拟云朵门店'


def run(root):
    common.ROOT, common.PARSED, common.RAW = root, root/'data/parsed', root/'data/raw'
    folder = common.RAW/'收到的'/'补件'
    folder.mkdir(parents=True)
    (root/'out').mkdir()
    d.write(common.RAW/'批次月份.csv', [dict(目录='收到的/补件', 月份=JAN)], ['目录', '月份'])
    for m in (DEC, JAN):
        wb = Workbook()
        tab = wb.active
        tab.append(['抽查回复'])
        headers = ['应 该是', '导入文件第几行', '对方　户名', '收\n入', '支出', '对不对', '日期', '为什么抽到它', '序号']
        tab.append(headers + (['流水号'] if m == JAN else []))
        tab.append(['借款', 2, ' '+A+'　', '１，２３４．５６', '-', '不对', m+'-12', '随机抽查（中行）', 1, 'F01'])
        tab.append(['', 3, B, 400.03, '', '对', m+'-02', '随机抽查（中行）', 2])
        wb.save(folder/f'{m}抽查.xlsx')
    wb = Workbook()
    wb.active.append(['为什么抽到它', '对不对', '对　不对', '日期'])
    wb.save(folder/'缺列抽查.xlsx')

    def export(m, mode):
        wb = Workbook()
        ws = wb.active
        if m == JAN:
            ws.append(['入账记录'])
        ws.append(['对方　户名', '支出金额', '收入\n金额', '入账日期', '余额', '支付摘要'])
        ws.append([B, None, 400.03, m+'-02', 400.03, '收到货款'])
        if mode:
            ws.append([A, '-', '1,234.56', m+'-12', 1634.59, '收到货款'])
        if mode == 2:
            ws.append([A, '-', 1234.56, m+'-12', 2869.15, '收到货款'])
        wb.save(d.output('亿企导入', m))

    def collect():
        log = StringIO()
        with redirect_stdout(log):
            history, text = sc.collect(JAN)
        assert len(history) == 4 and [x['月份'] for x in history] == [DEC, DEC, JAN, JAN]
        assert '看了 4 行，错了 2 行' in text
        assert '缺列抽查.xlsx' in log.getvalue() and '重名列 对不对' in log.getvalue()
        return log.getvalue()

    bank = [dict(date=JAN+'-12', cp_name=A, ref=ref, amount=1234.56, balance=bal)
            for ref, bal in [('F01', 1634.59), ('F02', 2869.15)]]
    d.write(d.parsed('bank_boc.csv'), bank, list(bank[0]))
    export(DEC, 1)
    export(JAN, 2)
    first = collect()
    assert f'{DEC} 中行导入表第 3 行，改成“借款”' in first
    assert f'{JAN} 中行导入表第 4 行，改成“借款”' in first and first == collect()
    export(DEC, 2)
    export(JAN, 0)
    log = collect()
    assert '导入表第' not in log and log.count('无法唯一定位') == 2
    assert A in log and '1,234.56' in log and 'F01' in log


if __name__ == '__main__':
    with tempfile.TemporaryDirectory(dir=ROOT) as tmp:
        run(Path(tmp))
    print('OK')
