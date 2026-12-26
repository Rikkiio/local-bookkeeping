"""模拟入库和收入。所有原件和输出只写入临时账套。"""
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
import os
import shutil
import sys
import tempfile
from types import SimpleNamespace
from unittest.mock import patch
import pandas as pd

sys.dont_write_bytecode = True
base = Path(__file__).resolve().parents[1]
month = '2026-12'
co = '模拟石岸货品有限公司'
header = '类型 供应商 公司名称 发票单号 金额 税额 价税合计 凭证号'.split()


def item(number, n=100):
    return ['本月入库', '模拟甲', co, number, n, n*13/100, n*113/100, '记-003']


def write(f, rows, cols=header, title=0, sheet='Sheet1'):
    pd.DataFrame(rows, columns=cols).to_excel(f, sheet_name=sheet, index=False, startrow=title)


def normal_and_columns():
    f = first/'供应商发票汇总.xlsx'
    write(f, [item('001', 1234)])
    with redirect_stdout(StringIO()) as log:
        d, vouchers = stockin.build(month)
        assert not stockin.problems(month)
        assert vouchers == [('记-003', [
            ('本月入库-示例仓', stockin.STOCK, 1234, 0),
            ('本月入库-示例仓', stockin.TAX, 160.42, 0),
            ('本月入库-示例仓', '1123 预付账款-09001-'+co, 0, 1394.42)])]
        cols = [' 凭证号', '发票号码', '金\n额', '类型', '供应商名称', '税额', '说明', '公司　名称', '价税合计']
        write(f, [['记-003　', ' 001', '１，２３４．００', '　本月入库 ', ' 模拟甲', '160.42',
                   'x', co+'　', '1,394.42']], cols, 9)
        moved, after = stockin.build(month)
        assert moved.values.tolist() == d.values.tolist() and after == vouchers and not stockin.problems(month)
    assert '!! ' not in log.getvalue()
    write(f, [item('002')[:-1] + [' - ']], title=2)
    why = stockin.problems(month)[0][-1]
    assert f.name in why and '第 4 行' in why and '凭证号' in why


def summaries():
    old, new = first/'供应商发票汇总.xlsx', second/'食品发票汇总.xlsx'
    write(old, [item('001'), item('002'), item('003')])
    write(new, [item('004', 200)])
    with redirect_stdout(StringIO()) as log:
        d, vouchers = stockin.build(month)
    assert d.inv.tolist() == ['001', '002', '003', '004']
    assert vouchers[0][1][-1][-1] == 565
    assert all(x in log.getvalue() for x in ('!! ', old.name, new.name, '3 行', '339.00', '1 行', '226.00', '合并'))
    # 后收的文件修改时间更早。新文件删一票、改一票、增一票。
    write(new, [item('001', 200), item('002'), item('004')])
    os.utime(new, (1000000000, 1000000000))
    with redirect_stdout(StringIO()) as log:
        d, vouchers = stockin.build(month)
    assert d.inv.tolist() == ['001', '002', '004'] and vouchers[0][1][-1][-1] == 452
    assert all(x in log.getvalue() for x in ('后收到', '改动 001', '删去 003', '新增 004'))
    write(new, [item('002'), item('005', 200)])
    with redirect_stdout(StringIO()) as log:
        d = stockin.load_summary(month)
    assert d.inv.tolist() == ['001', '002', '003']
    assert all(x in log.getvalue() for x in ('未采用', new.name, '339.00', '005'))
    # 同名、不同批次的补件也得合并。坏表不能挡住好表。
    write(second/old.name, [item('006')])
    write(new, [item('005') + [11]], header + ['　金 额'])
    write(second/'漏列发票汇总.xlsx', [item('007')[:-1]], header[:-1])
    with redirect_stdout(StringIO()) as log:
        d = stockin.load_summary(month)
    assert d.inv.tolist() == ['001', '002', '003', '006']
    assert all(x in log.getvalue() for x in ('合并', new.name, '重名列 金额', '漏列发票汇总.xlsx', '缺列 凭证号'))
    assert '用较新的一份' not in log.getvalue()


def income():
    sheet = '发票基础信息1'
    cols = ['数电发票号码', '税额', '门店名称', '价税合计', '开票日期', '购买方名称', '类型', '金额']
    one = ['0008', 130, '模拟门店', 1130, '2026-12-01', co, '百货', 1000]
    f = first/'销项全量发票.xlsx'
    with redirect_stdout(StringIO()) as log:
        write(f, [one], cols, sheet=sheet)
        normal = sales.vouchers_of(month)[0]
        assert not sales.problems(month)
        changed = [' 0008', '１３０', ' 模拟门店', '1,130', '2026-12-01 ', co+'　', ' 百货 ', '１，０００']
        skip = [[n, *one[1:6], '不入账'+suffix, 1000] for n, suffix in [('0009', ' '), ('0010', '　')]]
        write(f, [changed]+skip, [x.replace('购买方', ' 购买\n方') for x in cols], 5, sheet)
        after = sales.vouchers_of(month)[0]
        assert len(after) == 1 and normal[0][:3] == after[0][:3]
        assert normal[0][3].values.tolist() == after[0][3].values.tolist()
        assert not sales.problems(month)
    assert '!! ' not in log.getvalue()
    write(second/'错列销项.xlsx', [one], cols[:-1]+['税　额'], 1, sheet)
    write(second/'坏值销项.xlsx', [['0099'] + one[1:-1]+['看不清']], cols, 2, sheet)
    issues = str(sales.problems(month))
    assert all(x in issues for x in ('错列销项.xlsx', '缺列 金额', '重名列 税额', '坏值销项.xlsx', '第 4 行', '金额看不清'))
    assert len(sales.vouchers_of(month)[0]) == 1


def pdf_isolation():
    folder = raw/'发票'
    folder.mkdir()
    (folder/'模拟坏票.pdf').touch()
    (folder/'模拟好票.pdf').touch()
    def reader(path):
        if '坏票' in str(path):
            raise ValueError('模拟损坏')
        text = '发票号码 12345678901234567890\n￥１，０００．００ ￥１３０．００\n价税合计 整 ￥１，１３０．００'
        return SimpleNamespace(pages=[SimpleNamespace(extract_text=lambda: text)])
    with patch.object(invoices, 'PdfReader', side_effect=reader), redirect_stdout(StringIO()) as log:
        invoices.main()
    assert '!! ' in log.getvalue() and '模拟坏票.pdf' in log.getvalue()
    table = pd.read_csv(parsed/'invoices.csv')
    assert table[['file', 'amount', 'tax', 'total', 'ok']].values.tolist() == [['模拟好票.pdf', 1000, 130, 1130, True]]


if __name__ == '__main__':
    with tempfile.TemporaryDirectory(dir=base) as tmp, pd.option_context('io.excel.xlsx.writer', 'openpyxl'):
        src = Path(tmp)/'src'
        shutil.copytree(base/'src', src, ignore=shutil.ignore_patterns('__pycache__'))
        sys.path.insert(0, str(src))
        import common, stockin, sales, invoices
        raw, parsed = Path(common.RAW), Path(common.PARSED)
        first, second = raw/'先收', raw/'补件'
        for path in (first, second, parsed):
            path.mkdir(parents=True)
        pd.DataFrame({'月份': [month, month], '目录': [first.name, second.name]}).to_csv(raw/'批次月份.csv', index=False)
        pd.DataFrame([['supplier', '09001', co]], columns=['kind', 'code', 'name']).to_csv(parsed/'partners.csv', index=False)
        pd.DataFrame(columns='date month dr cr acct_code acct_name aux_name summary'.split()).to_csv(parsed/'vouchers.csv', index=False)
        normal_and_columns()
        summaries()
        income()
        pdf_isolation()
    print('OK')
