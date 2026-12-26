"""支付宝 XML 按表头取列、同秒倒序、行级核对和脚本退出码。"""
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
import shutil
import sys
import tempfile
from unittest.mock import patch
from xml.sax.saxutils import escape
import pandas as pd

sys.dont_write_bytecode = True
base = Path(__file__).resolve().parents[1]
month = '2026-12'
cols = '序号 入账时间 支付宝交易号 支付宝流水号 商户订单号 账务类型 收入（+元） 支出（-元） 账户余额（元） 对方账户 对方名称 商品名称 备注'.split()


def write(rows, file=None):
    ns = 'urn:schemas-microsoft-com:office:spreadsheet'
    buf = [f'<Workbook xmlns="{ns}" xmlns:ss="{ns}"><Worksheet ss:Name="模拟流水"><Table>']
    for row in rows:
        buf.append('<Row>')
        for x in row:
            buf.append('<Cell/>' if x is None else f'<Cell><Data ss:Type="String">{escape(str(x))}</Data></Cell>')
        buf.append('</Row>')
    (file or statement).write_text(''.join(buf)+'</Table></Worksheet></Workbook>', encoding='utf8')


def line(i, sec, amt, bal):
    return [i, f'2026-12-15 09:05:{sec:02d}', f'T{i}', f'Z{i}', '', '充值（大额充值）' if amt > 0 else '在线支付',
            amt if amt > 0 else '-', -amt if amt < 0 else '', bal, None, ' 模拟纸船公司　', '物料', '  备注　']


def check_order():
    rows = [line(1, 0, 1000, 1000), line(2, 1, 20, 1020), line(3, 1, 30, 1050),
            line(4, 1, 40, 1090), line(5, 2, 50, 1140)]
    expected = [['20261215', '银行互转', x, None, b, '模拟纸船公司', None] for x, b in
                [(1000, 1000), (20, 1020), (30, 1050), (40, 1090), (50, 1140)]]
    for order in (rows, rows[::-1], [rows[i] for i in (0, 3, 1, 2, 4)]):
        write([['期初余额：0.00'], cols, *order, ['期末余额（元）', '１，１４０．００', '合计笔数', '5']])
        with redirect_stdout(StringIO()) as log:
            table, review = alipay_import.build(month)
        assert table.values.tolist() == expected and review.empty and '!! ' not in log.getvalue(), (table.values.tolist(), review, log.getvalue())
    write([cols, rows[2], rows[1]])
    assert ali.load_alipay()['trade_no'].tolist() == ['T2', 'T3']
    # 文件名顺序和入账顺序相反，两份文件刚好在同秒交接。
    second = statement.with_name(statement.stem+'-2.xls')
    write([cols, rows[1]])
    write([cols, rows[2]], second)
    assert ali.load_alipay()['trade_no'].tolist() == ['T2', 'T3']
    second.unlink()
    # 只有同一秒，先取第一笔会提前走到终点，需先走完中间的退款。
    chain = [line(1, 5, -10, 90), line(2, 5, 10, 100), line(3, 5, -30, 70)]
    write([['期初余额 100'], cols, chain[1], chain[0], chain[2], ['期末余额 70，合计 3 笔']])
    assert ali.load_alipay()['trade_no'].tolist() == ['T1', 'T2', 'T3']


def columns():
    r = line(1, 1, 1020, 1020)
    r[0], r[6], r[8] = '　1.0 ', '１，０２０．００', '1,020.00'
    h = ['　序 号', '入账\n时间']+cols[2:]
    def move(row):
        return row[6:]+['']*13+row[:6]
    write([['标题']]*9+[move(h), move(r)])
    bad = statement.with_name(statement.stem+'-2.xls')
    write([cols+['对 方名称'], r+['重复']], bad)
    with redirect_stdout(StringIO()) as log:
        a = ali.load_alipay()
    assert a[['cp_name', 'amount', 'balance', 'memo']].values.tolist() == [['模拟纸船公司', 1020, 1020, '备注']]
    assert log.getvalue().count('!! ')==1 and bad.name in log.getvalue() and '重名列 对方名称' in log.getvalue()
    write([cols[:-1], r[:-1]], bad)
    with redirect_stdout(StringIO()) as log:
        assert len(ali.load_alipay()) == 1
    assert bad.name in log.getvalue() and '缺列 备注' in log.getvalue()


def alerts():
    r, s = line(1, 0, 10, 110), line(2, 2, 20, 130)
    r[0], s[6] = '未填', '错数'
    write([['期初余额：９９．９９'], cols, r, s, line(3, 3, 10, 110), ['合计笔数：3，期末余额：110.01']])
    with redirect_stdout(StringIO()) as log:
        a = ali.load_alipay()
    text = log.getvalue()
    assert len(a) == 1 and all(x in text for x in (statement.name, '第 3 行', '第 4 行', '序号', '收入', '99.99', '110.01', '合计笔数')), text
    assert all(x.startswith('!! ') for x in text.splitlines())
    write([['期初余额', '期末余额', '合计笔数'], [99, 109, 2], cols, line(3, 3, 10, 110)])
    with redirect_stdout(StringIO()) as log:
        ali.load_alipay()
    assert log.getvalue().count('!! ') == 3
    for rows in ([cols, line(1, 0, 10, 110), line(2, 1, 20, 130.01)], [cols, r]):
        write(rows)
        with redirect_stdout(StringIO()) as log, patch.object(sys, 'argv', ['alipay_import.py', month]):
            try:
                alipay_import.main()
            except SystemExit as exc:
                assert exc.code != 0
            else:
                raise AssertionError('导入失败却返回成功')
        assert '!! ' in log.getvalue() and '导入表没出' in log.getvalue() and statement.name in log.getvalue()


if __name__ == '__main__':
    with tempfile.TemporaryDirectory(dir=base) as tmp:
        src = Path(tmp)/'src'
        shutil.copytree(base/'src', src, ignore=shutil.ignore_patterns('__pycache__'))
        sys.path.insert(0, str(src))
        import ali, alipay_import, common
        parsed = Path(common.PARSED)
        parsed.mkdir(parents=True)
        pd.DataFrame(columns='kind code name'.split()).to_csv(parsed/'partners.csv', index=False)
        pd.DataFrame(columns='date month dr cr acct_code acct_name aux_name'.split()).to_csv(parsed/'vouchers.csv', index=False)
        statement = Path(ali.B2)/'银行流水'/'示例支付宝-202612.xls'
        statement.parent.mkdir(parents=True)
        check_order()
        alerts()
        columns()
    print('OK')
