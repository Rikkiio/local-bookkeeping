"""入库、发票和收入，数据、输出和 Excel 临时文件都在临时工程中。"""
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
(base / 'test_data').mkdir(exist_ok=True)
tmp = tempfile.TemporaryDirectory(dir=base / 'test_data')
root = Path(tmp.name)
shutil.copytree(base / 'src', root / 'src', ignore=shutil.ignore_patterns('__pycache__'))
sys.path.insert(0, str(root / 'src'))
import common, invoices, sales, stockin

month = '2026-12'
batch, extra = [Path(common.RAW) / n for n in ('模拟原包', '模拟补件')]
parsed, out = Path(common.PARSED), root/'out'
A, B, C = '模拟冰甲冰品公司', '模拟二号供应公司', '模拟三号采购公司'
inv = [str(26000000000000000000+i) for i in range(12)]


def setup():
    for path in [batch, extra, parsed, out]:
        path.mkdir(parents=True)
    pd.DataFrame({'月份': [month]*2, '目录': [batch.name, extra.name]}).to_csv(Path(common.RAW)/'批次月份.csv', index=False)
    pd.DataFrame([['supplier', '09001', A], ['supplier', '09002', B], ['customer', '09003', C]],
                 columns=['kind', 'code', 'name']).to_csv(parsed/'partners.csv', index=False)
    pd.DataFrame(columns='date month dr cr acct_code acct_name aux_name summary'.split()).to_csv(parsed/'vouchers.csv', index=False)


def run(module, title):
    log = StringIO()
    with redirect_stdout(log), patch.object(sys, 'argv', ['test', month]):
        module.main()
    path = out / f'{title}凭证草稿_{month}.xlsx'
    with pd.ExcelFile(path) as book:
        rows = book.parse('凭证草稿', keep_default_na=False)
        notes = book.parse('请核对', dtype={'发票号': str}, keep_default_na=False)
    issues = module.problems(month)
    assert list(notes.itertuples(index=False, name=None)) == [
        tuple('' if x is None else x for x in row) for row in issues]
    assert ('!! ' in log.getvalue()) == bool(issues)
    return rows, issues


def summary(rows):
    pd.DataFrame(rows, columns='类型 供应商 公司名称 发票单号 金额 税额 价税合计 凭证号'.split()).to_excel(
        batch/'12月供应商发票汇总.xlsx', index=False)


def stock():
    first = ['本月入库', '模拟冰品', A, inv[0], 100, 13, 113, '记-001']
    second = ['冲暂估', '模拟冰品', A, inv[0], 100, 13, 113, '记-002']
    summary([first, second, first[:4]+[10, 1.3, 11.3, '记-003']])
    rows, issues = run(stockin, '入库')
    assert not issues
    assert rows.values.tolist()[:3] == [
        ['2026-12-31', '记-001', '本月入库-示例仓', stockin.STOCK, 100, ''],
        ['', '', '本月入库-示例仓', stockin.TAX, 13, ''],
        ['', '', '本月入库-示例仓', '1123 预付账款-09001-'+A, '', 113]]
    assert rows['贷方金额'].tolist()[2::3] == [113, 113, 11.3]
    summary([first, first[:-1]+['记-002'],
             ['本月入库', '模拟二', B, inv[1], 200, 26, 226, None],
             ['  ', '模拟二', B, inv[2], 10, 1.3, 11.3, '记-003'],
             ['本月入库', '模拟二', None, inv[3], 20, 2.6, 22.6, '记-001'],
             ['本月入库', '模拟二', B, inv[4], 30, 3.9, 33.89, '记-004'],
             ['合计', '', '', '', None, None, 519.80, '']])
    rows, issues = run(stockin, '入库')
    assert [x for x in rows['凭证号'] if x] == ['记-001', '记-002']
    assert rows['贷方金额'].tolist()[2::3] == [113, 113]
    assert any(i == inv[0] and '重复' in why and '记-002' in why for i, _, _, why in issues)
    for i, what in enumerate(('没填凭证号', '没填类型', '没填公司名', '差 0.01 元'), 1):
        assert any(no == inv[i] and '没进凭证' in why and what in why for no, _, _, why in issues)
    assert any('519.80' in why and '519.79' in why and '293.79' in why for *_, why in issues)
    posted = stockin.vouchers_of(month)[1]
    assert [list(e.inv) for _, _, e, _ in posted] == [[inv[0]], [inv[0]]]
    summary([[None, *first[1:]]])
    assert '没填类型' in stockin.problems(month)[0][-1] and not stockin.vouchers_of(month)[1]
    summary([first])


def transit():
    history = pd.DataFrame([['2026-11', '14029101', '在途物资-'+name, n]
                            for name, n in [(A, 100), (A, -100), (B, -2), (C, 10.1), (C, -0.1)]],
                           columns=['month', 'acct_code', 'acct_name', 'dr'])
    summary([['冲在途', '模拟三', C, inv[4], -6, -0.78, -6.78, '记-006']])
    with patch.object(stockin, 'load_vouchers', return_value=history), patch.object(stockin, 'icecream', return_value=([], [])):
        assert stockin.last_transit(month).to_dict() == {('14029101', '在途物资-'+C): 4}
        assert stockin.vouchers_of(month)[1][-1][1][-1][3] == 4
        history.loc[3, 'dr'] = 6.1
        assert stockin.last_transit(month).empty
        assert len(stockin.vouchers_of(month)[1]) == 1


def invoice(no, detail, total):
    text = (f'电子发票（专用发票）\n发票号码：{no}\n2026年12月15日\n{C}\nDEMO00000000000001\n'
            f'{A}\nDEMO00000000000002\n{detail}\n价税合计 整 {total}\n')
    with patch.object(invoices, 'PdfReader', return_value=SimpleNamespace(pages=[SimpleNamespace(extract_text=lambda: text)])):
        return invoices.parse_invoice(no+'.pdf')


def ice():
    for minus in ('-', '¥-', '￥－', '−', '-¥'):
        p = invoice(inv[6], f'{minus}20.00 {minus}2.60', f'{minus}22.60')
        assert p['ok'] and (p['amount'], p['tax'], p['total']) == (-20, -2.6, -22.6)
    blue = invoice(inv[0], '¥100.00 ¥13.00', '¥113.00')
    bad = invoice(inv[7], '金额不清', '¥22.60')
    assert blue['ok'] and not bad['ok']
    assert not invoice(inv[7], '¥20.00 ¥2.60', '¥22.59')['ok']
    assert invoice(inv[8], '***', '¥60.00')['tax'] == 0
    docs = {p['file']: p for p in [blue, p, bad]}
    for name in docs:
        (batch/name).touch()
    with patch.object(invoices, 'parse_invoice', side_effect=lambda f: docs[Path(f).name]):
        rows, issues = run(stockin, '入库')
    assert [x for x in rows['贷方金额'] if x] == [113, -22.6]
    assert len(issues) == 1 and issues[0][:3] == (inv[7], A, 22.6) and '金额' in issues[0][3]


def stock_files():
    file = batch/'12月供应商发票汇总.xlsx'
    saved = file.read_bytes()
    file.write_bytes(b'bad')
    assert '读不出来' in stockin.problems(month)[0][-1]
    file.write_bytes(saved)
    pd.DataFrame([['本月入库', '模拟二', B, inv[2], 10, 1.3, 11.3, '记-008']],
                 columns='类型 供应商 公司名称 发票单号 金额 税额 价税合计 凭证号'.split()).to_excel(extra/file.name, index=False)
    assert '同名' in stockin.problems(month)[0][-1]


def export(path, rows):
    pd.DataFrame(rows, columns='类型 门店名称 数电发票号码 购买方名称 开票日期 金额 税额 价税合计'.split()).to_excel(
        path, sheet_name='发票基础信息1', index=False)


def income():
    one = ['货物', '模拟一店', inv[0], C, '2026-12-30', 100, 13, 113]
    two = ['货物', '模拟一店', inv[1], C, '2026-12-31', -20, -2.6, -22.6]
    f = batch/'全量发票202612.xlsx'
    export(f, [one, two, ['不入账', one[1], inv[3], *one[3:]]])
    rows, issues = run(sales, '收入')
    assert not issues and rows.values.tolist() == [
        ['2026-12-31', '收入-1（货物）', '销售收入', '1122 应收账款-09003-'+C, 90.4, ''],
        ['', '', '销售收入', sales.REV, '', 80], ['', '', '销售收入', sales.OUT_TAX, '', 10.4]]
    os.utime(f, (1000000000, 1000000000))
    export(extra/f.name, [one[:5]+[200, 26, 226], two, two])
    export(batch/'临时清单.xlsx', [
        ['货物', '模拟一店', inv[2], C, '2026年12月31日', 10, 1.3, 11.3],
        ['货物', '模拟一店', inv[4], C, '2027-01-01', 300, 39, 339],
        [None, '模拟一店', inv[5], C, '2026-12-07', 10, 1, 11],
        ['服务费', '模拟二店', inv[6], B, '2026-12-08', 1000, 130, 1129.99],
        ['混填', '模拟一店', inv[7], C, '2026-12-08', 50, 6.5, 113],
        ['混填', '模拟二店', inv[8], B, '2026-12-08', 100, 13, 56.5]])
    (extra/'销项坏表.xlsx').write_bytes(b'bad')
    rows, issues = run(sales, '收入')
    assert [x for x in rows['借方金额'] if x] == [214.7, 113, 56.5]
    assert not any('服务费' in x for x in rows['凭证号'])
    assert len(issues) == 8, issues
    for no, reason in [(inv[0], '模拟补件'), (inv[4], '2027-01-01'), (inv[5], '没填类型'), (inv[6], '对不上'),
                       ('服务费', '差 0.01 元'), (inv[7], '对不上'), (inv[8], '对不上'), ('销项坏表.xlsx', '没读到')]:
        assert any(i == no and reason in why for i, _, _, why in issues)
    vouchers, new = sales.vouchers_of(month)
    assert [v[0] for v in vouchers] == ['货物', '混填'] and new == {B}
    assert len(vouchers[0][-1]) == 3


if __name__ == '__main__':
    with tmp, pd.option_context('io.excel.xlsx.writer', 'openpyxl'):
        setup()
        transit()
        stock()
        stock_files()
        (extra/'12月供应商发票汇总.xlsx').unlink()
        ice()
        income()
    print('OK')
