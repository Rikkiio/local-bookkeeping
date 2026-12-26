"""逐笔换账单、旧序时簿和连续撤回。全部使用临时收件目录。"""
import contextlib
import io
import shutil
import sys
import tempfile
from pathlib import Path
from zipfile import ZipFile

import openpyxl
import pymupdf

sys.dont_write_bytecode = True
ROOT = Path(__file__).resolve().parents[1]
MONTH = '2026-12'


def bank(path, rows):
    with pymupdf.open() as doc:
        p = doc.new_page()
        p.insert_text((18, 18), '承前页余额 ' + str(rows[0][2]-rows[0][1]), fontname='china-s')
        for i, (ref, amount, balance) in enumerate(rows, 1):
            p.insert_text((18, 18+i*18), f'|{i}|261209|261209|A|B|C|0|{amount}|{balance}|{ref}|D|')
        path.write_bytes(doc.tobytes())


def alipay(path, rows):
    head = '序号 入账时间 支付宝交易号 支付宝流水号 账务类型 收入（+元） 支出（-元） 账户余额（元） 对方名称 商品名称 备注'.split()
    head[1] = ' 入账　时\n间'
    data = [['模拟支付宝'], head]
    for i, (ref, amount, balance) in enumerate(reversed(rows), 1):
        data.append([f'{i}.0', MONTH+'-09 09:30:00', 'T'+ref, '　'+ref, '退款', amount,
                     '-', balance, '虚构小店', '笔', ''])
    body = ''.join('<Row>' + ''.join(f'<Cell><Data>{x}</Data></Cell>' for x in r) + '</Row>' for r in data)
    path.write_text('<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet">'
                    f'<Worksheet><Table>{body}</Table></Worksheet></Workbook>', encoding='utf8')


def flows(it, root):
    first, last = ('A1', 17, 1017), ('B2', 28, 1045)
    for kind, write, ext in [('中行流水', bank, '.pdf'), ('支付宝流水', alipay, '.xls')]:
        path = root / ('样本'+ext)

        def put(rows):
            write(path, rows)
            return Path(it.RAW, it.place(kind, MONTH, path, MONTH))

        log = io.StringIO()
        with contextlib.redirect_stdout(log):
            main = put([first])
            part = put([last])
            assert part != main and len(it.statements(main)) == 2
            assert put([first, last]) == main and not part.exists()
            old = main.read_bytes()
            write(path, [first])
            if kind == '支付宝流水':
                # 另一份导出，排除整份原件字节完全一致触发的旧包检查。
                path.write_bytes(path.read_bytes()+b'\n')
            short = Path(it.RAW, it.place(kind, MONTH, path, MONTH))
            assert short != main and main.read_bytes() == old
            assert len(it.statement_rows(kind, main)) == 2
        assert '!! ' not in log.getvalue(), log.getvalue()
        with contextlib.redirect_stdout(log):
            gap = put([('C3', 8, 1098)])
            assert gap != main and '余额接不上' in log.getvalue()
        for change in [('A9',17,1017), ('A1',16,1017), ('A1',17,1001)]:
            write(path, [change])
            assert it.statement_target(kind, MONTH, path, main)[0] != short
        if kind == '支付宝流水':
            write(path, [first])
            path.write_text(path.read_text(encoding='utf8').replace('09:30:00', '09:30:01'), encoding='utf8')
            assert it.statement_target(kind, MONTH, path, main)[0] != short
        assert main.read_bytes() == old


def books(it, root):
    def file(name, no, period, date, amount='１,２３４.５６', duplicate=False):
        path = root / (name+'序时簿.xlsx')
        wb = openpyxl.Workbook()
        s = wb.active
        s.append(['凭证序时簿'])
        s.append(['会计期间', period])
        s.append(['模拟样本'])
        s.append(['科目', '贷方金额', '摘要', '凭证　号', '借方金额', '记账\n日期'] + (['凭证号'] if duplicate else []))
        s.append(['10029101 银行', '-', '　销售回款 ', no, amount, date])
        s.append(['1122 应收账款', amount, '销售回款', '', '-', ''])
        wb.properties.creator = name
        wb.save(path)
        return path

    def put(path):
        kind, when = it.what(path)
        assert kind == '凭证序时簿'
        return it.place(kind, when, path, MONTH)

    log = io.StringIO()
    with contextlib.redirect_stdout(log):
        dec = MONTH + '-01'
        current = Path(it.RAW, put(file('甲', '记-011', '2026年12月', dec)))
        put(file('乙', '记-022', MONTH, dec))
        put(file('丙', '记-033', '2026/12', dec))
        keep = current.read_bytes()
        put(file('丙另存', '记-33', MONTH, dec, 1234.56))
        for m in ['2026年11月', '2026/11', '2026-11']:
            assert '11月' in put(file('补账', '记-001', m, '2026-11-30'))
        assert current.read_bytes() == keep
    assert '!! ' not in log.getvalue(), log.getvalue()
    with contextlib.redirect_stdout(log):
        assert put(file('甲另存', '记-11', MONTH, dec, 1234.56)) == ''
        assert '旧版' in log.getvalue()
        bad = root / '问题'
        bad.mkdir()
        file('错月', '记-044', MONTH, '2026-11-09').rename(bad/'错月序时簿.xlsx')
        file('重名', '记-055', MONTH, dec, duplicate=True).rename(bad/'重名序时簿.xlsx')
        it.distribute_files(bad, MONTH)
    assert all(word in log.getvalue() for word in ['第5行', '记账日期', '第4行', '凭证号', '重名', '错月序时簿.xlsx'])
    assert current.read_bytes() == keep


def withdraw(it, common, root):
    path = root / '月报.zip'
    series = []
    for value in [b'one', b'two', None]:
        with ZipFile(path, 'w') as z:
            z.writestr('原件.jpg', b'fixed')
            if value:
                z.writestr('门店/12月销项.xlsx', value)
        series.append(Path(it.unpack(path, MONTH)))
    assert not common.month_files(MONTH, '销项', ('.xlsx',))
    assert all(str(d/'门店/12月销项.xlsx') in common.WITHHELD[MONTH] for d in series[:2])
    sent = root / '12月销项.xlsx'
    sent.write_bytes(b'new')
    it.unpack(sent, MONTH)
    assert [Path(p).read_bytes() for p in common.month_files(MONTH, '销项', ('.xlsx',))] == [b'new']


if __name__ == '__main__':
    with tempfile.TemporaryDirectory(dir=ROOT) as tmp:
        root = Path(tmp)
        (root/'src').mkdir()
        shutil.copyfile(ROOT/'src/common.py', root/'src/common.py')
        sys.path[:0] = [str(root/'src'), str(ROOT/'src')]
        import common, intake
        flows(intake, root)
        books(intake, root)
        withdraw(intake, common, root)
    print('OK')
