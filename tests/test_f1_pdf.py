import sys
sys.dont_write_bytecode = True
import contextlib
import io
from unittest.mock import Mock, patch
from test_f1_bank import example, make, run, tx, SHOP, table


def test_overlap():
    with example() as c:
        one = tx(261201, SHOP, 35.01, '货款')
        two = tx(261202, SHOP, 12, '货款', ref='分录002')
        c.bank('202612', [one, two])
        c.bank('202612-2', [two, tx(261203, '', -2.1, '手续费', '收费', empty_end=True)], opening=500035.01)
        c.run()
        assert c.book['余额'].tolist() == [500035.01, 500047.01, 500044.91]
        assert any(x.startswith('!! ') and '重复' in x for x in c.log.splitlines())
        # 后补的文件反而更早。只同流水号并不算重复。
        c.bank('202612', [tx(261222, SHOP, 200, '货款', ref='同号')], opening=500010.02)
        c.bank('202612-2', [tx(261201, SHOP, 10.02, '货款', ref='同号')])
        (c.raw/'银行流水/示例公户-202701.pdf').write_bytes(b'broken')
        c.run()
        assert c.book['余额'].tolist() == [500010.02, 500210.02]
        assert '!! 示例公户-202701.pdf' in c.log and '重复' not in c.log


def test_pdf_checks():
    with example() as c:
        import parse
        c.bank('202612', [tx(261201, SHOP, 100, '货款')])
        def row(n, end):
            return table([n, '261203', '261203', '转账收入', '', '货款', '', '100', end, n, SHOP])
        def pdf(lines):
            page = Mock()
            page.extract_text.return_value = '\n'.join(['承前页余额 500000', row(1, 500100)] + lines)
            return patch.object(parse, 'PdfReader', return_value=Mock(pages=[page]))
        for lines, word in [([row(3, 500200)], '序号'), ([row(2, 500200.01)], '余额'),
                            ([row(2, 500200), '本页余额 500,199.99'], '本页余额'),
                            (['|2|261203|261203|转账收入|'], '解析'), ([row(2, '坏数字')], '解析')]:
            log = io.StringIO()
            with pdf(lines), contextlib.redirect_stdout(log):
                parse.main()
                assert any(x.startswith('!! ') and word in x and '2026-12-03' in x and '行' in x
                           for x in log.getvalue().splitlines()), log.getvalue()
                try:
                    make(c)
                except SystemExit as e:
                    assert e.code
                else:
                    assert False, lines
            assert not (c.out/'亿企导入_2026-12.xlsx').exists()
            assert '中行导入表未生成' in log.getvalue()
        c.bank('202611', [tx(261130, SHOP, 2, '货款')])
        c.run()
        assert len(c.book) == 1 and any(s.startswith('!! ') and '上月' in s for s in c.log.splitlines())
        c.bank('202612-2', [tx(261210, SHOP, 1, '货款')], opening=500100.01)
        c.run('2026-11')
        assert len(c.book) == 1 and '2026-12-10' in c.log
        with contextlib.redirect_stdout(io.StringIO()):
            try:
                make(c)
            except SystemExit as e:
                assert e.code
            else:
                assert False, '同月两份 PDF 之间差一分也应拦住'


if __name__ == '__main__':
    run(globals())
