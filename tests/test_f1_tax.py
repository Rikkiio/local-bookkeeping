import sys
sys.dont_write_bytecode = True
from test_f1_bank import example, make, run, tx, pd, entries


def test_tax():
    with example() as c:
        import common
        office = '示例扣款处'
        c.vouchers(entries('2026-10-31', '记-001', '个税', ('22219102 个税', 0, 5000.03),
                           ('22219102 个税', 0, 7000)), '202610')
        c.vouchers(entries('2026-11-30', '记-001', '计提', ('22219101 增值税', 0, 150),
                           ('22219103 附加', 0, 10), ('22119102 社保', 30000, 0), ('12219101 个人', 6000, 0)), '202611')
        c.bank('202612', [tx(day, office, -a, p, '实时缴税') for day, a, p in [
            (261201, 160, ''), (261202, 160, '个人所得税'), (261203, 12000.03, ''),
            (261204, 12000.02, ''), (261205, 3456, '增值税'), (261206, 28, '社会保险费'),
            (261207, 89, ''), (261208, 113, ''), (261209, 2500, ''), (261219, 34000, ''),
            (261220, 6200, ''), (261221, 3900, ''), (261221, 3900, '')]])
        c.run()
        assert c.book['支付摘要'].tolist()[:8] == ['增值税及附加税', '10月份个税', '10月份个税', '增值税及附加税',
                                               '增值税及附加税', '12月份社保', '12月工伤保险费', '12月份社保']
        assert c.ask['导入文件行号'].tolist() == [5, 10, 12, 13, 14]
        assert c.ask['原因'].str.contains('和上月计提数对不上').all()
        # 费用凭证也会写入社保扣款，不能把它当作有报销单的付款。
        pd.DataFrame([[10, '12月份社保'], [11, '12月份社保']], columns=['bid', 'summary']).to_csv(
            c.parsed/'费用付款_2026-12.csv', index=False)
        for source, check, expected in [('手工', '通过', 5), ('示例.xlsx', '未通过', 5), ('示例.xlsx', '通过', 3)]:
            pd.DataFrame([['示例丙部', 7000, 3100, source, check]], columns='部门 单位部分 个人部分 来源 核对'.split()).to_csv(
                c.parsed/'社保汇总_2026-12.csv', index=False)
            book = make(c)
            ask = pd.read_excel(c.out/'亿企导入_待确认_2026-12.xlsx')
            assert len(ask) == expected and 14 in ask['导入文件行号'].tolist()
            if expected == 3:
                assert book['支付摘要'].tolist()[-3:] == ['12月份社保', '12月份社保', '']
        assert common.tax_kind(pd.Timestamp('2026-12-02'), -160) == 'iit'
        assert common.tax_kind_with_basis(pd.Timestamp('2026-12-09'), -2500) == ('iit', False)
        c.bank('202702', [tx(270208, office, -855, '123', '实时缴税')])
        c.run('2027-02')
        assert '上个月的凭证还没给，按日期猜的，请确认是什么税' in c.ask.iloc[0]['原因']


def test_missing_book():
    with example():
        import common
        assert common.tax_kind_with_basis(pd.Timestamp('2026-12-20'), -14194) == ('social', False)


if __name__ == '__main__':
    run(globals())
