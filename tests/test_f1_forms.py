import sys
sys.dont_write_bytecode = True
from test_f1_bank import example, make, run, tx, pd, SHOP, VENDOR


def test_reversal():
    with example() as c:
        c.partners(customers=[SHOP], suppliers=[VENDOR, '示例果子有限公司'])
        fee = '对公跨行转账汇款手续费'
        bal = c.bank('202611', [tx(261101, VENDOR, -123, '货款'), tx(261121, VENDOR, -350, '货款'),
                                tx(261130, '林星芒', -456, '物料报销')])
        c.run('2026-11')
        pd.DataFrame([[2, '报销员工各项费用']], columns=['bid', 'summary']).to_csv(c.parsed/'费用付款_2026-11.csv', index=False)
        make(c, '2026-11')
        c.bank('202612', [tx(261201, VENDOR, -200, '货款'), tx(261202, '示例果子有限公司', -200, '货款'),
                          tx(261202, VENDOR, 200, '冲正123/货款', '冲正'), tx(261203, SHOP, 500, '货款'),
                          tx(261204, SHOP, -500, '退回', '冲正'), tx(261205, '', -2, fee, '收费'),
                          tx(261205, '', 2, '别的手续费', '冲正'), tx(261205, '', 2, fee, '冲正'),
                          tx(261206, '林星芒', 456, '冲正', '冲正'), tx(261231, VENDOR, 123, '冲正', '冲正'),
                          tx(261231, VENDOR, 350, '冲正', '冲正')], opening=bal)
        c.run()
        assert c.book['支付摘要'].tolist() == ['支付示例云团货款', '支付示例果子货款', '支付示例云团货款',
                                          '收到货款', '收到货款', '支付手续费', '', '支付手续费',
                                          '报销员工各项费用', '', '支付示例云团货款']
        assert c.book.iloc[4, 2:4].tolist() == [-500, '']
        assert c.book.iloc[[2, 7, 8, 10]]['支出金额'].tolist() == [-200, -2, -456, -350]
        assert c.ask['导入文件行号'].tolist() == [8, 11] and c.ask['原因'].str.contains('冲正').all()
        # 原月没生成过导入表，按流水还原。两笔同名同额的先冲最近一笔。
        bal = c.bank('202701', [tx(270101, VENDOR, -11, '货款'), tx(270102, VENDOR, -11, '押金'),
                                tx(270103, VENDOR, 11, '冲正', '冲正')], opening=c.book['余额'].iloc[-1])
        c.bank('202702', [tx(270201, VENDOR, 11, '冲正', '冲正')], opening=bal)
        c.run('2027-02')
        assert c.book['支付摘要'].tolist() == ['支付示例云团货款'] and c.ask.empty


def test_forms():
    with example() as c:
        c.partners(suppliers=[VENDOR])
        bal = c.bank('202611', [tx(261101, VENDOR, -10, '配送')])
        c.template([['20261101', '支付旧仓配送费', None, 10, bal, VENDOR, '']])
        c.bank('202612', [tx(261201, VENDOR, -10, '费用'), tx(261202, VENDOR, -20, '费用'),
                          tx(261203, '林星芒', -30, '示例乙仓物料报销'), tx(261204, '林星芒', 30, '冲正', '冲正'),
                          tx(261205, SHOP, -50, '货款')], opening=bal)
        c.run()
        pd.DataFrame([[1, '支付示例乙仓配送费'], [2, '支付11月外包服务费'], [3, '报销员工各项费用'], [5, '支付体检费']],
                     columns=['bid', 'summary']).to_csv(c.parsed/'费用付款_2026-12.csv', index=False)
        assert make(c)['支付摘要'].tolist() == ['支付旧仓配送费', '支付11月外包服务费', '报销员工各项费用',
                                             '报销员工各项费用', '支付体检费']
        assert pd.read_excel(c.out/'亿企导入_待确认_2026-12.xlsx').empty


if __name__ == '__main__':
    run(globals())
