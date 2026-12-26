"""中行冲正、双重身份、验证款、税费和美团。"""
import sys
sys.dont_write_bytecode = True
from test_f1_bank import example, make, run, tx, pd, SHOP, VENDOR, MT, DEC


def test_reverse():
    with example() as c:
        c.partners(suppliers=[VENDOR])
        c.bank('202612', [
            tx(261201, VENDOR, -235, '借款', ref='1/2/777000111'),
            tx(261202, VENDOR, -235, '货款', ref='1/2/777000222'),
            tx(261203, VENDOR, 235, '', '冲正', memo='冲正777000111/物料搬运设备'),
            tx(261204, VENDOR, -235, '借款', ref='R314159'),
            tx(261205, VENDOR, 235, '冲正777000222333', '冲正'),
            tx(261206, VENDOR, 235, '冲正777000111', '冲正'),
            tx(261207, VENDOR, 235, '借款冲正原流水R314159', '冲正'),
            tx(261208, VENDOR, -500, '周转借款'), tx(261209, VENDOR, -500, '货款'),
            tx(261210, VENDOR, 500, '借款冲正', '冲正'),
            tx(261211, VENDOR, 500, '冲正999999999', '冲正'),
            tx(261212, VENDOR, 500, '冲正', '冲正')])
        c.run()
        import yiqi_export, common
        assert yiqi_export._reversals(common.load_bank()) == {2:0, 4:1, 6:3, 9:7, 11:8}
        assert c.book.iloc[[2,4,6,9,11]]['支付摘要'].tolist() == ['借款','支付示例云团货款','借款','借款','支付示例云团货款']
        assert c.ask['导入文件行号'].tolist() == [7,12]
        assert c.book.iloc[2]['支出金额'] == -235


def test_dual_verification():
    with example() as c:
        c.partners(customers=[SHOP], suppliers=[SHOP])
        bal = c.bank('202611', [tx(261111, SHOP, -200, '货款'), tx(261112, SHOP, 120, '货款')])
        c.template([['20261111','支付旧货款',None,200,499800,SHOP,''],
                    ['20261112','收到货款',120,None,bal,SHOP,'']])
        c.bank('202612', [tx(261201, SHOP, -220, p) for p in ['退款','转错','多转','返还货款']] +
               [tx(261202, SHOP, 200, '退采购差价'), tx(261203, SHOP, 0.01, ''),
                tx(261203, VENDOR, -1, '采购'), tx(261203, VENDOR, 9, '账户绑定'),
                tx(261204, SHOP, -25, '打款认证'), tx(261204, SHOP, 3, '账户验证'),
                tx(261204, SHOP, 1.01, '货款')], opening=bal)
        c.run(names=True)
        assert c.book['支付摘要'].tolist() == ['货款退回']*4 + ['供应商货款退回'] + ['打款验证']*5 + ['收到货款']
        assert c.ask['导入文件行号'].tolist() == list(range(7,12))
        assert pd.read_excel(c.out/f'需新增往来_{DEC}.xlsx').empty
        assert '与历史不同' in c.log
        import common
        from classify import Classifier
        clf = Classifier(common.load_partners()).fit(common.load_bank().iloc[:0].assign(acct_code='',acct_name=''))
        pred = clf.predict(common.load_bank().iloc[2:])
        assert pred.pred_code.tolist() == ['1122']*4 + ['1123'] + ['']*5 + ['1122']
        pd.DataFrame([[2,'报销员工各项费用'],[8,'报销员工各项费用']], columns=['bid','summary']).to_csv(
            c.parsed/f'费用付款_{DEC}.csv',index=False)
        assert make(c).equals(c.book)


def test_tax():
    with example() as c:
        office = '模拟税费扣款处'
        c.bank('202612', [tx(261221, office, -amt, p, '实时缴税') for amt,p in [
            (1435.22,'2026年11月个人所得税'), (850,'所属期2026-09社保'), (4511.21,'11月增值税'),
            (4511.22,'增值税所属期202610'), (67.92,'补缴社保滞纳金'), (67.91,'个税滞纳金'),
            (352.41,'10月社保补缴'), (67.88,'工伤保险'), (130.12,'个人所得税')]])
        c.run()
        assert c.book['支付摘要'].tolist() == ['11月份个税','9月份社保','增值税及附加税','10月份增值税及附加税',
                                          '社保滞纳金','税款滞纳金','补缴10月份社保','12月工伤保险费','10月份个税']
        assert c.ask['导入文件行号'].tolist() == [6,7,8]
        import common, social
        assert common.tax_kind(pd.Timestamp('2026-12-21'), -67.92) == 'penalty'
        assert not social.match_bank(67.92,common.load_bank())
        assert any(s.startswith('!! ') and office in s and '67.92' in s and '滞纳金' in s for s in c.log.splitlines())


def test_shop():
    with example() as c:
        c.orders([('2026-12-01 09:00:00','样本茶杯店','',88),
                  ('2026-12-02 09:00:00','样本木筷店',VENDOR,91)])
        c.bank('202612', [tx(261201,MT,-88,'订单','B2B支付'), tx(261202,MT,-91,'订单','B2B支付')])
        c.run()
        assert c.book['支付摘要'].tolist() == ['', '支付示例云团货款']
        assert c.ask['导入文件行号'].tolist() == [2] and '供应商' in c.ask.iloc[0]['原因']
        assert '样本茶杯店' in c.log


def test_normal():
    with example() as c:
        c.partners(customers=[SHOP], suppliers=[VENDOR])
        c.bank('202612', [tx(261201, SHOP, 234.56, '门店货款',wrap=True), tx(261202,VENDOR,-200,'采购货款'),
                          tx(261203,'模拟扣款处',-66.21,'工伤保险','实时缴税')])
        c.run(names=True)
        assert c.book.values.tolist() == [[20261201,'收到货款',234.56,'',500234.56,SHOP,''],
                                          [20261202,'支付示例云团货款','',200,500034.56,VENDOR,''],
                                          [20261203,'12月工伤保险费','',66.21,499968.35,'模拟扣款处','']]
        assert c.ask.empty and '!! ' not in c.log, c.log
        b = pd.read_csv(c.parsed/'bank_boc.csv')
        assert b.columns[-1] == 'page_end' and b[['page','page_end']].values.tolist() == [[1,2],[2,2],[2,2]]
        assert c.labels.columns[-1] == 'page_end'


def test_verification_and_deposits():
    with example() as c:
        c.partners(customers=[SHOP,VENDOR])
        bal = c.bank('202611',[tx(261103,VENDOR,900,'货款')])
        c.bank('202612',[tx(261202,SHOP,0.01,'验证'),tx(261203,SHOP,1500,'货款'),
                         tx(261205,SHOP,12345,''),tx(261206,SHOP,12345,''),
                         tx(261207,VENDOR,12345,'')],opening=bal)
        c.run()
        assert c.book['支付摘要'].tolist() == ['打款验证','收到货款','收到货款','收到货款','收到货款']
        assert c.ask['导入文件行号'].tolist() == [2,4,5,6]
        assert c.ask['原因'].str.contains('恰为示例金额').tolist() == [False,True,True,True]


if __name__ == '__main__':
    run(globals())
