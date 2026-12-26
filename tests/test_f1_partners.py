import sys
sys.dont_write_bytecode = True
from test_f1_bank import example, run, tx, pd, entries, BOC, SHOP, VENDOR, MT


def test_link():
    with example() as c:
        c.partners(suppliers=[VENDOR])
        branch = SHOP + '云朵分店'
        bal = c.bank('202612', [tx(261201, VENDOR, -100, '办公耗材'), tx(261202, branch, -100, '退货款'),
                                tx(261203, VENDOR, -200, '往来'), tx(261203, SHOP, -200, '往来'),
                                tx(261204, MT, -310, '订单', 'B2B支付')])
        c.vouchers(entries('2026-12-01', '记-001', '云朵分店货款退回', ('1122 应收账款-09001-' + SHOP, 100, 0), (BOC, 0, 100))
                   + entries('2026-12-03', '记-002', '支付费用',
                             ('5602 费用', 200, 0), (BOC, 0, 200))
                   + entries('2026-12-04', '记-003', '支付货款', ('1123 预付账款-09002-' + SHOP, 310, 0), (BOC, 0, 310))
                   + entries('2026-12-01', '记-004', '办公耗材', ('5602 办公费', 100, 0), (BOC, 0, 100)), '202612')
        c.bank('202701', [tx(270101, VENDOR, -320, '采购货款')], opening=bal)
        c.run('2027-01')
        assert c.labels.vid.tolist()[:2] == ['2026-12/记-004', '2026-12/记-001']
        assert c.labels.link_method.tolist()[2:5] == ['amount-ambiguous', '', 'amount']
        assert c.book['支付摘要'].tolist() == ['支付示例云团货款'] and c.ask.empty
        from classify import Classifier
        from yiqi_export import SummaryModel
        import common
        lab = c.labels.iloc[[2]].copy()
        lab['date'] = pd.to_datetime(lab.date)
        lab['acct_code'] = '1123'
        lab['tpl_summary'] = '错误写法'
        vs = common.load_vouchers()
        vs['summary'] = '支付示例云团货款'
        clf = Classifier(common.load_partners()).fit(lab)
        model = SummaryModel().fit(lab, lab, vs)
        assert not clf.history and not clf.name_acct and not model.pay_name and not model.by_cp


def test_customer():
    with example() as c:
        both = '示例潜星商行'
        c.partners(customers=[SHOP, both], suppliers=[VENDOR])
        bal = c.bank('202611', [tx(261120, SHOP, 30, '货款')])
        c.vouchers(entries('2026-11-20', '记-001', '收到货款', ('1122 应收账款-09001-' + SHOP, 0, 30), (BOC, 30, 0)), '202611')
        c.bank('202612', [tx(261201, SHOP, -31, '采购'), tx(261202, SHOP, -32, '返还货款'),
                          tx(261203, SHOP, -33, '往来'), tx(261204, both, -45, '往来'),
                          tx(261205, VENDOR, 46, '货款退回'), tx(261206, SHOP, -50, '转错')], opening=bal)
        pd.DataFrame([['本月入库', '潜星', both, '示例号码', 44, 1, 45, '记-001']],
                     columns='类型 供应商 公司名称 发票号码 金额 税额 价税合计 凭证号'.split()).to_excel(
                         c.files/'12月供应商发票汇总.xlsx', index=False)
        c.run(names=True)
        assert c.book['支付摘要'].tolist() == ['支付示例星格货款', '货款退回', '', '支付示例潜星货款', '供应商货款退回', '货款退回']
        assert c.ask['导入文件行号'].tolist() == [4]
        import common
        from classify import Classifier
        history = c.labels.iloc[:1].copy()
        history['date'] = pd.to_datetime(history['date'])
        history['acct_code'] = history['acct_code'].astype(str)
        clf = Classifier(common.load_partners()).fit(history)
        pred = clf.predict(common.load_bank().iloc[1:])
        assert pred.pred_code.tolist()[:4] == ['1123', '1122', '', '1123']
        assert pred.pred_name.iloc[0] == f'预付账款-(新增)-{SHOP}'
        names = pd.read_excel(c.out/'需新增往来_2026-12.xlsx')
        assert set(names['单位名称']) == {SHOP, both} and names['类别'].eq('预付/费用单位').all()


if __name__ == '__main__':
    run(globals())
