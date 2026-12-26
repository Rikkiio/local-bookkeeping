"""u1 的中行导入和名单。沿用生成虚构 PDF、XML 和临时账套的工具。"""
import sys
sys.dont_write_bytecode = True
from test_f1_bank import BOC, DEC, SHOP, VENDOR, entries, example, make, pd, run, tx


def test_purpose():
    with example() as c:
        c.partners([SHOP], [SHOP, VENDOR])
        bal = c.bank('202611', [tx(261101, SHOP, 50, '退采购货款'), tx(261102, VENDOR, -100, '采购货款')])
        c.vouchers(entries('2026-11-01', '记-001', '供应商货款退回', (BOC, 50, 0),
                           ('1123 预付账款-09001-' + SHOP, 0, 50)) +
                   entries('2026-11-02', '记-002', '支付示例云团货款', (BOC, 0, 100),
                           ('1123 预付账款-09002-' + VENDOR, 100, 0)), '202611')
        c.template([['20261101', '供应商货款退回', 50, None, 500050, SHOP, ''],
                    ['20261102', '支付示例云团货款', None, 100, bal, VENDOR, '']])
        c.bank('202612', [tx(261203, SHOP, -1643, '退还借款'), tx(261204, SHOP, 2478, '退回借款'),
                          tx(261205, SHOP, 12345, '临时周转'), tx(261205, SHOP, -400, '还款'),
                          tx(261206, SHOP, 3150.67, '门店货款'), tx(261207, SHOP, -113, '退还货款'),
                          tx(261208, SHOP, 226, '退回采购货款'), tx(261209, VENDOR, -4230.80, '12月仓储托管服务费'),
                          tx(261210, VENDOR, -321, '11月份外包费'), tx(261211, VENDOR, -777, '示例乙仓配送费'),
                          tx(261212, VENDOR, -100, '快运费')], opening=bal)
        c.run()
        expected = ['借款']*4 + ['收到货款', '货款退回', '供应商货款退回', '支付12月外包服务费',
                              '支付11月外包服务费', '支付示例乙仓配送费', '支付示例乙仓配送费']
        assert c.book['支付摘要'].tolist() == expected, c.book
        assert all(any(line.startswith('!! ') and text in line and '与历史不同' in line
                       for line in c.log.splitlines()) for text in ('门店货款', '仓储托管服务费', '示例乙仓配送费'))
        from classify import Classifier
        import common
        labels = c.labels.iloc[:2].copy()
        labels['date'] = pd.to_datetime(labels.date)
        model = Classifier(common.load_partners()).fit(labels)
        assert model.predict(common.load_bank().iloc[2:]).pred_code.tolist() == (
            ['2241']*4 + ['1122', '1122', '1123'] + ['56019004']*2 + ['56019002']*2)
        pd.DataFrame([[9, '支付示例乙仓配送费'], [11, '报销员工各项费用']], columns=['bid', 'summary']).to_csv(
            c.parsed/f'费用付款_{DEC}.csv', index=False)
        assert make(c)['支付摘要'].tolist() == expected


def test_period_and_reverse():
    with example() as c:
        c.partners([SHOP], [VENDOR])
        office = '模拟扣款处'
        tax = ['2027年1月扣缴个人所得税所属期2026年12月', '2027年1月增值税税款所属2026-12',
               '社保费款所属期２０２６１１', '个税所属期20261101-20261130', '2026年11月与12月个税']
        c.bank('202701', [tx(270107, office, -123.45, p, '实时缴税') for p in tax] +
               [tx(270108, SHOP, -1250, '借款', ref='3/4/810100001'),
                tx(270109, VENDOR, -1250, '采购货款', ref='3/4/810100002'),
                tx(270110, VENDOR, 1250, '冲正原流水号8101000019', '冲正'),
                tx(270111, VENDOR, 1250, '冲正原流水号8101000029', '冲正')])
        c.run('2027-01')
        assert c.book['支付摘要'].tolist() == ['12月份个税', '12月份增值税及附加税', '11月份社保', '11月份个税',
                                          '', '借款', '支付示例云团货款', '', '支付示例云团货款'], c.book
        assert c.ask['导入文件行号'].tolist() == [6, 9]
        assert '所属月份' in c.ask.iloc[0]['原因'] and c.book.iloc[7]['支出金额'] == -1250


def test_number_and_normal():
    with example() as c:
        c.partners([SHOP], [VENDOR])
        path = c.raw/'往来单位名单.xls'
        xml = path.read_text(encoding='utf-8').replace('<Row/><Row/>', '<Row/><Row><Data>编　\n号</Data><Data>名称</Data></Row>')
        path.write_text(xml, encoding='utf-8')
        c.bank('202612', [tx(261201, SHOP, 200, '门店货款'), tx(261202, VENDOR, -125, '示例乙仓物料'),
                          tx(261203, VENDOR, -30, '物料费')])
        c.run(names=True)
        assert c.book.values.tolist() == [[20261201, '收到货款', 200, '', 500200, SHOP, ''],
                                          [20261202, '支付示例云团货款', '', 125, 500075, VENDOR, ''],
                                          [20261203, '支付示例云团货款', '', 30, 500045, VENDOR, '']]
        assert c.ask.empty and '!! ' not in c.log, c.log
        assert pd.read_excel(c.out/f'需新增往来_{DEC}.xlsx').empty
        path.write_text(xml.replace('<Data>名称', '<Data>编码</Data><Data>名称'), encoding='utf-8')
        c.run(names=True)
        assert '重名列 编码' in c.log and '暂停列出' in c.log
        assert pd.read_excel(c.out/f'需新增往来_{DEC}.xlsx').empty


if __name__ == '__main__':
    run(globals())
