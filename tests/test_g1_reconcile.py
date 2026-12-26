"""只在工程内的临时目录验证交付留底、核对和历史。"""
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
import sys
import tempfile
from unittest.mock import patch

import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT/'src'))
import common
import delivery as d
import reconcile as rec
import yiqi_export

MONTH, DAY = '2026-12', '2026-12-06'
A, B, C = '虚构青雀供货有限公司', '虚构月帆商店', '虚构银鸥供货有限公司'
MT = '模拟三快收款平台'
BANK = d.BANK + ' 银行存款'
ALI = d.ALIPAY + ' 其他货币资金-支付宝'
AFTER = '19019101 待处理财产损溢-售后'


def test_voucher_lines():
    # 故意让整张凭证的标签都指向最大的一行，包括直付的流水。
    def compare(payments, entries, extra=None):
        rows, labels, lines = [], {}, []
        for co, amount, summary in entries:
            lines.append(dict(vid='模拟凭证', acct_code='1123', acct_name='预付账款-09001-'+co,
                              aux_name=co, summary=summary, dr=amount, cr=0))
        biggest = max(lines, key=lambda x: x['dr'])
        for n, (payee, supplier, amount) in enumerate(payments):
            r = dict(日期=DAY, 流水号=str(n), 金额=-amount, 余额=300+n, 对方户名=payee, 订单公司=supplier,
                     我们写的摘要='支付采购货款', 待确认='否', 交易类型='普通', 导入文件行号=n+2)
            rows.append(r)
            labels[d.key(r)] = dict(biggest, summary='整张凭证的首行')
        if extra:
            direct = dict(date=DAY, ref='补来', amount=-extra[1], balance=0, cp_name=extra[0], vid='模拟凭证')
            labels[d.key(direct)] = direct
        return rec.compare_bank(rows, labels, {'模拟凭证': lines})

    platform = '虚构1688结算平台'
    checks = compare([(MT, A, 8104.35), (MT, C, 1345.12), (B, '', 312.67)],
                     [(A, 8104.35, '第一家'), (C, 1345.12, '第二家'), (B, 312.67, '直付')])
    assert [(x.status, x.detail()[6]) for x in checks] == [('一样', '第一家'), ('一样', '第二家'), ('一样', '直付')]
    checks = compare([(MT, A, 11.01), (platform, A, 22.02), ('虚构市'+A, '', 33.03), (C, '', 700)],
                     [(C, 700, '另一家'), (A, 41, '货款上半月'), (A, 25.06, '货款下半月')])
    assert all(c.status == '一样' for c in checks), checks
    assert checks[0].actual['value'] == -6606 and checks[0].detail()[6] == '货款上半月、货款下半月'
    checks = compare([(MT, A, 11.01)], [(A, 22.02, '补来的直付')], extra=(A, 11.01))
    assert len(checks) == 1 and checks[0].status == '一样'
    checks = compare([(MT, A, 33), (platform, C, 55)], [(A, 55, '实记甲'), (C, 33, '实记丙')])
    assert all(c.who == rec.ACCOUNTANT and '对调' in c.why for c in checks)
    assert checks[0].detail()[6] == '实记丙' and checks[0].expected_amount == -5500
    checks = compare([(MT, A, 99), (platform, B, 15)], [(A, 99, '第一家'), (platform, 15, '平台代收')])
    assert checks[0].status == '一样' and checks[1].who == rec.ACCOUNTANT
    assert all(s in checks[1].why for s in ('第2行', platform, '平台代收', B))
    checks = compare([(MT, A, 12), (MT, A, 12)], [(A, 12, '只记一笔'), (C, 12, '另一笔')])
    assert [c.who for c in checks] == ['', rec.ACCOUNTANT]
    checks = compare([(MT, A, 12)], [(C, 12, '候选一'), (B, 12, '候选二')])
    assert checks[0].who == rec.UNKNOWN and not checks[0].actual
    checks = compare([(MT, A, 12), (MT, B, 12)], [(C, 12, '分不清是哪家')])
    assert all(c.who == rec.UNKNOWN for c in checks)
    checks = compare([(MT, A, 12), (MT, C, 15)], [(MT, 27, '平台合记')])
    assert all(c.who == rec.ACCOUNTANT and '平台合记' in c.why for c in checks)
    checks = compare([(MT, A, 12), (MT, C, 15)], [(MT, 27.01, '差一分')])
    assert all(c.who == rec.UNKNOWN for c in checks)


def test_alipay_month():
    rows = [['20261208', '支付阿里货款', None, 1474, 0, A, ''],
            ['20261210', '支付阿里货款', None, 1810, 0, A, ''],
            ['20261208', '支付阿里货款', None, 120, 0, C, ''],
            ['20261211', '货款退回', 10, None, 0, C, '']]
    rows.extend([f'202612{n+1:02}', '银行互转', amt, None, 0, f'模拟公户{n}', '']
                for n, amt in enumerate([100000]*10 + [130000]))
    rows = d.alipay_rows(pd.DataFrame(rows, columns=yiqi_export.COLS), pd.DataFrame())
    def entry(code, dr=0, cr=0, co=''):
        return dict(vid='月末', date='2026-12-31', acct_code=code, acct_name=co or code,
                    aux_name=co, summary=co+'月末合记', dr=dr, cr=cr)
    lines = [entry(d.ALIPAY, 1126606), entry(d.BANK, cr=1130000),
             entry('1123', 3284, co=A), entry('1123', 110, co=C)]
    checks, free = rec.compare_companies('支付宝', rows, {'月末': lines})
    assert not free and len(checks) == 15 and all(c.status == '一样' for c in checks)
    assert checks[-1].actual['value'] == 113000000 and checks[1].actual['value'] == -328400
    lines[2]['dr'] = 3284.01
    checks, _ = rec.compare_companies('支付宝', rows, {'月末': lines})
    assert not any(c.status == '一样' for c in checks[:2])
    # 单笔 1688 付款拆成两条分录，同凭证另一家恰好也记了这个金额。
    rows[0]['订单公司'] = A
    lines[2:] = [entry('1123', 1474, co=C), entry('1123', 1000, co=A), entry('1123', 474, co=A)]
    checks, free = rec.compare_companies('支付宝', rows[:1], {'月末': lines})
    assert checks[0].status == '一样' and any(v['aux_name'] == C for v in free)
    lines[2:] = [entry('1123', 1474, co=MT)]
    checks, _ = rec.compare_companies('支付宝', rows[:1], {'月末': lines})
    assert checks[0].who == rec.ACCOUNTANT and MT+'月末合记' in checks[0].why
    batch = [dict(rows[0], 流水号='批付甲', 金额=-x, 对方户名=co, 订单公司=co)
             for co, x in [(A, 1000), (C, 474)]]
    checks, _ = rec.compare_companies('支付宝', batch, {'月末': lines})
    assert all(c.who == rec.ACCOUNTANT and '合记' in c.why for c in checks)
    batch[1]['流水号'] = '批付乙'
    checks, _ = rec.compare_companies('支付宝', batch, {'月末': lines})
    assert not any(c.who == rec.ACCOUNTANT for c in checks)


def run():
    assert rec.nature('支付丰收货款', False) == '付货款'
    assert d.key({'ref': '0012'}) == d.key({'ref': '12.0'})
    with tempfile.TemporaryDirectory(dir=ROOT) as tmp:
        root = Path(tmp)
        common.ROOT = yiqi_export.ROOT = tmp
        parsed, out = root/'data/parsed', root/'out'
        common.PARSED, common.RAW = str(parsed), str(root/'data/raw')
        parsed.mkdir(parents=True)
        out.mkdir()
        path = d.output('对账结果', MONTH)
        buf = StringIO()
        with redirect_stdout(buf):
            rec.run(MONTH)
        assert buf.getvalue().strip() == f'还没有 {MONTH} 的会计账，先不对'
        assert not path.exists() and not list(parsed.iterdir())

        bank, labels, book = [], [], []

        def line(no, summary, ac, dr=0, cr=0):
            code, name = ac.split(' ', 1)
            book.append(dict(month=MONTH, vid=MONTH+'/'+no, vno=no, date=DAY, acct_code=code, acct_name=name,
                             aux_name=d.company(ac) if code in ('1122', '1123') else '',
                             summary=summary, dr=dr, cr=cr))

        def pay(co, amt, ours, theirs, ac, no, src='account'):
            i = len(bank)
            r = dict(bid=i, day=20261206, date=DAY, ref=f'00{i}', cp_name=co, amount=amt, balance=5000+i,
                     type='普通', purpose='模拟用途', page=2, seq=i+1, pred_summary=ours, summary_source=src, reversal=False)
            bank.append(r)
            code, name = ac.split(' ', 1)
            labels.append(dict(r, bid=i+99, vid=MONTH+'/'+no if no else '', summary=theirs, acct_code=code,
                               acct_name=name, aux_name=d.company(ac) if code in ('1122', '1123') else ''))
            if no:
                line(no, theirs, ac, max(0, -amt), max(0, amt))
                line(no, theirs, BANK, max(0, amt), max(0, -amt))

        def pre(co):
            return '1123 预付账款-09001-' + co

        def ar(co):
            return '1122 应收账款-09002-' + co

        pay(A, -210, '支付青雀货款', '支付青雀货款', pre('云岭市'+A), '记-001')
        pay(C, -212, '支付银鸥（阿里）', '支付青雀货款', pre(C), '记-001')
        pay(B, -500, '银行互转', '支付10月提现公户支付宝', ALI, '记-002')
        pay(MT, -380, '支付青雀货款', '支付货款', pre(MT), '记-003', 'meituan-order')
        pay(B, 200, '收到货款', '收到货款', '224190030099 其他应付款-保证金', '记-004')
        pay(B, 12345, '保证金', '货款', ar(B), '记-005', 'guess-deposit')
        pay('', -1, '支付手续费', '支付手续费', '22419001 手续费', '')
        pay('范小例', -33, '报销员工各项费用', '买文具', '56029102 管理费用-办公费', '记-006')
        pay(A, -76, '支付青雀货款', '支付青雀货款', pre(C), '记-007')
        pay(A, 15.21, '供应商货款退回', '售后收回', AFTER, '记-011')
        pay(C, 12.34, '售后退款', '冲预付', pre(C), '记-012')
        pay(B, -5, '支付手续费', '按月合记', '22419001 手续费', '记-013')
        pay(A, -77, '支付青雀货款', '', pre(A), '')
        frame = pd.DataFrame(bank).set_index('bid', drop=False)
        frame.attrs['orders'] = {3: (A, '美团订单 12月6日 模拟店')}
        d.write(d.parsed('bank_boc.csv'), bank, list(bank[0]))
        d.write(d.parsed('bank_labeled.csv'), labels, list(labels[0]))

        def export():
            with patch.object(sys, 'argv', ['yiqi_export.py', 'make', MONTH]), patch.object(yiqi_export, '_check_statement'), \
                    patch.object(yiqi_export, 'build', return_value=frame):
                yiqi_export.main()

        export()
        original = d.snapshot(MONTH, '中行').read_bytes()
        assert d.read(d.snapshot(MONTH, '中行'))[5]['待确认'] == '是'
        ali = pd.DataFrame([['20261206', '支付阿里货款', None, 60, 500, A, ''],
                            ['20261206', '支付阿里货款', None, 40, 460, A, ''],
                            ['20261206', '支付阿里货款', None, 99, 361, C, ''],
                            ['20261206', '阿里货款退回', 20, None, 381, C, ''],
                            ['20261206', '银行互转', 500, None, 881, '', ''],
                            ['20261207', '阿里货款退回', 50, None, 931, A, ''],
                            ['20261208', '售后退款', 40, None, 971, C, '']], columns=yiqi_export.COLS)
        d.save(MONTH, '支付宝', lambda: d.alipay_rows(ali, pd.DataFrame()))
        line('记-008', '批付', pre(A), 100)
        line('记-008', '批付', pre(C), 79)
        line('记-008', '批付', ALI, 0, 179)
        line('记-014', '退款合并', ALI, 90)
        line('记-014', '退款记售后', AFTER, 0, 50)
        line('记-014', '退款冲预付', pre(C), 0, 40)

        def draft(no, s, ac, dr=0, cr=0):
            return dict(记账日期=DAY, 凭证号=no, 摘要=s, 科目=ac, 借方金额=dr, 贷方金额=cr)

        stock = [draft('记-009', '入库', pre(A), 0, 12.01), draft('', '入库', pre(C), 0, 23)]
        d.save(MONTH, '入库', lambda: d.invoice_rows('入库', stock, []))
        line('记-009', '本月入库', pre(A), 0, 23)
        line('记-009', '本月入库', pre(C), 0, 12.01)
        sales = [draft('收入-1', '销售收入', ar(B), 9.99)]
        d.save(MONTH, '收入', lambda: d.invoice_rows('收入', sales, []))
        line('记-010', '销售收入', ar(B), 10)
        expenses = [draft('费-01', '报销', '56029102 管理费用-办公费', 32.99),
                    draft('', '报销', '56029103 管理费用-差旅费', .01), draft('', '报销', BANK, 0, 33)]
        d.save(MONTH, '费用', lambda: d.expense_rows(MONTH, expenses, [dict(no='费-01', bids=[7])]))
        # 会计把两笔报销合记时只能加一次科目，分摊对上就算相同。
        split = [dict(bank[7], ref=f'单{i}', bid=i, amount=-x) for i, x in enumerate((10, 23))]
        with patch.object(d, 'bank_data', return_value=split):
            drafts = []
            for i, r in enumerate(split):
                drafts += [draft(f'费-0{i+1}', '报销', '56029102 管理费用-办公费', -r['amount']),
                           draft('', '报销', BANK, 0, -r['amount'])]
            rows = d.expense_rows(MONTH, drafts, [dict(no=f'费-0{i+1}', bids=[i]) for i in range(2)])
        merged = rec.compare_expense(rows, {d.key(r): labels[7] for r in split},
                                     {labels[7]['vid']: [v for v in book if v['vid'] == labels[7]['vid']]})
        assert [x.status for x in merged] == ['一样', '一样'], merged
        d.write(d.parsed('vouchers.csv'), book, list(book[0]))
        frame.at[4, 'pred_summary'] = '保证金'
        export()
        assert d.snapshot(MONTH, '中行').read_bytes() == original
        for k in rec.KINDS:
            old = d.snapshot(MONTH, k).read_bytes()
            d.save(MONTH, k, lambda: [])
            assert old == d.snapshot(MONTH, k).read_bytes()
        rec.run(MONTH)
        rec.run(MONTH)
        history = d.read(d.parsed('对账历史.csv'))
        assert len(history) == 1 and '1/7' in history[0]['中行']
        assert history[0]['涉及金额'] == '701.00' and history[0]['费用另列（元）'] == '33.00'
        wb = load_workbook(path)
        assert wb.sheetnames == ['结论', '没标却不一样', '标出来过的', '会计账里要核对的', '退款记法不同', '历次']
        assert list(wb['结论'].values)[0][10:13] == ('像我们的错', '像会计笔误', '说不清')
        stats = {v[0]: v[1:] for v in list(wb['结论'].values)[1:6]}
        assert stats['中行'][:6] == (8, 4, 4, 1, 3, 7), stats
        assert stats['中行'][8] == 1 and '1/7' in stats['中行'][6]
        assert stats['中行'][9:12] == (2, 2, 0) and stats['费用'][9:12] == (0, 0, 1)
        assert '0/2' in stats['入库'][6] and '1/1' in stats['费用'][6]
        summary = wb['结论']['A8'].value
        assert '能比的有 15 行' in summary and '费用另比' in summary and '元' not in summary
        assert '4 行像会计笔误' in wb['结论']['A9'].value
        assert '退款记法不同 4 行，共 117.55 元（冲货款还是记售后，由会计定）' == wb['结论']['A10'].value
        assert '手续费 2 行，按月合记，不逐笔比' in wb['结论']['A11'].value
        assert {r[6] for r in list(wb['退款记法不同'].values)[1:]} == {'售后收回', '冲预付', '退款记售后', '退款冲预付'}
        assert stats['支付宝'][:3] == (5, 5, 0), stats
        assert stats['入库'][:3] == (2, 0, 2)
        assert stats['收入'][:3] == stats['费用'][:3] == (1, 0, 1)
        diff = list(wb['没标却不一样'].values)[1:]
        assert [abs(x[3]) for x in diff] == sorted([380, 200, 76, 12.01, 23, 33, 9.99], reverse=True)
        assert diff[1][5] == '收到货款' and '我们的问题' in diff[1][10]
        suspicious = list(wb['会计账里要核对的'].values)[1:]
        assert len(suspicious) == 4 and sum('对调' in x[6] for x in suspicious) == 2, suspicious
        assert any(x[2:5] == (MT, -380, A) for x in suspicious)
        assert wb['标出来过的'].max_row == wb['历次'].max_row == 2
        assert '当时请人确认过，会计记的是1122 应收账款' in wb['标出来过的']['K2'].value
        assert '看着像我们的问题' not in str(list(wb['标出来过的'].values))
        wb.close()
        d.snapshot(MONTH, '中行').rename(parsed/'留底副本.csv')
        rec.run(MONTH)
        wb = load_workbook(path)
        assert '用现在的程序重算的，不是当时交出去的' in wb['结论']['N2'].value
        assert wb['结论']['F2'].value == 2 and wb['历次'].max_row == 2
        wb.close()
        # 旧月份缺少新增的两列，重跑本月不能改旧数字，也不能给旧月补假的零。
        legacy = {k: v for k, v in history[0].items() if k not in ('费用另列（元）', '没标像会计笔误')}
        legacy.update(月份='2026-11', 涉及金额='500.01', 没标的错误率='2/10（20.00%）')
        d.write(d.parsed('对账历史.csv'), [legacy], list(legacy))
        rec.run(MONTH)
        old, new = d.read(d.parsed('对账历史.csv'))
        assert all(old[k] == v for k, v in legacy.items()) and old['费用另列（元）'] == old['没标像会计笔误'] == ''
        assert new['月份'] == MONTH and new['费用另列（元）'] == '33.00'
        wb = load_workbook(path)
        assert wb['历次']['E2'].value == 500.01 and wb['历次']['K2'].value is None
        assert wb['历次']['K3'].value == 33 and wb['历次']['L3'].value == 3
        wb.close()


if __name__ == '__main__':
    test_voucher_lines()
    test_alipay_month()
    run()
    print('OK')
