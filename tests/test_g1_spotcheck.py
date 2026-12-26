"""虚构中行、支付宝和两次回表。在工程内临时目录中运行。"""
from collections import Counter
from contextlib import redirect_stdout
import hashlib
from io import StringIO
import math
from pathlib import Path
import sys
import tempfile
from unittest.mock import patch

from openpyxl import load_workbook
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT/'src'))
import common
import delivery as d
import intake
import spotcheck as sc
from yiqi_export import COLS

MONTH = '2026-12'


def test_limits():
    assert sc.upper95(0, 0) is None
    assert sc.upper95(1, 1) == 1
    assert math.isclose(sc.upper95(100, 0), 1-.05**.01)
    assert math.isclose(sc.upper95(10, 1), .3941633024365)
    for n, k in [(7, 3), (25, 2), (100, 15)]:
        p = sc.upper95(n, k)
        assert math.isclose(sum(math.comb(n, i)*p**i*(1-p)**(n-i) for i in range(k+1)), .05)


def test_large():
    rows = {}

    def add(channel, amount, co, summary='支付货款', purpose='', kind='', supplier=''):
        rows[str(len(rows))] = dict(渠道=channel, 分=amount, 对方户名=co, 订单公司=supplier,
                                    我们写的摘要=summary, 银行用途=purpose, 交易类型=kind, 依据='', 说明='')

    for sign in (-1, 1):
        add('中行', sign*9900, '虚构账户', '银行互转')
        add('支付宝', sign*9800, '虚构公户', '转账', '充值（大额充值）')
        add('中行', sign*9700, '虚构员工', '支付11月工资')
        add('中行', sign*9600, '虚构员工', '付款', kind='代发划转')
        add('中行', sign*9500, '虚构账户', '付款', '支付手续费')
        add('中行', sign*9400, '虚构账户', '支付公户转支付宝')
        add('中行', sign*9300, '虚构账户', '付款', '代发工资')
        add('中行', sign*9200, '虚构账户', '支付手续费')
        add('中行', sign*9100, '虚构账户', '转账', kind='代发收费')
        for i in range(25):
            add('中行', sign*(800-i), f'虚构中行{sign}号{i}店')
            add('支付宝', sign*(900-i), f'虚构卖家{sign}号{i}店')
    common_name = '虚构云星供货公司'
    add('中行', -1500, common_name)
    add('支付宝', -1499, '模拟平台', supplier='虚构市'+common_name)
    add('中行', -1498, '另一平台', supplier=common_name)
    add('支付宝', -1497, common_name)
    add('中行', 1496, common_name)
    add('中行', -898, '虚构交错商店')
    month = '2027-02'
    path = d.parsed('抽查选行_' + month + '.csv')
    # 升级前抽中过互转，重跑不能沿用旧结果。
    stamp = hashlib.sha256('\n'.join(sorted(rows)).encode()).hexdigest()
    saved = dict(流水清单=stamp, 定位='0', 原因='大额付款')
    d.write(path, [saved], list(saved))
    chosen = sc.sample(month, rows)
    payments = [x for x, reason in chosen if reason == '大额付款']
    income = [x for x, reason in chosen if reason == '大额收款']
    assert [x['分'] for x in payments] == [-1500, -1499, -900, -899, -898, -898, -800, -799]
    assert [x['分'] for x in income] == [900, 899, 800, 799, 798]
    assert sum(x['渠道'] == '支付宝' for x in payments) == 4
    assert sum(x['渠道'] == '支付宝' for x in income) == 2
    assert sum(d.same(x['订单公司'] or x['对方户名'], common_name) for x in payments + income) == 2
    assert sc.sample(month, dict(reversed(list(rows.items())))) == chosen
    few = {k: r for k, r in rows.items() if r['渠道'] == '支付宝' or r['分'] == -799}
    few_chosen = sc.sample(month, few)
    assert [x['分'] for x, why in few_chosen if why == '大额付款'] == [-1499, -799]
    assert not any(why == '大额收款' for _, why in few_chosen)


def test_evidence():
    month = '2027-01'
    template, voucher, store, supplier, memo, blank, ali, account = [
        '虚构样本'+str(i)+'号商店' for i in range(8)]
    folder = Path(common.RAW, 'yiqi_template')
    folder.mkdir()
    old = [['20261201', '收到货款', 50, None, 50, template, ''],
           ['20261223', '收到货款', 35, None, 85, template, ''],
           ['20261231', '收到货款', None, 12, 73, template, ''],
           ['20270102', '收到货款', 10, None, 83, template, '']]
    pd.DataFrame(old, columns=COLS).to_excel(folder/'模拟模板.xlsx', index=False)
    partners = [dict(kind='customer', name=store), dict(kind='supplier', name=supplier)]
    d.write(d.parsed('partners.csv'), partners[:1], list(partners[0]))
    d.write(d.parsed('partners_new.csv'), partners[1:], list(partners[1]))
    labels = [dict(date=day, amount=-100, cp_name=voucher, vid=vid, summary='首行摘要', link_method='amount')
              for day, vid in [('2026-10-05', '甲'), ('2026-12-06', '乙')]]
    labels += [dict(labels[-1], vid='丙', date='2026-12-09', link_method='amount-ambiguous'),
               dict(labels[-1], vid='丁', date='2026-12-10', cp_name=account, amount=10, summary='收到货款'),
               dict(labels[-1], vid='戊', date='2027-02-08', cp_name=account, amount=20, summary='收到货款')]
    d.write(d.parsed('bank_labeled.csv'), labels, list(labels[0]))
    lines = [dict(date=x['date'], vid=x['vid'], acct_code='1123', aux_name=co, summary=s, dr=100, cr=0)
             for x in labels[:2] for co, s in [('虚构另一家', '首行摘要'), (voucher, '支付样本货款')]]
    d.write(d.parsed('vouchers.csv'), lines, list(lines[0]))
    rows = []

    def add(co, summary, source, why='', purpose='', amount=10):
        row = dict.fromkeys(d.BASE, '')
        row.update(对方户名=co, 日期='2027-01-03', 流水号=str(len(rows)), 金额=amount, 余额=100,
                   我们写的摘要=summary, 依据=source, 说明=why, 银行用途=purpose, 导入文件行号=len(rows)+2)
        rows.append(row)

    add(template, '收到货款', 'template-history', '以前的导入表里有 2 次这样写')
    add(voucher, '支付样本货款', 'voucher-history', '以前的凭证里有 2 次这样写', amount=-200)
    add(store, '收到货款', 'account', 'partners')
    add(supplier, '支付样本货款', 'short-name-guess', amount=-300)
    add(memo, '支付配送费', 'keyword', purpose='12月配送费', amount=-250)
    add(blank, '收到货款', '')
    add(ali, '支付阿里货款', '1688订单', amount=-120)
    add(account, '收到货款', 'account', 'history')
    d.write(d.snapshot(month, '中行'), rows, d.BASE)
    sc.run(month)
    wb = load_workbook(d.output('抽查表', month))
    why = {r[3]: r[8] for r in list(wb.active.values)[2:]}
    wb.close()
    assert why[template] == '以前 2 次都这么写，最近一次是 12月23日', why
    assert why[voucher] == '以前 2 次都这么写，最近一次是 12月6日'
    assert why[account] == '以前 1 次都这么写，最近一次是 12月10日'
    assert why[store] == '第一次出现，名单上是门店'
    assert why[supplier] == '第一次出现，名单上是供应商'
    assert why[memo] == '用途写了“12月配送费”' and why[blank] == '没有留下依据'
    assert '1688订单' in why[ali] and ali in why[ali]
    assert sc.explain(dict(rows[4], 依据='bank-purpose')) == why[memo]
    assert sc.explain(dict(rows[6], 依据='meituan-order', 说明='美团订单 1月3日 虚构店')) == '美团订单 1月3日 虚构店'
    labels[-2].update(summary='模拟其他摘要', acct_code='1122')
    d.write(d.parsed('bank_labeled.csv'), labels, list(labels[-2]))
    check = dict(rows[-1], 分=1000, 渠道='中行')
    sc.add_evidence(month, [(check, '')])
    assert sc.explain(check) == '以前 1 次都记在应收账款，最近一次是 12月10日'


def run():
    with tempfile.TemporaryDirectory(dir=ROOT) as tmp:
        root = Path(tmp)
        raw, parsed, out = root/'data/raw', root/'data/parsed', root/'out'
        for p in (raw, parsed, out):
            p.mkdir(parents=True)
        common.ROOT, common.RAW, common.PARSED = tmp, str(raw), str(parsed)
        intake.RAW, intake.BATCH = str(raw), str(raw/'批次月份.csv')
        bank = []
        for i in range(95):
            amount = (1 if i % 2 else -1) * (500-i)
            bank.append(dict(bid=i, ref=f'流水{i}', date='2026-12-03', amount=amount, balance=2500-i,
                             cp_name=f'模拟流星{i}号商店', purpose='货款', type='普通', page=i//15+1, seq=i%15+1,
                             pred_summary='支付模拟货款' if amount < 0 else '收到货款',
                             summary_source='short-name-guess' if i % 2 == 0 else 'account'))
        bank[0].update(pred_summary='支付手续费', type='收费')
        original = pd.DataFrame(bank)
        d.write(d.parsed('bank_boc.csv'), bank, list(bank[0]))
        frame = d.bank_rows(original, [i == 1 for i in range(len(bank))])
        d.save(MONTH, '中行', lambda: frame)
        pd.DataFrame([['20261203', r['pred_summary'], max(0, r['amount']), max(0, -r['amount']),
                       r['balance'], r['cp_name'], None] for r in bank], columns=COLS).to_excel(d.output('亿企导入', MONTH), index=False)
        pd.DataFrame({'导入文件行号': [3]}).to_excel(d.output('亿企导入_待确认', MONTH), index=False)
        ali = pd.DataFrame([['20261209', '支付阿里货款', None, 6+i, 100-i, f'虚构月光{i}公司', '']
                            for i in range(7)], columns=COLS)
        ali.attrs['details'] = [(f'付{i}', '模拟订单', '1688订单', '有歧义' if i < 2 else '') for i in range(7)]
        d.save(MONTH, '支付宝', lambda: d.alipay_rows(ali, pd.DataFrame()))
        ali.to_excel(d.output('亿企导入_支付宝', MONTH), index=False)
        source = d.output('亿企导入', MONTH)
        original_file = source.read_bytes()
        path = d.output('抽查表', MONTH)

        def generate():
            log = StringIO()
            with redirect_stdout(log):
                sc.run(MONTH)
            wb = load_workbook(path)
            ws = wb.worksheets[0]
            assert ws.data_validations.dataValidation[0].formula1 == '"对,不对"'
            answers = list(ws.values)[2:]
            text = wb['累计']['A1'].value
            wb.close()
            assert text in log.getvalue()
            return answers, log.getvalue()

        rows, _ = generate()
        assert len(rows) == len({(x[9], x[10]) for x in rows}) == 50
        assert Counter(x[1] for x in rows) == {'大额付款': 8, '大额收款': 5, '以前没出现过的公司': 7,
                                            '靠推断填写': 5, '随机抽查（中行）': 20, '随机抽查（支付宝）': 5}
        assert rows[0][5] == 498 and rows[8][4] == 497
        assert all(x[10] >= 4 and x[8] and '手续费' not in x[7] for x in rows)
        assert generate()[0] == rows
        # 旧月新增了第一次选中的公司，整表 bid 也变了。
        earlier = [dict(bank[x[10]-2], date='2026-11-01') for x in rows[13:20]]
        changed = earlier + [dict(r, bid=r['bid']+7) for r in bank]
        d.write(d.parsed('bank_boc.csv'), changed, list(bank[0]))
        assert generate()[0] == rows

        def reply(items):
            wb = load_workbook(path)
            for i, answer, fix in items:
                wb.active.cell(i+3, 12, answer)
                wb.active.cell(i+3, 13, fix)
            returned = root/'随便起的名字.xlsx'
            wb.save(returned)
            wb.close()
            assert intake.what(returned) == ('抽查表', MONTH)
            with patch.object(sys, 'argv', ['intake.py', MONTH, str(returned)]):
                intake.main()
            assert list((raw/'收到的').rglob(returned.name))
            return generate()[1]

        result = d.parsed('抽查结果.csv')
        first = reply([(0, '不对', '换个简称'), (25, '对', ''), (26, '不对', '改成借款')])
        assert len(d.read(result)) == 3 and '看了 2 行，错了 1 行' in first
        assert f'!! {MONTH} 中行导入表第 {rows[26][10]} 行，改成“改成借款”' in first
        second = reply([(25, '对', ''), (45, '对', ''), (46, '对', ''), (3, '不对', '改成售后')])
        assert '看了 3 行，错了 0 行' in second and '改成借款' not in second
        assert len(d.read(result)) == 4 and generate()[1] == second
        assert original_file == source.read_bytes()
        old = dict(d.read(result)[0], 月份='2026-11', 为什么抽到='随机抽查（中行）', 对不对='不对')
        d.write(result, [old, *d.read(result)], sc.FIELDS)
        assert '看了 4 行，错了 1 行' in generate()[1]
        test_large()
        test_evidence()


if __name__ == '__main__':
    test_limits()
    run()
    print('OK')
