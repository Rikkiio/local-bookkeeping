"""在工程内的临时账套跑。python -E -X utf8 tests/test_f3_expenses.py"""
import contextlib
import io
from pathlib import Path
import shutil
import sys
import tempfile
from types import SimpleNamespace
from unittest.mock import patch

sys.dont_write_bytecode = True
ROOT = Path(__file__).resolve().parents[1]
MONTH, JAN, FEB = '2026-12', '2027-01', '2027-02'
OWN = '虚构甲（样本）有限公司'
SELLER = '虚构乙纸品有限公司'
COLS = '照片 付款对象 单据日期 部门 费用类别 用途说明 金额 自检 附件张数'.split()


def setup(name):
    global home, parsed, out
    home = temp / name
    parsed, out = home / 'data/parsed', home / 'out'
    for p in (home / 'data/raw', parsed, out):
        p.mkdir(parents=True)
    common.ROOT = exp.ROOT = vision.ROOT = delivery.ROOT = expense.ROOT = str(home)
    common.PARSED = social.PARSED = str(parsed)
    delivery.TABLE = str(parsed / '货单.csv')
    common.RAW = str(home / 'data/raw')
    common.OWN_NAME = OWN
    common._tax.clear()
    pd.DataFrame([(m, m) for m in [MONTH, JAN, FEB]], columns=['目录', '月份']).to_csv(
        home / 'data/raw/批次月份.csv', index=False)
    for m in (MONTH, JAN, FEB):
        (home / 'data/raw' / m).mkdir()
    history()


def history(depts=()):
    data = [['2026-11-23', '2026-11', '记-001', '测试', '10029101', '银行存款', 1, 0]]
    data.extend(['2026-11-23', '2026-11', '记-002', '计提11月份社保-' + d, '56029001', '社会保险费', n, 0] for d, n in depts)
    pd.DataFrame(data, columns='date month vid summary acct_code acct_name dr cr'.split()).to_csv(
        parsed / 'vouchers.csv', index=False)


def bank(*rows):
    data = [[i, day, name, -amt, kind[0] if kind else '转账', purpose, '']
            for i, (day, name, amt, purpose, *kind) in enumerate(rows, 1)]
    pd.DataFrame(data, columns='bid date cp_name amount type purpose memo'.split()).to_csv(
        parsed / 'bank_boc.csv', index=False)


def form(key, name, amount, day='2026-12-01', pages=1, state='通过'):
    return [f'报销{key}.jpg', name, day, '示例甲部', '办公费', '纸巾', amount, state, pages]


def forms(*data, m=MONTH):
    for row in data:
        (home / 'data/raw' / m / row[0]).touch()
    pd.DataFrame(data, columns=COLS).to_csv(parsed / f'报销单_{m}_本地模型识别.csv', index=False)


def bill(k, total=113, **kwargs):
    p = dict(number=f'{k:020d}', seller=SELLER, kind='专票', buyer='虚构甲(样本) 有限公司', total=total,
             amount=100, tax=13, ok=True, date='2026-12-01', text='', items='纸巾', type='物品', path=str(home / f'{k}.pdf'))
    p.update(kwargs)
    return p


def main(module, *args):
    buf = io.StringIO()
    with patch.object(sys, 'argv', ['test', *args]), contextlib.redirect_stdout(buf):
        module.main()
    return buf.getvalue()


def sheet(name):
    return pd.read_excel(out / f'费用凭证草稿_{MONTH}.xlsx', sheet_name=name, keep_default_na=False)


def test_empty():
    bank(('2026-12-03', '甲小月', 113, '报销'))
    path = parsed / f'报销单_{MONTH}_本地模型识别.csv'
    with patch.object(vision, 'ask', side_effect=AssertionError):
        vision.extract('假模型', MONTH)
    assert pd.read_csv(path).columns.tolist() == COLS and exp.read_forms(MONTH).empty
    for raw in (b'', b'\xef\xbb\xbf\r\n'):
        path.write_bytes(raw)
        assert exp.read_forms(MONTH).empty
        main(exp, MONTH)
        assert sheet('凭证草稿').columns.tolist() == '记账日期 凭证号 摘要 科目 借方金额 贷方金额 依据'.split()
        main(expense, MONTH)


def test_bad_photo():
    bank(('2026-12-03', '云小舟', 113, ''), ('2026-12-04', '田小星', 60, '报销'))
    forms(form(1, '云小舟', 100), form(1, '云小舟', 13, state='明细加总 113.0 ≠ 合计小写 193.0'),
          form(2, '田小星', 60, pages=0))
    with patch.object(exp, 'load_invoices', return_value=[bill(1)]):
        r = exp.build(MONTH)
        assert list(r['confirmed']) == [2] and len(r['vouchers']) == 1 and len(r['left']) == 1
        assert not r['unpaid']
        log = main(exp, MONTH)
    why = '照片认得不准：明细加总 113.00，合计 193.00，请看原图'
    assert sum(why in m[-1] for m in r['missing']) == 1
    assert any(s.startswith('!! ') and why in s and '云小舟' in s for s in log.splitlines())
    assert sheet('缺的资料').iloc[0]['说明'] == why
    assert '云小舟（照片' not in main(expense, MONTH)
    reply = {'日期': '2026-12-04', '经办人': '田小星', '合计小写': 60, '合计大写': '陆拾元整',
             '明细': [{'报销金额': 60, '费用类别': '办公费', '用途说明': '纸巾'}]}
    with patch.object(vision, 'ask', side_effect=[OSError('坏照片'), reply]):
        vision.extract('假模型', MONTH)
    r = exp.build(MONTH)
    assert list(r['confirmed']) == [2] and any('报销1.jpg' == m[0] for m in r['missing'])


def test_unpaid():
    bank(('2026-12-31', '别小宁', 150, ''))
    forms(form('甲', '乔小鱼', 100), form('甲', '乔小鱼', 50))
    with patch.object(exp, 'load_invoices', return_value=[bill(1, 150, amount=137)]):
        r = exp.build(MONTH)
        assert not r['vouchers'] and not r['confirmed']
        u, = r['unpaid']
        assert (u['party'], u['amount'], u['photos'], u['date'], len(u['rows'])) == ('乔小鱼', 150, ['报销甲.jpg'], '2026-12-01', 2)
        assert '!! ' in main(exp, MONTH)
    assert sheet('还没付款的报销单')[['付款对象', '金额']].values.tolist() == [['乔小鱼', 150]]
    assert sheet('凭证草稿').empty and sheet('单据对发票').empty
    assert pd.read_csv(parsed / f'发票使用_{MONTH}.csv').empty
    assert pd.read_csv(parsed / f'费用付款_{MONTH}.csv').columns.tolist() == ['bid', 'summary']


def test_names():
    day = '2026-12-04'
    cases = [('苏小芸', '苏小云', '转账'), ('苏南青', '苏小云', '转账'), ('苏云', '苏小云', '转账'),
             ('苏小芸', '苏小云', '实时缴税'), ('苏小芸', '苏小云', '公积金'), ('苏小芸', '苏小云', '代发工资'),
             ('苏小芸', '苏小云', '手续费'), ('甲公司', '乙公司', '转账'), ('虚构甲公司', '虚构甲公司', '转账')]
    bank(*[(day, b, k, '', kind) for k, (_, b, kind) in enumerate(cases, 1)])
    forms(*[form(k, a, k, pages=0) for k, (a, _, _) in enumerate(cases, 1)])
    r = exp.build(MONTH)
    assert set(r['confirmed']) == {1, 9} and len(r['unpaid']) == 7


def test_payments():
    a, b = '林小松', '田小禾'
    day = '2026-12-'
    bank((day+'05', a, 200, ''), (day+'05', b, 100, ''), (day+'06', b, 200, ''),
         (day+'26', a, 200, ''), (day+'26', b, 100, ''), (day+'30', '杨小青', 51.01, ''), (day+'09', '杨小青', 51.01, ''))
    forms(form(1, a, 80, day+'02'), form(2, a, 120, day+'03'), form(3, a, 200, day+'25'),
          form(4, b, 300, day+'02'), form(5, b, 100, day+'25'), form(6, '杨小青', 51.01, day+'08'))
    r = exp.build(MONTH)
    assert {v['src']: v['bids'] for v in r['vouchers']} == {
        '报销1.jpg、报销2.jpg': [1], '报销3.jpg': [4], '报销4.jpg': [2, 3], '报销5.jpg': [5], '报销6.jpg': [7]}
    v = next(v for v in r['vouchers'] if v['bids'] == [7])
    assert '看一眼' in v['docs'][0]['why'] and '看一眼' in v['rows'][0][-1]


def test_duplicate_guard():
    firm = '虚构物业乙样本有限公司'
    bank(('2026-12-05', firm, 113, '房租'), ('2026-12-06', '林小夏', 113, '报销'))
    forms(form(1, '林小夏', 113, pages=0))
    with patch.object(exp, 'load_invoices', return_value=[bill(1, seller=firm)]):
        r = exp.build(MONTH)
        assert [v['bids'] for v in r['vouchers']] == [[1], [2]]
        assert pd.read_csv(parsed / f'发票使用_{MONTH}.csv', dtype=str).values.tolist() == [[MONTH, bill(1)['number'], '费-01']]
    forms(form(1, '林小夏', 113, pages=0), form(2, '林小夏', 113, pages=0))
    duplicate = [{'photos': [f'报销{k}.jpg'], 'bids': [2]} for k in (1, 2)]
    with patch.object(exp, 'match_payments', return_value=duplicate):
        try:
            exp.build(MONTH)
        except ValueError as error:
            assert '重复' in str(error) and '流水 2' in str(error)
        else:
            raise AssertionError('重复流水没有拦住')


def test_months():
    bank(('2026-12-04', '花小果', 113, ''), ('2027-01-06', '林小雨', 346, ''),
         ('2027-01-08', '徐小星', 113, ''), ('2027-02-06', '林小雨', 120, ''), ('2027-02-07', '夏小秋', 88, ''))
    forms(form(1, '花小果', 113), form(2, '林小雨', 226, '2026-12-31'), form(5, '夏小秋', 88, pages=0))
    forms(form(3, '林小雨', 120, '2027-01-02', 0), form(4, '徐小星', 113, '2027-01-04'), m=JAN)
    data = {MONTH: [bill(1), bill(2, 226, amount=200, tax=26)], JAN: [bill(1)]}
    with patch.object(exp, 'load_invoices', side_effect=lambda m: data.get(m, [])):
        first = exp.build(MONTH)
        assert len(first['vouchers']) == 1
        usage = parsed / f'发票使用_{MONTH}.csv'
        original = usage.read_bytes()
        exp.build(MONTH)
        assert original == usage.read_bytes()
        assert pd.read_csv(usage, dtype=str).values.tolist() == [[MONTH, bill(1)['number'], '费-01']]
        r = exp.build(JAN)
        assert any('12月已经用过' in m[-1] for m in r['missing'])
        assert [(v['bids'], [x for ac, x, _ in v['lines'] if ac == exp.TAX]) for v in r['vouchers']] == [([2], [26]), ([3], [])]
        assert pd.read_csv(parsed / f'发票使用_{JAN}.csv', dtype=str)['发票号'].tolist() == [bill(2)['number']]
        assert list(exp.build(FEB)['confirmed']) == [5]
        data[MONTH] = []
        exp.build(MONTH)
        assert pd.read_csv(usage).empty


def test_tax():
    invoices = [bill(1, buyer='虚构丙公司'), bill(2, 226, amount=200, tax=26, ok=False),
                bill(3, 339, amount=300, tax=None), bill(4, 452, amount=400, tax=52),
                bill(5, 565, amount=500, tax=65), bill(6, 77, amount=77, tax=0, kind='火车票', buyer='', type='交通')]
    amounts = [113, 226, 339, 400, 565, 77]
    bank(*[('2026-12-03', f'姓名{k}', a, '报销') for k, a in enumerate(amounts)])
    rows = [form(k, f'姓名{k}', a, pages=0 if k == 4 else 1) for k, a in enumerate(amounts)]
    rows[-1][4] = '差旅'
    forms(*rows)
    with patch.object(exp, 'load_invoices', return_value=invoices):
        r = exp.build(MONTH)
        log = main(exp, MONTH)
    assert not any(ac == exp.TAX for v in r['vouchers'] for ac, _, _ in v['lines'])
    assert '发票抬头不是我们公司' in log and log.count('专票税额') == 2
    assert [d['number'] for v in r['vouchers'] for d in v['docs'] if 'number' in d] == [bill(4)['number'], bill(6)['number']]
    why = r['vouchers'][3]['rows'][0][-1]
    assert '看一眼' in why and '52.00' in why and why in log


def test_tax_excel():
    path = home / 'data/raw' / MONTH / '进项发票.xlsx'
    pd.DataFrame([[bill(i)['number'], '2026-12-06', '增值税专用发票', SELLER, buyer, '纸巾', 113, tax]
                  for i, (buyer, tax) in enumerate([(OWN, 13), ('虚构丙公司', 13), (OWN, '无法读取')])],
                 columns='发票号码 入账时间 发票种类 销方名称 购方名称 货物、应税劳务及服务 价税合计 有效税额'.split()
                 ).to_excel(path, index=False, startrow=1)
    assert expense.load_invoices(MONTH) == [(SELLER, '纸巾', 113, 13)]
    log = main(expense, MONTH)
    assert '发票抬头不是我们公司' in log and '专票有效税额' in log


def test_departments():
    history([('示例甲部', 500), ('示例乙仓', 800)])
    t = {'period': MONTH, 'rows': [('示例甲部', 500, 250, 750)] * 2, 'total': (1000, 500, 1500)}
    assert '重复' in ''.join(social.check(t, MONTH))
    t['rows'][1] = ('示例丙部', 500, 250, 750)
    problems = ''.join(social.check_last(t, MONTH))
    assert '多了示例丙部' in problems and '少了示例乙仓' in problems


def test_social():
    office = '虚构税务局'
    bank(('2026-12-20', office, 3000, '社保', '实时缴税'), ('2026-12-22', office, 110.88, '补缴', '实时缴税'),
         ('2026-12-23', office, 68, '工伤', '实时缴税'), ('2026-12-24', '虚构住房公积金中心', 99, '公积金'))
    forms(form(1, '李小林', 3000), form(2, '虚构住房公积金中心', 99))
    history([('示例甲部', 500), ('示例乙仓', 800), ('示例丙部', 700)])
    info = [('示例甲部', 500, 250), ('示例丙部', 800, 400), ('示例丙部', 700, 350)]
    path = home / 'data/raw' / MONTH / '社保表.xlsx'
    def recognize():
        pd.DataFrame([['费款所属期', MONTH]] + [[d, x, y, x+y] for d, x, y in info] +
                     [['总计', 2000, 1000, 3000]]).to_excel(path, header=False, index=False)
        return main(social, MONTH, '--no-vision')
    assert '重复' in recognize()
    assert '社保' not in [v['party'] for v in exp.build(MONTH)['vouchers']]
    info[1] = ('示例乙仓', 800, 400)
    log = recognize()
    assert '!! ' in log and '另外还扣了 110.88 元，汇总表里没有' in log and '68.00' not in log
    r = exp.build(MONTH)
    assert [(v['party'], v['bids']) for v in r['vouchers']] == [('社保', [1]), ('公积金', [4])]
    assert len(r['unpaid']) == 2 and '110.88' in str(r['vouchers'][0]['notes'])


def test_delivery():
    bank(('2026-12-08', SELLER, 100, '货款'))
    f = home / 'data/raw' / MONTH / '送货单.pdf'
    f.touch()
    data = b'x' * 60000
    doc = SimpleNamespace(pages=[SimpleNamespace(images=[]), SimpleNamespace(images=[SimpleNamespace(data=data)])])
    reply = {'供应商': SELLER, '日期': '2026-12-02', '合计': 100, '明细': [
        {'数量': 10, '单价': 10, '金额': 100}, {'名称': '纸巾', '数量': 5, '单价': 10, '金额': ''}]}
    with patch.object(delivery, 'PdfReader', return_value=doc), patch.object(delivery, 'ensure_ollama'), \
            patch.object(delivery, 'ask', return_value=reply):
        assert delivery.pdf_images(f) == [data]
        log = main(delivery, MONTH)
    slip = pd.read_csv(delivery.TABLE).iloc[0]
    assert slip['页'] == 2 and '纸巾' in slip['自检'] and '金额' in slip['自检'] and '!! ' in log
    reply['明细'][1]['金额'] = 0
    assert delivery.check(reply)
    reply['明细'].pop()
    assert not delivery.check(reply)


def test_normal():
    bank(('2026-12-03', '谷小林', 113, ''), ('2026-12-04', '谷小林', -113, '', '冲正'),
         ('2026-12-05', '谷小林', 113, ''), ('2026-12-07', '杭小云', 200, ''),
         ('2026-12-08', '罗小花', 60.01, ''), ('2026-12-09', '罗小花', 119.99, ''))
    forms(form(1, '谷小林', 113), form(2, '杭小云', 150, pages=0), form(3, '杭小云', 50, pages=0), form(4, '罗小花', 180, pages=0))
    with patch.object(exp, 'load_invoices', return_value=[bill(1)]):
        r = exp.build(MONTH)
        log = main(exp, MONTH)
    assert '!! ' not in log and not any('看一眼' in str(v) for v in r['vouchers'])
    assert [v['bids'] for v in r['vouchers']] == [[3], [4], [5, 6]]
    v = r['vouchers'][0]
    assert v['summary'] == '报销员工各项费用' and v['no'] == '费-01'
    assert v['lines'] == [('56029102 管理费用-办公费', 100, 0), (exp.TAX, 13, 0), (exp.BANK, 0, 113)]
    assert v['rows'] == [['报销1.jpg', '谷小林', '办公费', '纸巾', 113, '56029102 管理费用-办公费',
                          SELLER + ' 113.00（专票）', 13, '金额相等']]
    assert pd.read_csv(parsed / f'费用付款_{MONTH}.csv').values.tolist() == [[i, v['summary']] for i in [3, 4, 5, 6]]


if __name__ == '__main__':
    with tempfile.TemporaryDirectory(dir=ROOT) as folder:
        temp = Path(folder)
        shutil.copytree(ROOT / 'src', temp / 'src', ignore=shutil.ignore_patterns('__pycache__'))
        sys.path.insert(0, str(temp / 'src'))
        import pandas as pd
        import common, delivery_ocr as delivery, expense, expense_vouchers as exp, social, vision_ocr as vision
        failures = []
        for name, test in list(globals().items()):
            if name.startswith('test_'):
                setup(name)
                try:
                    with contextlib.redirect_stdout(io.StringIO()), patch('urllib.request.OpenerDirector.open', side_effect=AssertionError):
                        test()
                except Exception:
                    import traceback
                    traceback.print_exc()
                    failures.append(name)
        assert not failures, failures
    print('OK')
