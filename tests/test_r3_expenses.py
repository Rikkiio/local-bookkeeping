"""只在临时账套中测试，沿用首轮的虚构账单和工作表读取工具。"""
import contextlib
import io
import shutil
import sys
import tempfile
from pathlib import Path
from unittest.mock import patch

sys.dont_write_bytecode = True
import pandas as pd
import xlsxwriter
import test_f3_expenses as fx
from test_f3_expenses import MONTH, bank, bill, form, forms, main, sheet

DAY = MONTH + '-06'
PERSON = '叶例青'
FIRM = '虚构海叶样本服务有限公司'


def row(i, amount, desc, cat='办公费', who=PERSON, pages=1):
    r = form(i, who, amount, pages=pages)
    r[4:6] = [cat, desc]
    return r


def build(*invoices):
    with patch.object(ev, 'load_invoices', return_value=invoices):
        return ev.build(MONTH)


def payments(doc, *rows):
    pay = pd.DataFrame(rows, columns=['cp_norm', 'amount', 'purpose'], index=range(1, len(rows)+1))
    pay['date'] = pd.Timestamp(DAY)
    return ev.match_payments(pd.DataFrame([doc], columns=fx.COLS), pay)[0]['bids']


def test_bank():
    purposes = ['工资', '流动周转款', '借款', '采购', '保证金', '货款', '押金', '代收', '报销']
    bank(*[(DAY, PERSON, 113, word) for word in purposes])
    forms(form(1, PERSON, 113))
    r = build(bill(1))
    assert list(r['confirmed']) == [9] and r['vouchers'][0]['rows'][0][7] == 13
    assert not payments(form(1, PERSON, 113), (PERSON,-113,'工资'), ('叶例明',-113,'借款'))
    assert not payments(form(1, PERSON, 113, MONTH+'-09'), (PERSON,-113,'报销'))
    assert payments(form(1, PERSON, 113, MONTH+'-08'), (PERSON,-113,'报销')) == [1]
    assert not payments(form(1, PERSON, 113), (PERSON,-56,'报销'), (PERSON,-57,'货款'))
    bank((DAY, PERSON, 113, '报销'), (DAY, PERSON, 113, '报销'))
    v, = build(bill(1))['vouchers']
    assert '另有流水' in v['rows'][0][-1] and v['rows'][0][7] is None


def test_proxy():
    other = '谷例松'
    bank((DAY, other, 90, '代叶例青收报销款'), (DAY, PERSON, 90, '代谷例松收报销款'))
    forms(row(1, 90, '出差，由谷例松代收'), row(2, 90, '出差，由叶例青代收', who=other))
    assert {v['src']:v['bids'] for v in build()['vouchers']} == {'报销1.jpg':[1], '报销2.jpg':[2]}
    bank((DAY, PERSON, 90, '报销'), (DAY, other, 90, '报销'))
    assert payments(row(1, 90, '纸巾，由谷例松代领'), (PERSON,-90,'报销'), (other,-90,'报销')) == [2]
    forms(row(1, 90, '代付纸巾'))
    r = build()
    assert not r['confirmed'] and '看一眼' in str(r['missing'])
    assert payments(row(1, 90, '出差'), (other,-90,'代叶例青领报销款')) == [1]
    assert payments(row(1, 90, '出差'), (PERSON,-90,'示例丙部报销'), (PERSON,-90,'示例甲部报销')) == [2]


def test_match():
    paper = bill(1)
    wood = bill(2, kind='普票', items='木制品', seller='虚构白林样本木业有限公司', tax=3, amount=110)
    for desc in ('票号'+paper['number'], paper['seller'], '资料室纸巾'):
        items = [dict(cat=cat, desc=text, ph='样本.jpg', co='', pages=2, cents=11300, date=pd.Timestamp(DAY), inv=[])
                 for cat, text in [('物料','收货耗材'),('办公费',desc)]]
        assert not ev.assign_invoices(items, [paper, wood])
        assert [it['inv'][0][0] for it in items] == [1,0] and not any(it.get('stop_tax') for it in items)
    bank((DAY, PERSON, 113, '报销'))
    forms(form(1, PERSON, 113))
    for change in [dict(kind='普票'), dict(tax=6, amount=107)]:
        second = bill(2, **change)
        with patch.object(ev, 'load_invoices', return_value=[second, paper]):
            log = main(ev, MONTH)
        result = sheet('单据对发票').iloc[0]
        assert result['可抵扣税额'] == '' and '看一眼' in result['怎么对上的']
        assert all(no in log and no in result['怎么对上的'] for no in [paper['number'], second['number']])
        assert '!! ' in log and len(sheet('没用上的发票')) == 1
    forms(form(1, PERSON, 113), form(2, '苗例秋', 113))
    bank((DAY, PERSON, 113, '报销'), (DAY, '苗例秋', 113, '报销'))
    assert all(v['rows'][0][7] is None for v in build(paper, bill(2, kind='普票'))['vouchers'])
    bank((DAY, FIRM, 113, '报销'))
    forms(form(1, FIRM, 113))
    r = build(bill(1, seller=FIRM), bill(2, seller=FIRM, kind='普票'))
    assert len(r['left']) == 1 and len(r['vouchers'][0]['docs']) == 2
    assert r['vouchers'][0]['rows'][0][7] is None


def test_competing_lines():
    items = [dict(cat=cat, desc='其他', ph=cat, co='', pages=1, cents=11300, date=pd.Timestamp(DAY), inv=[])
             for cat in ['招待', '物料']]
    ev.assign_invoices(items, [bill(1, items='商品')])
    assert all(it['stop_tax'] and '不同科目' in str(it['warnings']) for it in items)
    assert sum(len(it['inv']) for it in items) == 1


def test_split():
    invoices = [(FIRM, '纸巾', 113, 13), (fx.SELLER, '抽纸', 113, 6)]
    with contextlib.redirect_stdout(io.StringIO()) as log:
        assert not fx.expense.match_invoices([('办公费','纸巾',113)], invoices)
    assert '看一眼' in log.getvalue()
    assert fx.expense.match_invoices([('办公费',fx.SELLER+'纸巾',113)], invoices) == {0:6}
    assert fx.expense.split([('办公费','纸巾',113)], invoices[:1], no_attachments={0}) == [('56029102','管理费用-办公费',113)]


def test_swap():
    bank((DAY, PERSON, 452, '报销'))
    forms(row(1, 339, '资料室纸巾'), row(1, 113, '仓库卡板', '物料'))
    a, b = bill(1), bill(2, total=339, amount=300, tax=39, items='木制品', text='*木制品*卡板')
    with patch.object(ev, 'load_invoices', return_value=[a, b]):
        log = main(ev, MONTH)
    assert '!! ' in log and '这两行金额可能认反了' in log
    assert all('看一眼' in x for x in sheet('单据对发票')['怎么对上的'])
    assert ev.TAX not in list(sheet('凭证草稿')['科目'])
    forms(row(1, 113, '护栏', '物料'), row(1, 339, '收货印章', '耗材'))
    a.update(items='金属制品')
    b.update(items='商行', text='')
    assert '看一眼' not in str(build(a, b)['vouchers'])


def test_account():
    forms(row(1, 113, '', '服务费', FIRM))
    bank((DAY, FIRM, 113, '仓储托管服务费'))
    inv = bill(1, seller=FIRM, items='服务')
    v, = build(inv)['vouchers']
    assert v['summary'] == '支付外包服务费' and v['rows'][0][5].startswith('56019004')
    assert '银行用途' in v['rows'][0][-1] and '看一眼' in v['docs'][0]['why']
    bank((DAY, FIRM, 113, '报销'))
    inv.update(text='*服务*仓储托管服务费')
    assert '发票商品' in build(inv)['vouchers'][0]['rows'][0][-1]
    inv.update(text='')
    v, = build(inv)['vouchers']
    assert '默认' in v['rows'][0][-1] and v['rows'][0][5].startswith('56019003')
    bank((DAY, FIRM, 113, '外包费'))
    forms(row(1, 113, '配送费', '运输', FIRM))
    v, = build(inv)['vouchers']
    assert '看一眼' in v['rows'][0][-1] and v['rows'][0][5].startswith('56019002')      # 单据自己写明了是配送费，按单据记，只提醒


def test_zero():
    bank((DAY, PERSON, 113, '报销'))
    forms(form(1, PERSON, 113, pages=0))
    v, = build(bill(1))['vouchers']
    assert '单子上写附件 0 张，可是有一张金额正好的专票' in v['rows'][0][-1]
    assert v['rows'][0][7] is None and len(v['docs']) == 1
    for inv in [bill(1, items='卡板'), bill(2, kind='普票')]:
        assert '看一眼' not in str(build(inv)['vouchers'])
    bank((DAY, PERSON, 113, '报销'), (DAY, '苗例秋', 113, '报销'))
    forms(form(1, PERSON, 113, pages=0), form(2, '苗例秋', 113))
    assert '看一眼' not in str(build(bill(3))['vouchers'])


def test_rent():
    co = '虚构物业乙样本物业有限公司'
    bank((DAY, co, 1163, '办公室租金'), (DAY, PERSON, 50, '报销'))
    forms(form(1, PERSON, 50, pages=0))
    a = bill(1, total=1050, amount=1000, tax=50, seller=co, kind='普票', items='房屋租赁')
    b = bill(2, seller=co, items='供电')
    v = next(v for v in build(a, b)['vouchers'] if v['party'] == co)
    assert [d for _,d,_ in v['lines']] == [1050, 100, 13, 0]
    bank((DAY, co, 1050, '办公室租金'))
    v, = build(a)['vouchers']
    assert v['lines'] == [('56029101 管理费用-房租',1050,0), (ev.BANK,0,1050)]
    r = build(bill(3, seller=co, total=1050, amount=950, tax=100, items='房屋租赁'), a)
    assert r['vouchers'][0]['rows'][0][7] == 0 and '候选发票' in r['vouchers'][0]['rows'][0][-1]
    assert len(r['left']) == 1
    bank((DAY, co, 1163, '办公室租金'), (DAY, PERSON, 50, '报销'))
    b.update(amount=99.99)
    with patch.object(ev, 'load_invoices', return_value=[a, b]):
        log = main(ev, MONTH)
    assert '借贷不平' in log and co in log and '!! ' in log
    assert list(sheet('凭证草稿')['凭证号']) == ['费-01','']
    assert sheet('凭证草稿').iloc[0]['借方金额'] == 50 and len(sheet('没用上的发票')) == 2
    assert pd.read_csv(fx.parsed/f'发票使用_{MONTH}.csv').empty


def test_normal():
    bank((DAY, PERSON, 113, '报销/报销'), (DAY, '苗例秋', 210, '示例乙仓物料报销'))
    forms(form(1, PERSON, 113), row(2, 210, '扎带', '物料', '苗例秋', 0))
    with patch.object(ev, 'load_invoices', return_value=[bill(1), bill(2)]):
        assert '!! ' not in main(ev, MONTH)
    assert sheet('单据对发票').values.tolist() == [
        ['报销1.jpg', PERSON, '办公费', '纸巾', 113, '56029102 管理费用-办公费', fx.SELLER+' 113.00（专票）', 13, '金额相等'],
        ['报销2.jpg', '苗例秋', '物料', '扎带', 210, '56019003 销售费用-低值易耗品', '', '', '']]
    assert pd.read_csv(fx.parsed/f'费用付款_{MONTH}.csv').columns.tolist() == ['bid','summary']


def run(tests):
    original = xlsxwriter.Workbook.__init__
    def in_memory(self, filename=None, options=None):
        original(self, filename, dict(options or {}, in_memory=True))

    with tempfile.TemporaryDirectory(dir=fx.ROOT) as tmp, patch.object(xlsxwriter.Workbook, '__init__', in_memory):
        fx.temp = Path(tmp)
        # common 按自身位置确定临时文件和数据目录。其余模块直接读待测代码。
        (fx.temp/'src').mkdir()
        shutil.copyfile(fx.ROOT/'src/common.py', fx.temp/'src/common.py')
        sys.path[:0] = [str(fx.temp/'src'), str(fx.ROOT/'src')]
        import common, delivery_ocr, expense, expense_vouchers, social, vision_ocr
        fx.common, fx.delivery, fx.expense, fx.exp, fx.social, fx.vision, fx.pd = (
            common, delivery_ocr, expense, expense_vouchers, social, vision_ocr, pd)
        tests['ev'] = expense_vouchers
        for name, fn in list(tests.items()):
            if name.startswith('test_'):
                if name not in ('test_competing_lines', 'test_split', 'test_crop'):
                    fx.setup(name)
                with patch('urllib.request.OpenerDirector.open', side_effect=AssertionError), contextlib.redirect_stdout(io.StringIO()):
                    fn()
    print('OK')


if __name__ == '__main__':
    run(globals())
