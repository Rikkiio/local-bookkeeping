"""合成照片、表格和扫描页，模型不联网。"""
import base64
import contextlib
import io
import sys
from types import SimpleNamespace
from unittest.mock import patch

sys.dont_write_bytecode = True
import pandas as pd
from PIL import Image, ImageDraw
import test_f3_expenses as fx
from test_f3_expenses import MONTH, main, bank, history, form
from test_r3_expenses import run, PERSON, DAY


def test_photo_files():
    folder = fx.home/'data/raw'/MONTH
    for name in ['支付证明材料/a.JPG', '支付证明单.jpg', '报销单/b.bmp', '出差报销.png', '其他.jpg']:
        path = folder/name
        path.parent.mkdir(exist_ok=True)
        path.touch()
    bank((DAY, PERSON, 113, '体检'))
    response = dict(收款单位名称='　 ', 经办人=' '+PERSON+'　', 日期=DAY,
                    明细=[dict(费用类别=' 办公费', 用途说明='纸巾　', 报销金额='１１３．００')],
                    合计小写=113, 合计大写='壹佰壹拾叁元整', 报销附件张数=1)
    with patch.object(fx.vision, 'ask', return_value=response):
        fx.vision.extract('mock', MONTH)
    f = ev.read_forms(MONTH)
    assert set(f['照片']) == set(ev.form_paths(MONTH)) == {'a.JPG', '支付证明单.jpg', 'b.bmp', '出差报销.png'}
    assert set(f['付款对象']) == {PERSON} and set(f['用途说明']) == {'纸巾'}
    assert not ev.build(MONTH)['confirmed']
    bank((DAY, PERSON, 113, '报销'))
    assert ev.match_payments(f.iloc[:1], ev.net_payments(MONTH))[0]['bids'] == [1]


def test_social():
    prev = [('示例甲部', 3000), ('示例乙仓', 8100), ('示例丙部', 6200)]
    history(prev)
    bank((DAY, '虚构税务局', 25950, '增值税', '实时缴税'), (DAY, '虚构税务局', 25950, '社保', '实时缴税'))
    s = fx.social
    rows = [('示例甲部',3000,1500), ('示例丙部',8100,4050), ('示例乙仓',6200,3100)]
    csv = fx.parsed/f'社保汇总_{MONTH}.csv'
    pd.DataFrame([(*r, '手工', '通过') for r in rows], columns=s.SAVED).to_csv(csv, index=False)
    why = '示例乙仓和示例丙部可能认反了，请看原图'
    assert why in main(s, MONTH, '--no-vision')
    assert why in str(ev.build(MONTH)['missing']) and not ev.build(MONTH)['confirmed']
    assert why in str(s.check_last({'rows': [('示例甲部',3000),('示例乙仓',6500),('示例丙部',7800)]}, MONTH))
    assert not s.check_last({'rows': [('示例甲部',3000),('示例乙仓',7800),('示例丙部',6500)]}, MONTH)
    history([('示例甲部',7100),('示例乙仓',8100),('示例丙部',6200)])
    assert not s.check_last({'rows': [('示例甲部',8100),('示例乙仓',7100),('示例丙部',6200)]}, MONTH)
    assert s.match_bank(25950, ev.net_payments(MONTH)) == [2]


def test_headers():
    folder = fx.home/'data/raw'/MONTH
    bank((DAY, '虚构税务局', 1500, '社保', '实时缴税'))
    head = ['备 注', ' 个　人\n部分', '部 门', '合 计', '单位部分　']
    data = [['说明'], ['费款所属期', MONTH], *([[]]*7), head,
            ['其他', ' ５００ ', ' 示例甲部　', '１，５００．００', '1,000.00'], ['',500,'总计',1500,1000]]
    def save(name, rows):
        pd.DataFrame(rows).to_excel(folder/name, index=False, header=False)
    save('社保0.xlsx', data[:9]+[head[:-1]]+data[10:])
    save('社保1.xlsx', data[:9]+[head+['单位　部分']]+data[10:])
    save('社保2.xlsx', data[:10]+[['', '读不清', '示例甲部', 1500, 1000]])
    save('社保3.xlsx', data)
    log = main(fx.social, MONTH, '--no-vision')
    for key in ['社保0.xlsx', '缺少单位部分', '社保1.xlsx', '单位部分列重名', '社保2.xlsx', '第11行', '个人部分列']:
        assert key in log, log
    assert '!! ' not in main(fx.social, MONTH, '--no-vision')
    assert ev.build(MONTH)['confirmed'] == {1:'12月份社保'}
    head = '购方名称|销方名称|发票种类|入账时间|发票号码|价税合计|有效　税额|货物、应税劳务及服务'.split('|')
    save('进项发票1.xlsx', [head[:-1]])
    save('进项发票2.xlsx', [['样本'], [], head, [fx.OWN, ' '+fx.SELLER+' ', '专用发票', DAY, '002', '１，１３０．００', '１３０',' 纸巾 ']])
    problems = []
    assert fx.expense.load_invoices(MONTH, problems) == [(fx.SELLER,'纸巾',1130,130)]
    assert len(problems) == 1
    path = fx.parsed/f'报销单_{MONTH}_本地模型识别.csv'
    pd.DataFrame([form(1, PERSON, '１，１３０．００')], columns=fx.COLS).iloc[:,::-1].rename(
        columns={'金额':' 金\n额　'}).to_csv(path, index=False)
    assert ev.read_forms(MONTH)['金额'].tolist() == [1130]
    path.write_text('标题\n' + ','.join(fx.COLS) + ',金　额\n', encoding='utf8')
    with contextlib.redirect_stdout(io.StringIO()) as buf:
        assert ev.read_forms(MONTH).empty
    assert path.name in buf.getvalue() and '金额列重名' in buf.getvalue()
    assert fx.vision.num('-') is None


def scan(double=False, two_titles=False):
    pic = Image.new('RGB', (1080, 580), 'white')
    pen = ImageDraw.Draw(pic)
    for x, right in ([(24,512),(568,1056)] if double else [(24,1056)]):
        for y in range(150,520,50):
            pen.line((x,y,right,y), fill='black', width=2)
        pen.rectangle((x,150,right,500), outline='black', width=3)
    for x in ([260,800] if two_titles else [] if double else [540]):
        pen.rectangle((x-86,30,x+86,70), fill='black')
    buf = io.BytesIO()
    pic.save(buf, 'PNG')
    return buf.getvalue()


def test_delivery():
    bank((DAY, fx.SELLER, 100, '货款'))
    d = fx.delivery
    f = fx.home/'data/raw'/MONTH/'送货单.pdf'
    f.touch()
    small = scan()
    assert len(small) < 50000
    docs = SimpleNamespace(pages=[SimpleNamespace(images=[SimpleNamespace(data=small)]), SimpleNamespace(images=[])])
    good = dict(供应商=fx.SELLER, 日期=DAY, 合计=100, 明细=[dict(名称='样品', 数量=4, 单价=25, 金额=100)])
    with patch.object(d, 'PdfReader', return_value=docs), patch.object(d, 'ensure_ollama'), patch.object(d, 'ask', return_value=good):
        assert d.pdf_images(f) == [small]
        log = main(d, MONTH)
    rows = pd.read_csv(d.TABLE)
    assert rows['页'].tolist() == [1,2] and rows.iloc[0]['自检'] == '通过'
    assert '!! 送货单.pdf 第2页' in log and rows.iloc[1]['自检'] != '通过'
    docs.pages.append(SimpleNamespace(images=[SimpleNamespace(data=small)]))
    with patch.object(d, 'PdfReader', return_value=docs), patch.object(d, 'ensure_ollama'), patch.object(d, 'ask', return_value=good) as ask:
        main(d, MONTH)
        assert ask.call_count == 1
    assert pd.read_csv(d.TABLE)['页'].tolist() == [1,2,3]
    bank((DAY, '虚构乙另一个商店', 100, '货款'), (DAY, fx.SELLER, 100, '货款'))
    assert fx.SELLER in d.bank_match(fx.SELLER,100,set())
    bank((DAY, fx.SELLER, 100, '货款'), (DAY, fx.SELLER, 100, '货款'))
    assert '另有流水' in d.bank_match(fx.SELLER,100,set())
    for col in ['单价','数量']:
        bad = dict(good, 明细=[dict(good['明细'][0], **{col:'-'})])
        why = ''.join(d.check(bad))
        assert col in why and '第1行' in why and '这一行没法核对乘法' in why
    assert not d.check(dict(单据类型='出库单', 明细=[dict(数量=3, 名称='纸巾')]))
    assert not d.check(good)


def test_crop():
    d = fx.delivery
    def width(data, whole=False):
        with Image.open(io.BytesIO(base64.b64decode(d.encode(data, whole=whole)))) as pic:
            return pic.width
    assert width(scan()) == 1080
    assert width(scan(two_titles=True)) == 540
    double = scan(double=True)
    assert 530 <= width(double) <= 550 and width(double, True) == 1080
    good = dict(供应商=fx.SELLER, 日期=DAY, 合计=100, 明细=[dict(数量=4, 单价=25, 金额=100)])
    with patch.object(d, 'ask', side_effect=[dict(明细=[dict(名称='纸巾')]), good]) as ask:
        doc, issues = d._recognize('mock', double)
        assert not issues and doc['合计'] == 100 and ask.call_args.kwargs['whole']


if __name__ == '__main__':
    run(globals())
