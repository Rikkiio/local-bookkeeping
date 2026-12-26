"""按批次收社保表，随后用费用草稿核对分摊。"""
import os
import sys
from unittest.mock import patch

sys.dont_write_bytecode = True
import pandas as pd
from PIL import Image
import test_f3_expenses as fx
from test_f3_expenses import MONTH, bank, main
from test_r3_expenses import run


def setup():
    bank((MONTH+'-21', '样本支库', 3000, '社保', '实时缴税'))
    raw = fx.home/'data/raw'
    batches = [MONTH, '更正', '补件']
    for folder in batches[1:]:
        (raw/folder/'附件').mkdir(parents=True)
    pd.DataFrame([(MONTH, f) for f in batches], columns=['月　份', '目 录']).to_csv(
        raw/'批次月份.csv', index=False)
    return (raw/MONTH/'12月社保.xlsx', raw/'更正/附件/12月社保更正版.xlsx',
            raw/'补件/附件/A社保.xlsx', fx.parsed/f'社保汇总_{MONTH}.csv')


def write(path, change=0, personal=0, reverse=False):
    rows = [['　示例甲部 ', '７５０' if not change and not personal else 750+change+personal, 250+personal, 500+change],
            ['示例乙仓', 1050, 350, 700], ['示例丙部', 1200-change-personal, 400-personal, 800-change]]
    data = [['费款所属期', MONTH], ['部 门', '合　计', '个人部分', '单位\n部分'],
            *(rows[::-1] if reverse else rows), ['总计', '3,000.00', 1000, '２，０００']]
    pd.DataFrame(data).to_excel(path, header=False, index=False)


def test_correction():
    old, new, last, csv = setup()
    write(old)
    assert '!! ' not in main(fx.social, MONTH, '--no-vision')
    raw = csv.read_bytes()
    assert '!! ' not in main(fx.social, MONTH, '--no-vision') and csv.read_bytes() == raw
    write(new, 100)
    os.utime(new, (100, 100))   # 压缩包内的文件时间可能早于旧表
    log = main(fx.social, MONTH, '--no-vision')
    warning, = [s for s in log.splitlines() if s.startswith('!! ')]
    assert all(s in warning for s in (fx.OWN, MONTH, old.name, new.name, '示例甲部', '示例丙部',
                                      '500.00', '600.00', '800.00', '700.00', '核对')), warning
    d = pd.read_csv(csv)
    assert d['单位部分'].tolist() == [600, 700, 700] and set(d['来源']) == {new.name}
    assert set(d['原件指纹']) == {fx.social.fingerprint(new)}
    v, = ev.build(MONTH)['vouchers']
    assert [a for _, a, _ in v['lines'][:3]] == [600, 700, 700]
    assert [x['path'] for x in v['docs']] == [str(new)]
    write(last, 100, .01)
    log = main(fx.social, MONTH, '--no-vision')
    assert '个人部分' in log and '250.01' in log and last.name in log
    assert pd.read_csv(csv)['来源'].tolist() == [last.name]*3


def test_multiple_and_bad():
    old, new, last, csv = setup()
    write(old)
    write(new, 100)
    write(last, 110)
    assert '!! ' in main(fx.social, MONTH)
    assert pd.read_csv(csv)['单位部分'].tolist() == [610, 700, 690]
    pd.DataFrame([['费款所属期', MONTH], ['部门','单位部分','个人部分','合计'],
                  ['示例甲部', 500, '坏数字', 750]]).to_excel(last, index=False, header=False)
    log = main(fx.social, MONTH, '--no-vision')
    assert all(k in log for k in [last.name, '第3行', '个人部分列'])
    assert pd.read_csv(csv)['单位部分'].tolist() == [600, 700, 700]


def test_same_and_manual():
    old, new, last, csv = setup()
    write(old)
    write(new, reverse=True)
    assert '!! ' not in main(fx.social, MONTH, '--no-vision')
    assert pd.read_csv(csv)['部门'].tolist() == ['示例甲部','示例乙仓','示例丙部']
    d = pd.read_csv(csv)
    d['来源'] = '手工'
    d.to_csv(csv, index=False)
    write(last, 100)
    raw = csv.read_bytes()
    assert '!! ' not in main(fx.social, MONTH, '--no-vision') and csv.read_bytes() == raw


def test_picture_and_sheet():
    old, new, last, csv = setup()
    image = old.with_suffix('.png')
    Image.new('L', (40, 20)).save(image)
    t = dict(period=MONTH, rows=[('示例甲部',500,250,750),('示例乙仓',700,350,1050),('示例丙部',800,400,1200)],
             total=(2000,1000,3000))
    with patch.object(fx.social, 'ensure_ollama'), patch.object(
            fx.social, 'read_image', side_effect=[dict(t, rows=[]), t, t, t]) as ask:
        assert '!! ' not in main(fx.social, MONTH)
        write(new, 100)
        assert '示例甲部' in main(fx.social, MONTH, '--no-vision') and ask.call_count == 2
        assert pd.read_csv(csv)['单位部分'].tolist() == [600, 700, 700]
        Image.new('L', (40, 30)).save(last.with_suffix('.png'))
        assert '--no-vision' in main(fx.social, MONTH, '--no-vision') and ask.call_count == 2
        assert '示例甲部' in main(fx.social, MONTH)
        assert pd.read_csv(csv)['单位部分'].tolist() == [500, 700, 800]


if __name__ == '__main__':
    run(globals())
