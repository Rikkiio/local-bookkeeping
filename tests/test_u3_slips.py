"""同名 PDF、改名副本、未带指纹的历史货单。"""
import hashlib
import io
import sys
from contextlib import redirect_stdout
from unittest.mock import patch

sys.dont_write_bytecode = True
import pandas as pd
from PIL import Image
import test_f3_expenses as fx
from test_f3_expenses import MONTH, JAN, FEB, bank, main
from test_r3_expenses import run


NAME = '送货单扫描.pdf'
OLD = ['文件', '页', '类型', '供应商', '日期', '合计', '自检']
MARK = '原件指纹'


def scan(month, shade, count=1, name=NAME):
    path = fx.home/'data/raw'/month/name
    pic = Image.new('RGB', (300, 400), (shade, 100, 100))
    pic.save(path, 'PDF', save_all=True, append_images=[pic]*(count-1))
    return path


def reply(month, seller, total):
    return dict(单据类型=' 送货单', 供应商=seller+'　', 日期=month+'-02', 合计=total,
                明细=[dict(数量=1, 单价=total, 金额=total)])


def read():
    return pd.read_csv(fx.delivery.TABLE, dtype=str, keep_default_na=False)


def test_two_months():
    d = fx.delivery
    a, b = '样本甲纸品', '样本乙文具'
    bank((MONTH+'-05', a, 113, '货款'), (JAN+'-05', b, 226, '货款'))
    first = scan(MONTH, 40)
    with patch.object(d, 'ensure_ollama'), patch.object(d, 'ask', side_effect=[
            reply(MONTH, a, 113), reply(JAN, b, 226), reply(JAN, b, 80)]) as ask:
        assert '!! ' not in main(d, MONTH)
        second = scan(JAN, 120, 2)
        assert '!! ' not in main(d, JAN)
        assert ask.call_count == 3
        records = read()
        assert list(records) == OLD+[MARK]
        assert records[OLD].values.tolist() == [
            [NAME, '1', '送货单', a, MONTH+'-02', '113.0', '通过'],
            [NAME, '1', '送货单', b, JAN+'-02', '226.0', '通过'],
            [NAME, '2', '送货单', b, JAN+'-02', '80.0', '通过']]
        assert records[MARK].tolist() == [hashlib.md5(p.read_bytes()).hexdigest() for p in [first, second, second]]
        assert d.slip_source(records.iloc[0], JAN) == str(first)
        assert d.slip_source(records.iloc[1].to_dict(), MONTH) == str(second)
        assert d.slip_source(next(records.iloc[2:].itertuples()), JAN) == str(second)
        copy = second.with_name('送货单副本.pdf')
        copy.write_bytes(second.read_bytes())
        for m in (MONTH, JAN):
            assert '!! ' not in main(d, m)
        assert ask.call_count == 3 and records.equals(read())
        renamed = fx.home/'data/raw'/FEB/'送货单重发.pdf'
        renamed.write_bytes(second.read_bytes())
        main(d, FEB)
        assert ask.call_count == 3 and d.slip_source(records.iloc[1], FEB) == str(renamed)
        first.write_bytes(second.read_bytes())
        with redirect_stdout(io.StringIO()) as log:
            assert not d.slip_source(records.iloc[0], JAN)
        assert '!! ' in log.getvalue() and NAME in log.getvalue() and a in log.getvalue()


def test_legacy():
    d = fx.delivery
    bank((JAN+'-03', '样本乙', 226, '货款'))
    old, new = scan(MONTH, 20), scan(JAN, 150)
    row = [NAME, '１', '送货单', '样本甲', MONTH+'-02', 113, '通过']
    pd.DataFrame([row], columns=OLD).iloc[:, ::-1].rename(columns={'页':' 页　'}).to_csv(d.TABLE, index=False)
    assert d.slip_source(dict(zip(OLD, row)), JAN) == str(old)
    with patch.object(d, 'ensure_ollama'), patch.object(d, 'ask', return_value=reply(JAN, '样本乙', 226)) as ask:
        assert '!! ' not in main(d, JAN)
        assert '!! ' not in main(d, MONTH)
        assert ask.call_count == 1
    assert read()['供应商'].tolist() == ['样本甲', '样本乙']
    assert [d.slip_source(r, JAN) for _, r in read().iterrows()] == [str(old), str(new)]
    with redirect_stdout(io.StringIO()) as log:
        assert not d.slip_source(dict(zip(OLD, row), 日期=''), JAN)
    assert '!! ' in log.getvalue() and '核对' in log.getvalue()


def test_one_old_and_forced():
    d = fx.delivery
    f = scan(MONTH, 77)
    bank((MONTH+'-03', '样本丙', 125, '货款'))
    row = [NAME, 1, '送货单', '样本丙', MONTH+'-02', 125, '通过']
    pd.DataFrame([row], columns=OLD).to_csv(d.TABLE, index=False)
    with patch.object(d, 'ensure_ollama'), patch.object(d, 'ask', return_value=reply(MONTH, '样本丙', 125)) as ask:
        assert '!! ' not in main(d, MONTH) and not ask.called
        assert read().iloc[0][MARK] == hashlib.md5(f.read_bytes()).hexdigest()
        assert '!! ' not in main(d, str(f)) and ask.call_count == 1
        assert len(read()) == 1


if __name__ == '__main__':
    run(globals())
