"""在改名时插入新文件和改动，核对恢复、拆分、重名、送货单历史。"""
import contextlib
import io
import json
import os
from pathlib import Path
import shutil
import sys
import tempfile
from types import SimpleNamespace
from unittest.mock import patch
from zipfile import ZipFile

import pandas as pd
import pymupdf

sys.dont_write_bytecode = True
ROOT = Path(__file__).resolve().parents[1]
MONTH = '2026-12'
DAY = pd.Timestamp('2026-12-31')
A, B = '模拟甲门店', '模拟乙门店'


def run(b, root):
    for directory in [root/'out', Path(b.PARSED), Path(b.RAW)]:
        directory.mkdir(parents=True)
    final = root/'out'/('凭证资料_'+MONTH)
    bank = pd.DataFrame(columns=['cp_name', 'amount'])
    ali = pd.DataFrame(columns=['aid', 'amount'])
    ev = SimpleNamespace(bank=bank, ali=ali, ali_m=ali, by1688={}, mt_bank={}, mt_ali={},
                         exp={'vouchers': [], 'missing': []}, orders=lambda *_: [], slips=b.load_slips())
    b.Evidence = lambda _: ev
    b.load_vouchers = lambda: pd.DataFrame(columns=['month'])
    def pdf(v, ev, st, file, real):
        Path(file).write_text(' '.join(d['label'] for d in v['docs']), encoding='utf8')
        return 1
    b.build_pdf = pdf
    rows = pd.DataFrame([[co, co, no, DAY, 100, 13, 113] for co, no in
                         [(A, '0101'), (A, '0102'), (B, '0103')]],
                        columns='门店名称 购买方名称 数电发票号码 开票日期 金额 税额 价税合计'.split())
    def make(groups):
        result = []
        for name, table in groups:
            v = b.NEW(name, DAY, '销售收入', '模拟门店', [('', '1122', len(table)*113, 0)])
            b.add_sales(v, '', table)
            result.append(v)
        return result
    sys.argv = ['bundle', MONTH]
    log = io.StringIO()
    draft, = make([('销-01', rows)])
    with contextlib.redirect_stdout(log):
        b.finish(draft, ev)
    assert '!! ' not in log.getvalue()
    assert draft['amount'] == 339 and draft['state'] == '齐' and not draft['notes']
    d = final/'销-01 销售收入'
    d.mkdir(parents=True)
    record = {'no': '销-01', 'ids': [], 'business': b.stable_ids(draft, None, None)}
    (final/b.NOTE).write_text(json.dumps(dict(files={},folders={d.name: record})),encoding='utf8')
    copies = []
    for suffix in ['_旧', '_生成中']:
        copy = Path(str(final)+suffix)
        shutil.copytree(final, copy)
        p = copy/'作废.txt'
        p.write_bytes(b'void')
        copies.append(p)
    (d/'0103签收.txt').write_bytes(b'B')
    (d/'补 版本.txt').write_text(A+'旧', encoding='utf8')
    (d/'无从判断.txt').write_bytes(b'none')
    with pymupdf.open() as doc:
        doc.new_page().insert_text((20, 30), B, fontname='china-s')
        doc.save(d/'只有公司.pdf')
    b.draft = lambda *_: make([('记-131', rows.iloc[:2]), ('记-132', rows.iloc[2:])])
    rename = os.rename
    def insert(src, dst):
        if Path(src) == final:
            (d/'补 版本.txt').write_text(B+'新', encoding='utf8')
            (d/'追加签字.txt').write_text(B+'签字', encoding='utf8')
            (d/'迟来.txt').write_bytes(b'unknown')
        rename(src, dst)
    with patch('os.rename', insert):
        b.main()
    assert all(p.read_bytes() == b'void' for p in copies)
    assert not list(final.rglob('作废.txt'))
    va, vb = [next(final.glob(no+'*')) for no in ('记-131', '记-132')]
    assert (va/'补 版本.txt').read_text(encoding='utf8') == A+'旧'
    assert (vb/'补 版本.txt').read_text(encoding='utf8') == B+'新'
    assert (vb/'补 0103签收.txt').read_bytes() == b'B' and (vb/'补 只有公司.pdf').exists()
    assert (vb/'补 追加签字.txt').read_text(encoding='utf8') == B+'签字'
    assert '追加签字' in next(vb.glob('00 *.pdf')).read_text(encoding='utf8')
    tab = pd.read_excel(final/'目录.xlsx')
    assert tab['单据张数'].tolist() == [1, 4] and '追加签字' in tab.at[1, '说明']
    left = pd.read_excel(final/'目录.xlsx', sheet_name=1)
    assert set(left['文件']) == {'补 无从判断.txt', '补 迟来.txt'} and all('销-01' in s for s in left['为什么'])
    with ZipFile(final.with_suffix('.zip')) as z:
        assert {f: z.read(f) for f in z.namelist()} == {
            p.relative_to(final.parent).as_posix(): p.read_bytes() for p in final.rglob('*') if p.is_file()}
    # 同名的旧登记，目录标识已变时不能动。
    stage = Path(str(final)+'_生成中_5')
    stage.mkdir()
    b.registered(final, {stage.name: b.directory_id(stage)})
    stage.rename(stage.with_name('自行改名'))
    stage.mkdir()
    assert not b.recover(final) and stage.is_dir()
    # 改名后复制失败，原件仍能找回。
    def fail(src, dst):
        if Path(src) == final:
            (vb/'新补件.txt').write_bytes(b'last')
        rename(src, dst)
    def fail_copy(late):
        assert any(d['hash'] == b.md5(d['path']) and '新补件.txt' in d['name'] for d in late)
        raise OSError('模拟写入失败')
    stage = Path(str(final)+'_生成中_6')
    stage.mkdir()
    try:
        with patch('os.rename', fail), contextlib.redirect_stdout(log):
            b.swap_in(stage,final,refresh=fail_copy)
    except OSError:
        assert '!! ' in log.getvalue() and any(p.read_bytes() == b'last' for p in (root/'out').rglob('新补件.txt'))
    else:
        raise AssertionError('没有拦下失败的补件')
    # 即使其他类型的草稿刚好同名，两个文件夹也要各自有一份清单。
    both = make([('记-031', rows.iloc[:1]), ('记-031', rows.iloc[2:])])
    for v in both:
        b.finish(v, ev)
    with patch.object(pd.DataFrame, 'to_excel') as save:
        index = b.write(both, ev, root, True)
    assert len({r[10] for r in index}) == 2
    assert {Path(call.args[0]) for call in save.call_args_list} == {root/r[10]/'销项发票清单.xlsx' for r in index}


def slips(b, root):
    import delivery_ocr
    p = root/'旧扫描件.pdf'
    p.write_bytes(b'pages')
    for prior, page in [('2025-07', 1), ('2026-03', 2), ('2026-12', 3), ('2027-01', 4)]:
        folder = root/'out'/('凭证资料_'+prior)
        data = json.dumps(dict(files={}, slips=[b.slip_key(p, page)]))
        if page == 1:
            with ZipFile(folder.with_suffix('.zip'), 'w') as z:
                z.writestr(folder.name+'/'+b.NOTE, data)
        else:
            folder.mkdir(exist_ok=True)
            (folder/b.NOTE).write_text(data, encoding='utf8')
    pd.DataFrame([[p.name, i, A, '2025-07-01', '１,０１７.００'] for i in range(1, 5)],
                 columns=['文件','页','供应　商','日期','合计']).to_csv(Path(b.PARSED,'货单.csv'), index=False)
    with patch.object(delivery_ocr, 'slip_source', return_value=p, create=True) as source:
        table = b.load_slips(MONTH)
        assert source.call_count == 4
    log = io.StringIO()
    with contextlib.redirect_stdout(log):
        assert b.previous_slips(MONTH, table) == {0, 1}
    assert not log.getvalue()


if __name__ == '__main__':
    with tempfile.TemporaryDirectory(dir=ROOT) as tmp:
        root = Path(tmp)
        (root/'src').mkdir()
        shutil.copyfile(ROOT/'src/common.py', root/'src/common.py')
        sys.path[:0] = [str(root/'src'), str(ROOT/'src')]
        with patch('reportlab.pdfbase.ttfonts.TTFont'), patch('reportlab.pdfbase.pdfmetrics.registerFont'):
            import bundle
        run(bundle, root)
        slips(bundle, root)
    print('OK')
