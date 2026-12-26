"""凭证资料在重跑、断电、重排、正式凭证合并时都保留手工件。"""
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

sys.dont_write_bytecode = True
project = Path(__file__).resolve().parents[1]
month = '2026-12'


def test():
    with tempfile.TemporaryDirectory(dir=project) as tmp:
        root = Path(tmp)
        shutil.copytree(project / 'src', root / 'src', ignore=shutil.ignore_patterns('__pycache__'))
        sys.path.insert(0, str(root / 'src'))
        with patch('reportlab.pdfbase.ttfonts.TTFont'), patch('reportlab.pdfbase.pdfmetrics.registerFont'):
            import bundle as b
        import pandas as pd
        for path in [b.RAW, b.PARSED, root / 'out']:
            Path(path).mkdir(parents=True)
        pd.DataFrame(columns=['目录', '月份']).to_csv(Path(b.RAW, '批次月份.csv'), index=False)
        final = root / 'out' / ('凭证资料_' + month)
        stage = final.with_name(final.name + '_生成中')
        backup = final.with_name(final.name + '_旧')
        bank = pd.DataFrame([[pd.Timestamp('2026-12-01'), '样本甲店', 50.01, 150.01, 'X'],
                             [pd.Timestamp('2026-12-02'), '样本乙店', 80.01, 230.02, 'Y']],
                            columns=['date', 'cp_name', 'amount', 'balance', 'ref'])
        ali = pd.DataFrame(columns=['aid', 'amount'])
        ev = SimpleNamespace(bank=bank, ali=ali, ali_m=ali, exp={'vouchers': [], 'missing': []},
                             orders=lambda *_: [], by1688={}, mt_ali={}, mt_bank={}, slips=b.load_slips())
        b.Evidence = lambda _: ev
        b.build_pdf = lambda *_: 0
        b.load_vouchers = lambda: pd.DataFrame(columns=['month'])

        def draft(*_):
            vs = []
            for no, ids in groups:
                v = b.NEW(no, bank.loc[ids[0], 'date'], '收到货款')
                v['bids'] = ids
                vs.append(v)
            return vs

        b.draft = draft
        def run():
            with patch.object(sys, 'argv', ['bundle', month]):
                b.main()

        groups = [('收-1201', [0]), ('收-1202', [1])]
        log = io.StringIO()
        with contextlib.redirect_stdout(log):
            run()
        assert '!! ' not in log.getvalue()
        tab = pd.read_excel(final / '目录.xlsx', keep_default_na=False)
        assert tab[['凭证号', '金额', '资料齐不齐', '说明']].values.tolist() == [
            ['收-1201', 50.01, '齐', ''], ['收-1202', 80.01, '齐', '']]
        with ZipFile(final.with_suffix('.zip')) as z:
            assert f'{final.name}/.整理记录.json' in z.namelist()
        for p, content in zip(sorted(final.glob('收-*')), [b'A', b'B']):
            (p / '说明.txt').write_bytes(content)
        bank.index = [1, 2]
        groups = [('记-003', [1]), ('记-004', [2])]
        pd.DataFrame([[2, 'amount-ambiguous']], columns=['bid', 'link_method']).to_csv(Path(b.PARSED, 'bank_labeled.csv'), index=False)
        run()
        assert next(final.glob('记-004*/*说明*.txt')).read_bytes() == b'B'
        tab = pd.read_excel(final / '目录.xlsx')
        assert tab['资料齐不齐'].tolist() == ['齐', '看一眼'] and '只凭金额' in tab.at[1, '说明']
        groups = [('记-005', [1, 2])]
        run()
        assert {p.read_bytes() for p in final.glob('记-005*/*说明*.txt')} == {b'A', b'B'}
        with ZipFile(final.with_suffix('.zip')) as z:
            assert {z.read(p) for p in z.namelist() if p.endswith('.txt')} == {b'A', b'B'}

        # 新目录少一份，不能替换。就位后文件才损坏也要恢复。
        extra = b.added_by_hand(str(final))
        stage.mkdir()
        (stage / 'a.txt').write_bytes(b'A')
        (stage / 'b.txt').write_bytes(b'B')
        late = final / '临时补的.txt'
        late.write_bytes(b'late')
        try:
            b.swap_in(str(stage), str(final), extra)
            assert False
        except RuntimeError:
            assert late.read_bytes() == b'late'
        late.unlink()
        (stage / 'b.txt').unlink()
        for after in (False, True):
            if after:
                (stage / 'b.txt').write_bytes(b'B')
            rename = os.rename
            def corrupt(src, dst):
                rename(src, dst)
                if Path(src) == stage:
                    (final / 'b.txt').write_bytes(b'wrong')
            log = io.StringIO()
            try:
                with contextlib.redirect_stdout(log), patch('os.rename', corrupt):
                    b.swap_in(str(stage), str(final), extra)
                assert False
            except RuntimeError:
                assert '!! ' in log.getvalue()
            assert {p.read_bytes() for p in final.rglob('*.txt')} == {b'A', b'B'}
        (stage / 'b.txt').write_bytes(b'B')
        def busy(src, dst):
            if Path(src) == stage:
                raise PermissionError('占用')
            rename(src, dst)
        try:
            with patch('os.rename', busy):
                b.swap_in(str(stage), str(final), extra)
            assert False
        except PermissionError:
            assert final.exists()
        final.rename(backup)
        (stage / '中断时补的.txt').write_bytes(b'C')
        run()
        assert {p.read_bytes() for p in final.rglob('*.txt')} == {b'A', b'B', b'C'}
        assert not stage.exists() and not backup.exists()

        # 只有生成中且丢了记录，不能在启动时清掉。
        (final / b.NOTE).unlink()
        final.rename(stage)
        for sub, content in [('旧甲', b'D'), ('旧乙', b'E')]:
            (stage / sub).mkdir()
            (stage / sub / '同名.txt').write_bytes(content)
        run()
        run()
        assert {p.read_bytes() for p in (final / b.LEFT).rglob('*.txt')} >= {b'A', b'B', b'C', b'D', b'E'}
        reasons = str(pd.read_excel(final / '目录.xlsx', sheet_name=1).values.tolist())
        assert '旧甲' in reasons and '旧乙' in reasons
        assert json.loads((final / b.NOTE).read_text(encoding='utf8'))['folders']

        # 旧记录只有行号。一个去处能认，两个去处不能选第一张。
        vs = draft()
        assert b.original_voucher({'ids': ['b1'], 'no': '旧'}, vs) == vs[0]
        groups = [('记-001', [1]), ('记-002', [2])]
        assert b.original_voucher({'ids': ['b1', 'b2'], 'no': '旧'}, draft()) is None


if __name__ == '__main__':
    test()
    print('OK')
