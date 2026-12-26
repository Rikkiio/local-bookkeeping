"""收件、重发、跨年和分段流水。只用临时账套。"""
import contextlib
import io
from pathlib import Path
import shutil
import sys
import tempfile
from zipfile import BadZipFile, ZipFile

sys.dont_write_bytecode = True
project = Path(__file__).resolve().parents[1]
month = '2026-12'


def test():
    with tempfile.TemporaryDirectory(dir=project) as work:
        root = Path(work)
        shutil.copytree(project / 'src', root / 'src', ignore=shutil.ignore_patterns('__pycache__'))
        sys.path.insert(0, str(root / 'src'))
        import common
        import intake
        import pymupdf
        raw = Path(common.RAW)

        a = root / '12.01'
        a.mkdir()
        b = root / '12.15'
        b.mkdir()
        for folder in [a, b]:
            (folder / '证明.txt').write_text(folder.name, encoding='utf8')
        original = Path(intake.unpack(str(a), month))
        other = Path(intake.unpack(str(b), month))
        assert original.name.endswith('12.01') and other.name.endswith('12.15')
        assert str(original) == intake.unpack(str(a), month)
        (a / '证明.txt').write_bytes(b'new')
        latest = Path(intake.unpack(str(a), month))
        assert latest.name == original.name + '_2' and len(common.batch_dirs(month)) == 3
        assert (original / '证明.txt').read_bytes() == b'12.01'
        log = io.StringIO()
        with contextlib.redirect_stdout(log):
            for _ in range(2):
                assert common.month_files(month, '证明', ('.txt',)) == [str(latest / '证明.txt')]
        assert log.getvalue().count('!! 收到两份 证明.txt，用较新的一份') == 1

        z = root / '资料.zip'
        inner = io.BytesIO()
        with ZipFile(inner, 'w') as f:
            f.writestr('一.txt', 'inner')
        with ZipFile(z, 'w') as f:
            f.writestr('图/一.txt', 'outer')
            f.writestr('图/./一.txt', 'again')
            f.writestr('图.zip', inner.getvalue())
            f.writestr(r'..\上级.txt', 'safe')
        target = Path(intake.unpack(str(z), month))
        assert {p.read_bytes() for p in target.rglob('一*.txt')} == {b'inner', b'outer', b'again'}
        assert all(p.is_relative_to(target) for p in root.rglob('上级.txt'))
        assert str(target) == intake.unpack(str(z), month)
        z.write_bytes(b'bad')
        try:
            intake.unpack(str(z), month)
            assert False
        except BadZipFile:
            pass
        assert len(list(target.rglob('一*.txt'))) == 3

        jan = root / '次月'
        jan.mkdir()
        tags = ['202612', '2026-12', '2026.12', '2026年12月', '12月']
        for tag in tags + ['2025年12月', '2027-01', '1月', '普通']:
            (jan / (tag + '表.txt')).write_text(tag, encoding='utf-8')
        intake.unpack(str(jan), '2027-01')
        names = lambda m: {Path(p).stem[:-1] for p in common.month_files(m, '表', ('.txt',))}
        assert names(month) == set(tags)
        assert names('2027-01') == {'普通', '1月', '2027-01'}
        assert names('2025-12') == {'2025年12月'}

        def bank(file, days):
            with pymupdf.open() as doc:
                page = doc.new_page()
                for i, d in enumerate(days, 1):
                    line = f'|{i}|2612{d:02}|2612{d:02}|A|B|C|0|1|{i}|Q{i}|D|'
                    page.insert_text((24, 24 + i * 12), line)
                file.write_bytes(doc.tobytes())

        def alipay(file, days):
            values = [['序号', '入账时间']] + [[str(i), f'2026-12-{d:02} 12:00:00'] for i, d in enumerate(days, 1)]
            body = ''.join('<Row>' + ''.join(f'<Data>{s}</Data>' for s in row) + '</Row>' for row in values)
            file.write_text('<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet">'
                            f'<Worksheet>{body}</Worksheet></Workbook>', encoding='utf-8')

        for kind, maker, stem, ext in [('中行流水', bank, '示例公户', '.pdf'), ('支付宝流水', alipay, '示例支付宝', '.xls')]:
            def put(days):
                p = root / ('流水' + ext)
                maker(p, days)
                return raw / intake.place(kind, month, str(p), month)
            first = put([1, 3])
            saved = first.read_bytes()
            part = put([15, 20])
            assert part.name == f'{stem}-202612-2{ext}'
            assert first.read_bytes() == saved
            third = put([19, 25])
            assert third.name.endswith('-3' + ext)
            assert put([1, 3, 15, 19, 20, 25]) == first
            assert not part.exists() and not third.exists()
            assert saved in [p.read_bytes() for p in (raw / '收到的/换下来的旧文件').glob('*' + ext)]
            broken = root / ('不明' + ext)
            broken.write_bytes(b'?')
            log = io.StringIO()
            with contextlib.redirect_stdout(log):
                another = intake.place(kind, month, str(broken), month)
            assert log.getvalue().startswith('!! ') and (raw / another).exists() and first.exists()

        old = root / '重发'
        old.mkdir()
        (old / '照.jpg').write_bytes(b'photo')
        sales = old / '全量发票20261201-20261231.xlsx'
        sales.write_bytes(b'table')
        kept = Path(intake.unpack(str(old), month))
        sales.unlink()
        intake.unpack(str(old), month)
        assert (kept / sales.name).exists()
        assert not common.month_files(month, '全量发票', ('.xlsx',))
        assert not common.month_files('2027-01', '全量发票', ('.xlsx',))


if __name__ == '__main__':
    test()
    print('OK')
