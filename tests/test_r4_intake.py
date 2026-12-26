"""只在临时账套中检查旧包重发、分单、基础资料和照片。"""
import contextlib
import io
from pathlib import Path
import runpy
import shutil
import subprocess
import sys
import tempfile
from unittest.mock import patch
from zipfile import ZipFile

import openpyxl

sys.dont_write_bytecode = True
PROJECT = Path(__file__).resolve().parents[1]
MONTH = '2026-12'


def xlsx(rows):
    data = io.BytesIO()
    b = openpyxl.Workbook()
    for row in rows:
        b.active.append(row)
    b.save(data)
    return data.getvalue()


def run(root):
    (root/'src').mkdir()
    shutil.copyfile(PROJECT/'src/common.py', root/'src/common.py')
    shutil.copyfile(PROJECT / 'run_month.py', root / 'run_month.py')
    sys.path[:0] = [str(root/'src'), str(PROJECT/'src')]
    import intake
    import common
    import vision_ocr
    import expense_vouchers
    raw = Path(common.RAW)
    src = root / '资料.zip'

    def pack(files):
        with ZipFile(src, 'w') as z:
            for name, value in files.items():
                z.writestr(name, value)
        log = io.StringIO()
        with contextlib.redirect_stdout(log), patch.object(sys, 'argv', ['intake', MONTH, str(src)]):
            intake.main()
        return log.getvalue()

    # 基础资料还没给，须明说缺哪两份。
    log = io.StringIO()
    with patch.object(sys, 'argv', ['intake', MONTH, '--check-base']), contextlib.redirect_stdout(log):
        try:
            intake.main()
            raise AssertionError('没拦住空账套')
        except SystemExit as exc:
            assert exc.code == 1
    assert '!! ' in log.getvalue() and all(f in log.getvalue() for f in ['往来单位名单.xls', '会计科目表.xlsx'])
    accounts = lambda title: xlsx([['导出']] * 9 + [['科目　名称', '科\n目编码'], [title, '１００２'], ['银行', '10029101']])
    partners = b'<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">' + ''.join(
        f'<Worksheet ss:Name="{k}"><Row><Data>编码</Data><Data>名称</Data></Row></Worksheet>'
        for k in ['供应商名称', '门店公司名称', '其他名称']).encode() + b'</Workbook>'
    old = {'基础.xlsx': accounts('旧科目'), '单位.xls': partners, '12月说明.txt': b'old'}
    assert '!! ' not in pack(old)
    target = raw / '会计科目表.xlsx'
    assert (raw / '往来单位名单.xls').read_bytes() == partners
    before = target.read_bytes()
    assert list(openpyxl.load_workbook(target).active.values)[1] == ('1002', '旧科目')
    new = dict(old, **{'基础.xlsx': accounts('新科目'), '12月说明.txt': b'new'})
    pack(new)
    active = target.read_bytes()
    assert before != active and any(f.read_bytes() == before for f in (raw / '收到的/换下来的旧文件').glob('*.xlsx'))
    pack({'第三次.txt': b'3'})
    src = root / '改了包名.zip'
    msg = pack(old)
    assert '!! ' in msg and '收过' in msg and '这次没有再用' in msg and len(common.batch_dirs(MONTH)) == 3
    msg = pack({**old, '支付证明单.jpg': b'image', '支付证明/甲.png': b'photo'})
    assert '旧版' in msg and target.read_bytes() == active
    assert Path(common.month_files(MONTH, '说明', ('.txt',))[0]).read_bytes() == b'new'
    assert set(expense_vouchers.form_paths(MONTH)) == {'支付证明单.jpg', '甲.png'}
    assert len(common.month_files(MONTH, '报销', intake.IMG, folder=True)) == 2
    assert '重名' in pack({'科目错.xlsx': xlsx([['科目编码', '科目 编码', '科目名称'], ['1002', '1002', '科目']])})
    assert target.read_bytes() == active
    # 分批订单保留，覆盖两份的导出收齐后只用全表。
    for platform, filename, head in [('阿里', '分单甲.xlsx', ['订单付款时间', '卖家公司名']),
                                     ('美团', '分单乙.xlsx', ['付款时间', '店铺', '订单实付'])]:
        def orders(ids):
            return xlsx([['导出'], [*head, '订　单\n编号']] + [
                [MONTH+'-08 13:12:11', '模拟纸品店', *([12] if platform == '美团' else []), n] for n in ids])
        folder = raw / 'batch2' / (platform + '平台')
        one, two, all_rows = orders(['01', '02']), orders(['02', '03']), orders(['01', '02', '03'])
        pack({filename: one})
        pack({filename: two})
        assert (folder / f'{MONTH} {platform}平台订单明细-2.xlsx').read_bytes() == two
        pack({filename: all_rows})
        assert [p.read_bytes() for p in folder.glob('*.xlsx')] == [all_rows]

    # 用假的执行器观察一键运行有没有调用识别。永不启动模型。
    (raw / '银行流水').mkdir()
    (raw / '银行流水/示例公户-202612.pdf').write_bytes(b'bank')
    steps = []
    def child(cmd, **kwargs):
        steps.append(Path(cmd[cmd.index('ignore')+1]).stem)
        return subprocess.CompletedProcess(cmd, 0)
    with patch.object(subprocess, 'run', child), patch.object(vision_ocr, 'ensure_ollama') as start, \
         patch.object(sys, 'argv', ['run_month', MONTH]), contextlib.redirect_stdout(io.StringIO()):
        runpy.run_path(str(root / 'run_month.py'), run_name='__main__')
        assert 'vision_ocr' in steps and start.call_count == 1


if __name__ == '__main__':
    with tempfile.TemporaryDirectory(dir=PROJECT) as d:
        run(Path(d))
    print('OK')
