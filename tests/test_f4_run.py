"""用会打印消息和失败的本地小脚本验证真实子进程与归档。"""
import contextlib
import io
from pathlib import Path
import runpy
import shutil
import sys
import tempfile
from unittest.mock import patch

sys.dont_write_bytecode = True
project = Path(__file__).resolve().parents[1]
month = '2026-12'


def test():
    with tempfile.TemporaryDirectory(dir=project) as tmp:
        home = Path(tmp)
        entry = home / 'run_month.py'
        shutil.copyfile(project / 'run_month.py', entry)
        out, src = home / 'out', home / 'src'
        raw, parsed = home / 'data/raw/银行流水', home / 'data/parsed'
        for p in (out, src, raw, parsed):
            p.mkdir(parents=True)
        bank = raw / '示例公户-202612-2.pdf'
        bank.write_bytes(b'bank')
        old = [out / f'收入凭证草稿_{month}.xlsx', out / f'凭证资料_{month}.zip', parsed / f'费用付款_{month}.csv',
               out / f'抽查表_{month}.xlsx', out / f'对账结果_{month}.xlsx']
        keep = [out / '发给会计_2026-12/原表_2026-12.xlsx', out / '凭证资料_2026-12/签收.txt', out / '其他_2026-11.xlsx',
                parsed / '社保汇总_2026-12.csv', parsed / '货单.csv', parsed / '报销单_2026-12_本地模型识别.csv',
                parsed / f'交付_{month}.csv', parsed / '对账历史.csv', parsed / '抽查结果.csv']
        for p in old + keep:
            p.parent.mkdir(exist_ok=True)
            p.write_bytes(b'old')
        steps = 'intake parse new_partners link vision_ocr delivery_ocr social expense_vouchers yiqi_export alipay_import spotcheck stockin sales new_names bundle reconcile'.split()
        for s in steps:
            (src / (s + '.py')).write_text("""
from pathlib import Path
import sys
p = Path(__file__)
home = p.parents[1]
if __name__ == '__main__' and p.stem in (home / '失败').read_text().split():
    print('!! 测试提醒 ' + p.stem)
    print('!! 测试提醒 ' + p.stem, file=sys.stderr)
    sys.exit(1)
if p.stem == 'yiqi_export':
    (home / 'out/亿企导入_2026-12.xlsx').write_bytes(b'new')
print('完成 ' + p.stem)
""", encoding='utf-8')
        (src / 'common.py').write_text('def month_files(*a, **kw): return ["报销单.jpg"]', encoding='utf-8')
        with (src / 'vision_ocr.py').open('a', encoding='utf-8') as f:
            f.write("MODEL = 'fake'\ndef ensure_ollama(): pass\n")

        def run(fail='', vision=False):
            (home / '失败').write_text(fail)
            log = io.StringIO()
            code = 0
            args = [str(entry), month] + ([] if vision else ['--no-vision'])
            with contextlib.redirect_stdout(log), patch.object(sys, 'argv', args):
                try:
                    runpy.run_path(str(entry), run_name='__main__')
                except SystemExit as e:
                    code = e.code
            return code, log.getvalue(), (out / f'运行提示_{month}.txt').read_text(encoding='utf-8')

        code, log, report = run()
        assert code == 0 and '完成 bundle' in log and '== vision_ocr' not in log
        assert log.index('完成 alipay_import') < log.index('完成 spotcheck') < log.index('完成 stockin')
        assert log.index('完成 bundle') < log.index('完成 reconcile')
        assert '!! ' not in log and report.strip() == '没有需要特别看的'
        assert all(p.read_bytes() == b'old' for p in keep)
        saved, = (out / '上一版').glob(month + '_*')
        assert all(not p.exists() and (saved / p.name).read_bytes() == b'old' for p in old)

        # 视觉模型是假的，子进程报错后独立步骤必须出表。
        code, log, report = run('vision_ocr expense_vouchers stockin spotcheck reconcile', True)
        assert code and '完成 yiqi_export' in log and '完成 sales' in log and '完成 bundle' in log
        assert (out / f'亿企导入_{month}.xlsx').read_bytes() == b'new'
        for s in ['vision_ocr', 'expense_vouchers', 'stockin', 'spotcheck', 'reconcile']:
            assert report.count('!! 测试提醒 ' + s) == 1 and s + '.py' in report
            assert log.count('!! 测试提醒 ' + s) == 2
        assert '费用凭证草稿' in report and '入库凭证草稿' in report
        code, log, report = run('parse')
        assert code and 'parse.py' in report and '== link' not in log
        code, log, report = run('intake')
        assert code and 'intake.py' in report and '== parse' not in log
        bank.unlink()
        code, log, report = run()
        assert code and '中行流水' in report and '== parse' not in log


if __name__ == '__main__':
    test()
    print('OK')
