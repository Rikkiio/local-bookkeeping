"""一次跑完某个月。

python -E -X utf8 run_month.py 2026-12 会计发来的.zip     收资料 → 认单据 → 出导入表、凭证草稿 → 按凭证整理资料
python -E -X utf8 run_month.py 2026-12                     资料已经收过，重跑一遍（如会计的凭证序时簿来了）
加 --no-vision：沿用已经认好的报销单和社保表，不再跑本地模型
本地模型服务会自动开、跑完自动关。"""
import contextlib, inspect, os, re, subprocess, sys, threading
from datetime import datetime
from pathlib import Path


def archive(root, month):
    out = root / 'out'
    out.mkdir(exist_ok=True)
    previous = out / '上一版' / f'{month}_{datetime.now():%Y%m%d_%H%M%S_%f}'
    # 包括抽查表和对账结果。交付记录和两份历史都保留在 parsed。
    paths = [p for p in out.iterdir() if month in p.name and p.suffix.lower() == '.xlsx']
    paths += [out / f'凭证资料_{month}.zip', root / 'data' / 'parsed' / f'费用付款_{month}.csv']
    for path in paths:
        if path.is_file():
            previous.mkdir(parents=True, exist_ok=True)
            path.rename(previous / path.name)


def run_step(argv, messages):
    # 子进程不缓冲输出，边读边显示。嵌入运行时也支持只接收命令行、直接 print 的执行器。
    def relay(stream):
        for line in stream:
            if line.startswith('!! '):
                line_text = line.rstrip()
                if line_text in messages:
                    continue
                messages.append(line_text)
            print(line, end='', flush=True, file=console)

    console = sys.stdout
    read, write = os.pipe()
    with open(read, encoding='utf-8', errors='replace') as reader:
        thread = threading.Thread(target=relay, args=(reader,))
        thread.start()
        try:
            with open(write, 'w', encoding='utf-8', buffering=1) as writer:
                try:
                    inspect.signature(subprocess.run).bind(argv, stdout=writer, stderr=subprocess.STDOUT)
                except TypeError:
                    with contextlib.redirect_stdout(writer):
                        return subprocess.run(argv).returncode
                return subprocess.run(argv, stdout=writer, stderr=subprocess.STDOUT).returncode
        finally:
            thread.join()


def main():
    args = [a for a in sys.argv[1:] if a != '--no-vision']
    vision = '--no-vision' not in sys.argv
    if not args or not re.fullmatch(r'20\d\d-(0[1-9]|1[012])', args[0]):
        sys.exit(__doc__)
    month, packs = args[0], args[1:]
    root = Path(__file__).resolve().parent
    src, out = root / 'src', root / 'out'
    messages, failed = [], []
    outputs = {'yiqi_export.py': ['亿企导入', '亿企导入_待确认'], 'expense_vouchers.py': ['费用凭证草稿'],
               'alipay_import.py': ['亿企导入_支付宝'], 'stockin.py': ['入库凭证草稿'], 'sales.py': ['收入凭证草稿'],
               'new_names.py': ['需新增往来']}
    steps = [['intake.py', month, '--check-base', *packs], ['parse.py'], ['new_partners.py'], ['link.py']]
    if vision:
        steps += [['vision_ocr.py'], ['delivery_ocr.py', month]]
    steps += [['social.py', month], ['expense_vouchers.py', month], ['yiqi_export.py', 'make', month]]
    steps += [[s, month] for s in ('alipay_import.py', 'spotcheck.py', 'stockin.py', 'sales.py',
                                  'new_names.py', 'bundle.py', 'reconcile.py')]

    try:
        archive(root, month)
    except OSError as e:
        messages.append(f'!! {month} 上次的结果没有全部移到上一版，请关闭正在使用的文件再跑（{e}）')
        failed.append('保存上一版')

    ran = set()
    for step in steps:
        if any(s in failed for s in ('保存上一版', 'intake.py', 'parse.py')):
            break
        name = step[0]
        if 'link.py' in failed and name in ('yiqi_export.py', 'bundle.py', 'reconcile.py'):
            continue  # 不能用上次的流水对应关系
        if name == 'vision_ocr.py':
            sys.path.insert(0, str(src))
            try:
                from vision_ocr import MODEL, ensure_ollama
                from common import month_files
                photos = month_files(month, '报销|支付证明', ('.jpg', '.jpeg', '.png', '.bmp'), folder=True)
                if photos:
                    ensure_ollama()
            except Exception as e:
                failed.append('启动照片识别')
                messages.append(f'!! {month} 无法启动照片识别，先用已有资料（{e}）')
                vision = False
                continue
            if not photos:
                print('没有这个月的报销单照片，跳过识别')
                continue
            step += ['extract', MODEL, month]
        if name == 'delivery_ocr.py' and not vision:
            continue
        if name == 'social.py' and not vision:
            step.append('--no-vision')
        ran.add(name)
        print('==', *step, flush=True)
        cmd = [sys.executable, '-Eu', '-X', 'utf8', '-W', 'ignore', str(src / name), *step[1:]]
        try:
            code = run_step(cmd, messages)
        except OSError as e:
            messages.append(f'!! {month} 运行 {name} 时出错（{e}）')
            code = 1
        if code:
            failed.append(name)
        elif name == 'intake.py':
            prefix = f'示例公户-{month.replace("-", "")}'
            folder = root / 'data' / 'raw' / '银行流水'
            if not any(p.is_file() and re.fullmatch(prefix + r'(?:-\d+)?\.pdf', p.name) for p in folder.glob(prefix + '*.pdf')):
                messages.append(f'!! 没有 {month} 的中行流水，别的都要靠它对，先补上再跑')
                failed.append(name)

    if failed:
        labels = {'intake.py': '收资料', 'parse.py': '解析资料', 'link.py': '流水对凭证', 'new_partners.py': '补往来名单',
                  'vision_ocr.py': '认报销单', 'delivery_ocr.py': '认送货单', 'social.py': '认社保汇总',
                  'expense_vouchers.py': '费用凭证', 'yiqi_export.py': '中行导入表', 'alipay_import.py': '支付宝导入表',
                  'stockin.py': '入库凭证', 'sales.py': '收入凭证', 'new_names.py': '新增往来', 'bundle.py': '整理凭证资料',
                  'spotcheck.py': '抽查表', 'reconcile.py': '对账结果'}
        messages.append(f'!! {month} 失败的步骤：' + '、'.join(f'{labels[s]}（{s}）' if s in labels else s for s in failed))
        missing = [f'{s}_{month}.xlsx' for step, names in outputs.items() for s in names
                   if step in failed or step not in ran]      # 正常跑过、只是没给资料的，不算没完成
        missing += [f'{labels[s]}_{month}.xlsx' for s in ('spotcheck.py', 'reconcile.py') if s in failed]
        if 'bundle.py' in failed or not (out / f'凭证资料_{month}.zip').is_file():
            missing.append('本次凭证资料和目录')
        if missing:
            messages.append('!! 这次没有完整生成：' + '、'.join(missing))
    report = '\n'.join(dict.fromkeys(messages)) or '没有需要特别看的'
    print(report)
    (out / f'运行提示_{month}.txt').write_text(report + '\n', encoding='utf-8')
    if failed:
        sys.exit(1)


if __name__ == '__main__':
    main()
