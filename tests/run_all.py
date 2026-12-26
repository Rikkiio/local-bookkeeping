"""把 tests/ 下所有自动测试一起跑一遍。用法: python -E -X utf8 tests/run_all.py [名字里包含的字]"""
import concurrent.futures as cf, glob, os, subprocess, sys, time
here = os.path.dirname(os.path.abspath(__file__))
files = [f for f in sorted(glob.glob(os.path.join(here, 'test_*.py'))) if len(sys.argv) < 2 or sys.argv[1] in os.path.basename(f)]
def run(f):
    t = time.time()
    try: r = subprocess.run([sys.executable, '-E', '-X', 'utf8', '-W', 'ignore', f], capture_output=True, text=True, encoding='utf-8', errors='replace', timeout=300, cwd=os.path.dirname(here))
    except subprocess.TimeoutExpired: return f, 1, '超过 5 分钟没跑完', time.time() - t
    return f, r.returncode, (r.stdout + r.stderr).strip(), time.time() - t
bad = 0
with cf.ThreadPoolExecutor(min(6, os.cpu_count() or 2)) as ex:
    for f, code, out, sec in ex.map(run, files):
        bad += code != 0
        print(f'{"OK  " if code == 0 else "失败"} {os.path.basename(f):<34} {sec:5.1f} 秒')
        if code: print('      ' + '\n      '.join(out.splitlines()[-25:]))
print(f'{len(files)} 个测试文件，失败 {bad}'); sys.exit(bad > 0)
