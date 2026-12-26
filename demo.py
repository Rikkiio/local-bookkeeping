"""仅使用虚构数据，在独立文件夹运行原月度入口并核对结果。"""
from pathlib import Path
from datetime import datetime
import os
import shutil
import subprocess
import sys

BASE = Path(__file__).resolve().parent
sys.dont_write_bytecode = True
sys.path[:0] = [str(BASE / 'tests' / 'repro' / 'a1'), str(BASE / 'tests')]
try:
    from bank_case import Case, tx, pd
    from test_r2_alipay import cols, write
    import openpyxl, xlsxwriter, reportlab, pypdf, numpy, PIL
except ImportError as exc:
    print(f'缺少运行环境组件。{exc}')
    sys.exit('请按 README.md 中的步骤安装 requirements.txt 所列的依赖。')

def prepare(folder):
    case = Case(folder)
    shop = '示例青禾百货有限公司'
    a, b, c = '示例甲文具公司', '示例乙包装公司', '示例丙纸品公司'
    case.partners(customers=[shop], suppliers=[a,b,c])
    case.bank('202612', [
        tx(261202, shop, 3600, '门店货款'),
        tx(261203, '', -2.5, '手续费', '收费'),
        tx(261204, a, -280, '货款'),
        tx(261205, '示例新门店公司', 12345, ''),
    ], opening=10000)
    bank = case.raw/'batch2'/'银行流水'
    orders = case.raw/'batch2'/'阿里平台'
    bank.mkdir(parents=True)
    orders.mkdir(parents=True)
    rows = []
    for idx, (hour, paid, closing) in enumerate([(9,320,680), (11,100,580), (15,80,500)],1):
        rows.append([idx,f'2026-12-12 {hour:02d}:00:00',f'P{idx}',f'Z{idx}', '', '在线支付',
                     '-',paid,closing,'','','模拟批量付款',''])
    write([['期初余额 1000'], cols, *rows, ['期末余额 500，合计 3 笔']], bank/'示例支付宝-202612.xls')
    records = [
        ('09:00:01',120,a),('09:00:02',150,b),('09:00:03',50,c),
        ('11:00:01',60,a),('11:00:02',40,b),('11:00:03',60,c),
        ('15:00:01',30,c),
    ]
    table = pd.DataFrame([[f'D{i:03d}', '2026-12-12 '+time, total, party] for i,(time,total,party) in enumerate(records,1)],
                         columns=['订单编号','订单付款时间','实付款(元)','卖家公司名'])
    table['货品标题'] = ['记事本','包装袋','复印纸','笔芯','纸箱','便签纸','纸巾']
    table['数量'] = 10
    table['单价(元)'] = table['实付款(元)'] / table['数量']
    table.to_excel(orders/'示例订单明细.xlsx',index=False)
    return case

def check(folder):
    table = pd.read_excel(folder/'亿企导入_支付宝_2026-12.xlsx',keep_default_na=False)
    review = pd.read_excel(folder/'亿企导入_支付宝_待确认_2026-12.xlsx',keep_default_na=False)
    bank = pd.read_excel(folder/'亿企导入_2026-12.xlsx',keep_default_na=False)
    bank_review = pd.read_excel(folder/'亿企导入_待确认_2026-12.xlsx', keep_default_na=False)
    assert bank_review['金额'].tolist() == [12345] and '保证金' in bank_review.iloc[0]['原因'], '银行复核项不符'
    assert list(bank['余额']) == [13600,13597.5,13317.5,25662.5], '银行余额不符'
    assert sorted(table.iloc[:3]['支出金额']) == [50,120,150] and table.iloc[2]['余额']==680
    assert len(table)==6 and table.iloc[-1]['余额']==500
    assert list(review['金额'])==[-100,-80] and '不止一种' in review.iloc[0]['原因'] and '凑不出' in review.iloc[1]['原因']
    print('\n已核对 4 行银行流水和 3 笔支付宝付款。')
    print('  320 元   匹配 3 家卖家，金额分别为 120、150 和 50 元。')
    print('  100 元   有两种卖家组合，先列出候选，同时提示人工复核。')
    print('   80 元   缺少足额订单，保留整笔，提示补查订单。')
    print('  期末余额 500 元，与模拟账单一致。')
    print('\n本次演示输出在',folder)

if __name__ == '__main__':
    dest = BASE/'演示运行'/datetime.now().strftime('%Y%m%d_%H%M%S_%f')
    dest.mkdir(parents=True, exist_ok=False)
    shutil.copytree(BASE/'src', dest/'src',ignore=shutil.ignore_patterns('__pycache__','*.pyc'))
    shutil.copyfile(BASE/'run_month.py',dest/'run_month.py')
    print('正在生成虚构流水和订单，并运行月度流程。本次演示不调用视觉模型。',flush=True)
    sample = prepare(dest)
    log=dest/'运行记录.txt'
    with log.open('w',encoding='utf-8') as fp:
        done=subprocess.run([sys.executable,'-E','-X','utf8','run_month.py','2026-12','--no-vision'],
                            cwd=dest, stdout=fp, stderr=subprocess.STDOUT,
                            env={**os.environ, "BOOKKEEPING_COMPANY": "示例商贸有限公司"})
    if done.returncode:
        print(log.read_text('utf-8')[-1800:])
        sys.exit(f'演示未完成，请检查 {log}')
    if '订单明细没读到' in log.read_text('utf-8'):
        sys.exit(f'未能归档订单，请检查 {log}')
    check(sample.out)
