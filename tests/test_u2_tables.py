"""跨年在途、入库凭证号、销项更正后撤回。只在临时账套造数。"""
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
import shutil
import sys
import tempfile
from unittest.mock import patch

import pandas as pd

sys.dont_write_bytecode = True
ROOT = Path(__file__).resolve().parents[1]
DEC, JAN = '2026-12', '2027-01'
A, B = '虚构甲号供货公司', '虚构乙号供货公司'
HEAD = ['类型', '供应商', '公司名称', '发票号码', '金　额', '税额', '价税合计', '凭\n证号']


def batches(month, *dirs):
    pd.DataFrame([[month, x.name] for x in dirs], columns=['月份', '目录']).to_csv(raw/'批次月份.csv', index=False)


def history(*rows):
    pd.DataFrame(rows, columns='month acct_code acct_name aux_code aux_name dr'.split()).assign(
        date='2026-12-31', cr=0).to_csv(parsed/'vouchers.csv', index=False)


def transit():
    # t2-4 账上有同名的老科目。优先选上月实际挂账的科目。
    batches(JAN, first)
    pd.DataFrame([['冲在途', '样甲', A, '1001', -200, -26, -226, '记-101'],
                  ['本月入库', '样乙', B, '1002', 300, 39, 339, '记-102']], columns=HEAD).to_excel(
        first/'供应商发票汇总.xlsx', index=False)
    plain, coded = '在途物资-' + A, '在途物资-09001-' + A
    for title, aux, name in [(plain, '', ''), (coded, '09001', A), (coded, '', ''),
                             ('在途物资-采购-09001-' + A, '09001', '　' + A + ' ')]:
        history((DEC, '1402', title, aux, name, 1000), ('2026-10', '14029102', plain, '', '', 999))
        with redirect_stdout(StringIO()) as log:
            issues = []
            _, vouchers = stockin.vouchers_of(JAN, issues)
        postings = [(ac, dr, cr) for _, lines, _, _ in vouchers for _, ac, dr, cr in lines if ac.startswith('1402')]
        assert postings == [('1402 ' + title, -200, 0), ('1402 ' + title, 0, 800)], postings
        assert not issues and '!! ' not in log.getvalue(), (issues, log.getvalue())
    # 同一家名称有、没有编码的红蓝两行先相抵。不能把另一家的余额也冲掉。
    history((DEC, '1402', coded, '09001', A, 1000.11), (DEC, '1402', plain, '', '', -0.11),
            (DEC, '1402', '在途物资-09002-' + B, '09002', B, 1000))
    assert stockin.last_transit(JAN).to_dict() == {('1402', coded): 800, ('1402', '在途物资-09002-' + B): 1000}
    # 同名两户保留各自的余额。名单能区分的按名单，仍分不出的列出候选。
    second = '在途物资-09003-' + A
    history((DEC, '1402', coded, '09001', A, 1000), (DEC, '1402', second, '09003', A, 500))
    assert stockin.last_transit(JAN).to_dict() == {('1402', coded): 800, ('1402', second): 500}
    assert not stockin.problems(JAN)
    with patch.object(stockin, 'load_partners', return_value=pd.DataFrame(columns=['kind', 'name', 'code'])):
        notes = stockin.problems(JAN)
        assert len(notes) == 1 and all(x in notes[0][-1] for x in ('09001', '09003', '看一眼'))


def voucher_numbers():
    # t2-12 同一个号在同一份表和补件中有四种写法。
    history()
    batches(JAN, first, extra)
    values = ['记-021', '记-21　', '记21', '记-0021']
    rows = [['本月入库', '样甲', A, f'00{i}', 100, 13, 113, v] for i, v in enumerate(values)]
    path = first/'供应商发票汇总.xlsx'
    pd.DataFrame(rows[:2], columns=HEAD).to_excel(path, index=False, startrow=9)
    pd.DataFrame(rows[2:], columns=HEAD).to_excel(extra/'补充发票汇总.xlsx', index=False)
    with redirect_stdout(StringIO()) as log:
        d, vouchers = stockin.vouchers_of(JAN)
    assert d.vno.tolist() == ['记-021'] * 4
    assert len(vouchers) == 1 and vouchers[0][0] == '记-021'
    assert vouchers[0][2].inv.tolist() == ['000', '001', '002', '003']
    assert vouchers[0][1][-1][-1] == 452
    assert log.getvalue().count('!! ') == 1 and '合并' in log.getvalue()
    # 正常单表逐格不动，其他前缀和四位凭证不截短。
    batches(JAN, first)
    pd.DataFrame([rows[0], rows[1][:-1]+['转-21'], rows[2][:-1]+['记-1021']], columns=HEAD).to_excel(path, index=False)
    with redirect_stdout(StringIO()) as log:
        d, vouchers = stockin.build(JAN)
        assert d.vno.tolist() == ['记-021', '转-21', '记-1021']
        assert vouchers[0] == ('记-021', [('本月入库-示例仓', stockin.STOCK, 100, 0),
                                         ('本月入库-示例仓', stockin.TAX, 13, 0),
                                         ('本月入库-示例仓', '1123 预付账款-09001-' + A, 0, 113)])
        assert not stockin.problems(JAN) and '!! ' not in log.getvalue()


def withdrawn():
    # t1-7 其余文件完全不动。第三版撤回，第四版重新补发。
    folders = [raw / ('本月' + suffix) for suffix in ('', '_2', '_3', '_4')]
    files = [d/'12月销项.xlsx' for d in folders]
    for folder in folders:
        folder.mkdir()
        (folder/'同一附件.pdf').write_bytes(b'same')
    for i, count in [(0, 1), (1, 3), (3, 2)]:
        pd.DataFrame([[f'X{j}', '普通', B, '2026-12-05', 106, 13.78, 119.78] for j in range(count)],
                     columns=[sales.NUMBER, '类型', '购买方名称', '开票日期', *sales.MONEY]).to_excel(
            files[i], index=False, sheet_name='发票基础信息1')
    batches(DEC, *folders[:1])
    with redirect_stdout(StringIO()) as log:
        assert sales.vouchers_of(DEC)[0][0][2] == [('1122 应收账款-09002-' + B, 119.78, 0),
                                                  (sales.REV, 0, 106), (sales.OUT_TAX, 0, 13.78)]
        assert not sales.problems(DEC) and '!! ' not in log.getvalue()
    with redirect_stdout(StringIO()) as log:
        batches(DEC, *folders[:2])
        assert len(sales.load_sales(DEC)) == 3
        batches(DEC, *folders[:3])
        assert sales.vouchers_of(DEC) == ([], set())
        assert '撤回' in log.getvalue()
        batches(DEC, *folders)
        assert sales._files(DEC) == [str(files[3])]
        assert len(sales.load_sales(DEC)) == 2
    # 公共函数直接返回的旧文件和扫描表名补回的旧文件都要过滤。独立补件即便同名也要保留。
    other = extra / files[0].name
    shutil.copyfile(files[0], other)
    with (patch.object(sales, 'month_files', return_value=[str(files[0])]),
          patch.object(sales, 'batch_dirs', return_value=list(map(str, [*folders[:3], extra]))),
          patch.dict(common.WITHHELD, {DEC: set(map(str, files[:2]))})):
        assert sales._files(DEC) == [str(other)]


if __name__ == '__main__':
    with tempfile.TemporaryDirectory(dir=ROOT) as tmp, pd.option_context('io.excel.xlsx.writer', 'openpyxl'):
        sys.path.insert(0, str(ROOT/'src'))
        import common
        common.ROOT = tempfile.tempdir = tmp
        common.RAW = str(Path(tmp)/'data'/'raw')
        common.PARSED = str(Path(tmp)/'data'/'parsed')
        import sales, stockin
        raw, parsed = Path(common.RAW), Path(common.PARSED)
        first, extra = raw/'首件', raw/'补件'
        for path in [first, extra, parsed]:
            path.mkdir(parents=True)
        pd.DataFrame([['supplier', '09001', A], ['supplier', '09002', B], ['customer', '09002', B]],
                     columns=['kind', 'code', 'name']).to_csv(parsed/'partners.csv', index=False)
        transit()
        voucher_numbers()
        withdrawn()
    print('OK')
