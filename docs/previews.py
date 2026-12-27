"""用 demo.py 的全新虚构样本生成 README 表格预览，不读取用户的运行目录。"""
from pathlib import Path
import runpy
from xml.sax.saxutils import escape
from xml.etree import ElementTree

import pandas as pd

HERE = Path(__file__).resolve().parent
WIDTH = 960


def snapshot(name, title, label, columns, rows, highlights=()):
    """按指定列宽排版。负宽度表示金额列，按两位小数右对齐。"""
    assert sum(abs(w) for _, w in columns) == WIDTH
    body = []

    def rect(x, y, width, height, color):
        body.append(f'<rect x="{x}" y="{y}" width="{width}" height="{height}" fill="#{color}"/>')

    def text(x, y, value, color='18354A', size=20, bold=False, right=False):
        anchor = 'end' if right else 'start'
        body.append(f'<text x="{x}" y="{y}" text-anchor="{anchor}" fill="#{color}" '
                    f'font-size="{size}" font-weight="{600 if bold else 400}">{escape(value)}</text>')

    rect(0, 0, WIDTH, 62, '124851')
    text(24, 40, title, 'FFFFFF', 25, True)
    text(WIDTH - 24, 39, label, 'C8EEE9', 19, right=True)
    y = 62
    for i, cells in enumerate([[key for key, _ in columns], *rows]):
        marked = i in highlights
        lines = [[f'{v:,.2f}'] if isinstance(v, (int, float)) else str(v).splitlines() for v in cells]
        height = max(map(len, lines)) * 30 + 20
        bg = 'DDECEF' if not i else 'FFF2D6' if marked else 'FFFFFF' if i % 2 else 'F2F7F9'
        rect(0, y, WIDTH, height, bg)
        if marked:
            rect(0, y, 6, height, 'B65D08')
        x = 0
        for values, (_, width) in zip(lines, columns, strict=True):
            pos = x + 24 if width > 0 else x - width - 24
            for j, value in enumerate(values):
                baseline = y + height // 2 + 7 + 30 * j - 15 * (len(values) - 1)
                text(pos, baseline, value, '713807' if marked else '18354A', 20, not i, width < 0)
            x += abs(width)
        y += height
    svg = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{WIDTH}" height="{y}" viewBox="0 0 {WIDTH} {y}"',
           ' font-family="Arial, Microsoft YaHei, PingFang SC, Noto Sans CJK SC, sans-serif">',
           f'<title>{escape(title)} · {escape(label)}</title>', *body, '</svg>']
    data = '\n'.join(svg) + '\n'
    ElementTree.fromstring(data)
    (HERE / f'{name}.svg').write_text(data, encoding='utf-8', newline='\n')


def main():
    case = runpy.run_path(str(HERE.parent / 'demo.py'), run_name='__main__')['sample']
    bank = pd.read_csv(case.parsed / 'bank_boc.csv', keep_default_na=False)
    bank_review = pd.read_excel(case.out / '亿企导入_待确认_2026-12.xlsx', keep_default_na=False)
    ledger = pd.read_excel(case.out / '亿企导入_支付宝_2026-12.xlsx', keep_default_na=False)
    review = pd.read_excel(case.out / '亿企导入_支付宝_待确认_2026-12.xlsx', keep_default_na=False)
    snapshot('bank', '银行流水 · PDF 解析结果', '示例公户  /  2026 年 12 月  /  元',
             [('日期', 174), ('对方户名', 300), ('用途', 144), ('收支金额', -166), ('余额', -176)],
             [[r.date[:10], r.cp_name or '—', r.purpose or '—', r.amount, r.balance]
              for r in bank.itertuples()], highlights=set(bank_review['导入文件行号'] - 1))

    snapshot('ledger', '支付宝 · 日记账导入表', '2026 年 12 月 12 日  /  元',
             [('行号', 106), ('支付摘要', 212), ('对方户名', 292), ('支出金额', -174), ('余额', -176)],
             [[str(i + 2), r.支付摘要, r.对方户名 or '—', r.支出金额, r.余额]
              for i, r in enumerate(ledger.itertuples())], highlights=set(review['导入文件行号'] - 1))

    def wrap(reason):
        return (reason.replace('请看一眼，', '请看一眼，\n')
                      .replace('，其他候选', '，\n其他候选')
                      .replace('，没有拆卖家', '，\n没有拆卖家'))

    snapshot('review', '支付宝 · 待确认表', '按行号回查导入表  /  元',
             [('导入行号', 136), ('时间', 108), ('金额', -146), ('原因', 570)],
             [[str(r.导入文件行号), r.时间.strftime('%H:%M'), r.金额, wrap(r.原因)]
              for r in review.itertuples()])


if __name__ == '__main__':
    main()
