"""把预测好的流水合成凭证，导出给会计看的 Excel。

用法: python src/generate.py [月份，默认 2026-09]
读 out/pred_<月>.csv（evaluate.py 生成），写 out/AI凭证草稿_<月>.xlsx：
  - 凭证草稿：和亿企代账导出的"凭证序时簿"同样的列
  - 待确认流水：AI 拿不准、必须人看的
  - 和会计实际做账对比：按科目汇总的金额差异
"""
import os, re, sys
import pandas as pd
from common import ROOT, load_vouchers, norm_name
from templates import Templates

MONTH = sys.argv[1] if len(sys.argv) > 1 else '2026-09'
BANK = '10029101 银行存款-中国银行'
REVIEW_SOURCES = {'need-meituan-order', 'unknown', 'keyword', 'history-weak'}


def acct_str(code, name):
    return f'{code} {name}'


REGIONS = ['北京', '上海', '天津', '重庆', '广州', '深圳', '东莞', '佛山', '中山', '珠海', '杭州', '义乌', '温州', '南京',
           '武汉', '长沙', '厦门', '福州', '金华', '汕头', '南通', '西安', '广东', '浙江', '江西', '山东', '安徽', '湖南',
           '河南', '江苏', '福建', '湖北', '烟台', '宁波', '合肥', '苏州', '成都', '惠州', '江门', '湛江', '茂名',
           '清远', '韶关', '揭阳', '潮州', '肇庆', '阳江', '滨州', '青岛', '济南', '郑州', '南昌', '泉州', '无锡', '嘉兴', '台州']
INDUSTRY = ['电子', '商务', '贸易', '商贸', '科技', '实业', '供应链', '食品', '服饰', '用品', '日用', '化妆', '品牌', '管理',
            '发展', '集团', '有限', '股份', '国际', '酒业', '电器', '纺织', '工贸', '百货', '营销', '健康', '信息', '网络']
TEMPLATE_SUMMARY = {'vat_pay': '缴纳增值税及附加税', 'social': '缴纳社保'}
TEMPLATE_NOTE = {'social': '个人/公司部分按上月比例估算，请按社保缴费单核对',
                 'recurring': '按上月拆法估算，金额有变化的行请按发票核对'}


def short_name(full):
    """'示例电子商务有限公司' -> '示例'，用在"支付××货款"的摘要里。"""
    n = re.sub(r'[（(].*?[）)]', '', full)
    for _ in range(3):
        n0 = n
        n = re.sub(r'^[^市省区县]{2,4}?(省|市|自治区|区|县)', '', n)
        for r in REGIONS:
            if n.startswith(r):
                n = n[len(r):]
        if n == n0:
            break
    cut = min([n.find(k) for k in INDUSTRY if n.find(k) > 0] or [len(n)])
    return n[:cut][:4] or full[:4]


def build(pred, templates):
    pred = pred.copy()
    pred['review'] = pred['pred_source'].isin(REVIEW_SOURCES) | (pred['pred_conf'] < 0.8)
    ok = pred[~pred['review']]
    vouchers = []  # (date, summary, [(acct, dr, cr)], 备注)

    def add(date, summary, lines, note=''):
        lines = [l for l in lines if round(l[1], 2) or round(l[2], 2)]
        if lines:
            vouchers.append((date, summary, lines, note))

    # 1) 收到货款：每天一张，周日的并到周一（会计周六上班、周日不上）；同一客户合并一行
    rec = ok[(ok['pred_code'] == '1122') & (ok['amount'] > 0)]
    book_day = rec['date'] + pd.to_timedelta((rec['date'].dt.dayofweek == 6).astype(int), unit='D')
    for d, g in rec.groupby(book_day):
        per = g.groupby('pred_name', sort=False)['amount'].sum()
        add(d, '收到货款', [(BANK, per.sum(), 0)] + [(acct_str('1122', n), 0, a) for n, a in per.items()])
    # 2) 支付货款：按天一张，同一供应商合并一行；摘要用当天第一笔的供应商简称（示例合并规则）
    pay = ok[(ok['pred_code'] == '1123') & (ok['amount'] < 0)]
    for d, g in pay.groupby('date'):
        per = g.groupby('pred_name', sort=False)['amount'].sum().abs()
        first = short_name(g.sort_values('bid')['pred_name'].iloc[0].split('-', 2)[-1])
        add(d, f'支付{first}货款', [(acct_str('1123', n), a, 0) for n, a in per.items()] + [(BANK, 0, per.sum())])
    # 3) 手续费：月底一张
    fee = ok[ok['pred_code'] == '22419001']
    if len(fee):
        a = -fee['amount'].sum()
        add(fee['date'].max(), '支付银行手续费', [(acct_str('22419001', fee['pred_name'].iloc[0]), a, 0), (BANK, 0, a)])
    # 4) 其余：同一天同一对方合一张；能按历史拆多行的就拆
    rest = ok[~ok.index.isin(rec.index) & ~ok.index.isin(pay.index) & ~ok.index.isin(fee.index)]
    for (d, cp, code), g in rest.groupby(['date', 'cp_norm', 'pred_code'], sort=False):
        a = round(abs(g['amount'].sum()), 2)
        inflow = g['amount'].sum() > 0
        r = g.iloc[0]
        lines, method = templates.expand(g) if not inflow else (None, None)
        if lines:
            ls = [(acct_str(c, n), dr, cr) for c, n, dr, cr in lines] + [(BANK, 0, a)]
            add(d, TEMPLATE_SUMMARY.get(method, r.pred_summary), ls, TEMPLATE_NOTE.get(method, ''))
            continue
        other = acct_str(r.pred_code, r.pred_name)
        if inflow:
            add(d, r.pred_summary, [(BANK, a, 0), (other, 0, a)])
        else:
            add(d, r.pred_summary, [(other, a, 0), (BANK, 0, a)])

    vouchers.sort(key=lambda v: v[0])
    rows = []
    for i, (d, s, lines, note) in enumerate(vouchers, 1):
        for j, (acct, dr, cr) in enumerate(lines):
            rows.append({'记账日期': d.strftime('%Y-%m-%d') if j == 0 else '', '凭证号': f'记-{i:03d}' if j == 0 else '',
                         '摘要': s, '科目': acct, '借方金额': round(dr, 2) or None, '贷方金额': round(cr, 2) or None,
                         '备注': note if j == 0 else ''})
    return pd.DataFrame(rows), pred[pred['review']], len(vouchers)


def tidy(path):
    """调列宽、金额加千分位，方便会计直接看。"""
    import openpyxl
    widths = {'说明': [110], '凭证草稿': [12, 9, 22, 50, 14, 14, 40],
              '单据对发票': [22, 32, 14, 36, 13, 30, 60, 13, 34], '缺的资料': [22, 32, 40, 13, 50], '没用上的发票': [24, 12, 9, 40, 13],
              '请核对': [24, 34, 14, 80], '新增往来': [44], '需新增往来': [14, 44, 30],
              '待确认流水': [12, 10, 34, 40, 14, 44, 34], '和会计实际做账对比': [50, 16, 16, 14]}
    wb = openpyxl.load_workbook(path)
    for ws in wb.worksheets:
        for i, wd in enumerate(widths.get(ws.title, [])):
            ws.column_dimensions[chr(65 + i)].width = wd
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, float):
                    cell.number_format = '#,##0.00'
    wb.save(path)


def main():
    pred = pd.read_csv(os.path.join(ROOT, 'out', f'pred_{MONTH}.csv'), keep_default_na=False,
                       dtype={'acct_code': str, 'pred_code': str}, parse_dates=['date'])
    pred['amount'] = pred['amount'].astype(float)
    pred['pred_conf'] = pred['pred_conf'].astype(float)
    lab = pd.read_csv(os.path.join(ROOT, 'data', 'parsed', 'bank_labeled.csv'), keep_default_na=False,
                      dtype={'acct_code': str}, parse_dates=['date'])
    lab['amount'] = lab['amount'].astype(float)
    lab['cp_norm'] = lab['cp_name'].map(norm_name)
    vs = load_vouchers()
    tpl = Templates().fit(lab[lab['date'].dt.strftime('%Y-%m') < MONTH], vs[vs['vid'] < MONTH])
    pred['cp_norm'] = pred['cp_name'].map(norm_name)
    sheet, review, n = build(pred, tpl)

    # 校验：每张凭证借贷平衡
    chk = sheet.assign(v=sheet['凭证号'].replace('', pd.NA).ffill()).groupby('v')[['借方金额', '贷方金额']].sum()
    unbalanced = (chk['借方金额'] - chk['贷方金额']).abs().gt(0.005).sum()

    # 和会计实际做账对比（只看有标准答案的流水）
    has = pred[pred['acct_code'] != '']
    act = has.groupby('acct_name')['amount'].sum().rename('会计实际')
    ai = has[~has['pred_source'].isin(REVIEW_SOURCES)].groupby('pred_name')['amount'].sum().rename('AI草稿')
    cmp_ = pd.concat([act, ai], axis=1).fillna(0)
    cmp_['差额'] = (cmp_['AI草稿'] - cmp_['会计实际']).round(2)
    cmp_ = cmp_.reindex(cmp_['会计实际'].abs().sort_values(ascending=False).index.union(cmp_.index, sort=False))
    cmp_.index.name = '科目'

    rv = review[['date', 'type', 'cp_name', 'purpose', 'amount', 'pred_name', 'pred_source']].rename(columns={
        'date': '日期', 'type': '交易类型', 'cp_name': '对方户名', 'purpose': '用途', 'amount': '金额',
        'pred_name': 'AI猜测科目', 'pred_source': '原因'})
    rv['原因'] = rv['原因'].map({'need-meituan-order': '美团平台付款，流水里看不出真实供应商',
                              'unknown': '没见过的对方，判断不了', 'keyword': '只靠用途关键词猜的',
                              'history-weak': '历史上这个对方记过不同科目'}).fillna('置信度低')

    notes = [f'{MONTH} 模拟凭证草稿，仅供测试。请结合原始资料核对待确认流水。']
    path = os.path.join(ROOT, 'out', f'AI凭证草稿_{MONTH}.xlsx')
    with pd.ExcelWriter(path) as w:
        pd.DataFrame({'说明': notes}).to_excel(w, sheet_name='说明', index=False)
        sheet.to_excel(w, sheet_name='凭证草稿', index=False)
        rv.to_excel(w, sheet_name='待确认流水', index=False)
        cmp_.reset_index().to_excel(w, sheet_name='和会计实际做账对比', index=False)
    tidy(path)
    print(f'{MONTH}: 凭证 {n} 张，借贷不平 {unbalanced} 张，待确认流水 {len(rv)} 笔')
    print(f'对比：科目差额绝对值合计 {cmp_["差额"].abs().sum():,.2f}，有差额的科目 {(cmp_["差额"].abs() > 0.005).sum()} 个 / {len(cmp_)}')
    print('写入', path)


if __name__ == '__main__':
    main()
