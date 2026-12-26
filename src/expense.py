"""示例乙仓报销单（支付证明单 .xls）→ 报销凭证的拆分建议。

示例费用分类规则：
  货拉拉            → 销售费用-配送费 + 待认证进项税（9%）
  药品（藿香正气、感冒灵等） → 管理费用-职工福利费
  纸巾、灭火器、冰凉贴      → 管理费用-办公费
  监控                → 固定资产-网络摄像机
  搬运车、搬运设备          → 固定资产-搬运设备
  其余耗材（打印纸、扎带、打包袋、小刀、马甲……） → 销售费用-低值易耗品
用法: python src/expense.py 2026-09
"""
import glob, os, re, sys
from collections import defaultdict
import pandas as pd
import common
from common import ROOT, norm_name
from vision_ocr import num, photo_table, table_rows


def photo_issues(f):
    """同一张单只要有一行没通过，整张都要回去看原图。"""
    issues = {}
    for ph, rows in f.groupby('照片', sort=False):
        states = rows['自检'] if '自检' in rows else ['']
        bad = [str(s or '没有自检结果') for s in states if s != '通过']
        if pd.to_numeric(rows['金额'], errors='coerce').isna().any() and not bad:
            bad = ['明细金额没有读出来']
        if bad:
            msg = '；'.join(dict.fromkeys(bad))
            msg = re.sub(r'明细加总 (\d+(?:\.\d+)?)\s*≠\s*合计小写 (\d+(?:\.\d+)?)',
                         lambda m: f'明细加总 {float(m[1]):.2f}，合计 {float(m[2]):.2f}', msg)
            issues[ph] = f'照片认得不准：{msg}，请看原图'
    return issues

RULES = [
    (('货拉拉',), ('56019002', '销售费用-配送费'), 0.09),
    (('退货运费', '快运'), ('56019002', '销售费用-配送费'), 0),
    (('节日配送', '中秋'), ('56029102', '管理费用-办公费'), 0),
    (('腾讯会议', '会员费'), ('56029102', '管理费用-办公费'), 0),
    (('差旅', '出差'), ('56029103', '管理费用-差旅费'), 0),
    (('藿香', '感冒', '药', '工伤', '探望', '慰问', '水果'), ('56029002', '管理费用-职工福利费'), 0),
    (('团建', '体检'), ('56029002', '管理费用-职工福利费'), 0),
    (('招待',), ('56029104', '管理费用-业务招待费'), 0),
    (('外包', '仓储托管'), ('56019004', '销售费用-外包服务费'), 0),
    (('网络设备',), ('16019001', '固定资产-网络摄像机'), 0),
    (('卡板',), ('56019003', '销售费用-低值易耗品'), 0),
    (('示例物流', '配送', '运送'), ('56019002', '销售费用-配送费'), 0),
    (('住宿', '车费'), ('56029103', '管理费用-差旅费'), 0),
    (('纸巾', '冰凉贴'), ('56029102', '管理费用-办公费'), 0),
    (('监控',), ('16019001', '固定资产-网络摄像机'), 0),
    (('搬运车', '搬运设备'), ('16019002', '固定资产-搬运设备'), 0),
]
DEFAULT = ('56019003', '销售费用-低值易耗品')
INPUT_TAX = ('22219001', '应交税费-待认证进项税额')


def rule_account(text):
    return next((acct for keys, acct, _ in RULES if any(k in text for k in keys)), None)


def product_tags(text):
    """只用具体商品或明确的同类词。物料、办公用品、商家名称等不能证明两行配反。"""
    families = ('纸巾|抽纸|面巾纸|卫生纸|生活用纸', '卡板|托盘|木制品', '胶带|封箱胶', '扎带', '打印纸|复印纸',
                '冰凉贴', '体检', '药品|感冒|藿香', '摄像|监控|录像机|网络设备', '搬运设备|搬运车',
                '住宿|客房', '机票|航空旅客', '火车票|铁路客运', '油费|汽油|柴油|加油', '仓储|外包',
                '货拉拉|运输|物流|配送|快运|运费|快递|收派', '餐饮|餐费|工作餐', '会员费|腾讯会议',
                '房租|房屋租赁|租金', '供电|电费|水费|水冰雪|自来水')
    return {word for word in families if re.search(word, text)}


def read_form(path):
    items = []
    try:
        x = pd.read_excel(path, sheet_name='支付证明单', header=None, dtype=str, keep_default_na=False)
        cols = ['费用类别', '用途说明', '报销金额']
        data = table_rows(x.values.tolist(), cols, aliases={'金额': '报销金额', '用途': '用途说明', '报销金额(元)': '报销金额', '报销金额（元）': '报销金额'})
        for n, r in data.iterrows():
            if re.match('合计|总计', r['费用类别']):
                break
            amount = num(r['报销金额'])
            if amount is None:
                if r['用途说明'] or r['报销金额'] not in ('', '-'):
                    raise ValueError(f'第{n}行报销金额列没有读出来')
                continue
            items.append((r['费用类别'], r['用途说明'], amount))
    except Exception as exc:
        print(f'!! {os.path.basename(path)} 支付证明单无法使用，请核对原表（{exc}）')
        return []
    return items


def load_invoices(month, problems=None):
    """亿企"进项发票"导出的清单。只有专票（有"有效税额"）才抵扣。返回 [(销方, 项目, 价税合计, 有效税额)]。"""
    fs = glob.glob(os.path.join(ROOT, 'data', 'raw', '**', '*进项发票*.xlsx'), recursive=True)
    out = []
    for f in fs:
        try:
            rows = pd.read_excel(f, header=None, keep_default_na=False, dtype=str).values.tolist()
            x = table_rows(rows, '发票号码 入账时间 发票种类 销方名称 购方名称 货物、应税劳务及服务 价税合计 有效税额'.split())
        except Exception as exc:
            msg = f'{month} {os.path.basename(f)} 进项发票表无法使用，请核对原表（{exc}）'
            if problems is not None:
                problems.append(msg)
            print('!! ' + msg)
            continue
        for n, r in x.iterrows():
            if not r['入账时间'].startswith(month):
                continue
            tax, total = num(r['有效税额']), num(r['价税合计'])
            if '专用' not in str(r['发票种类']):
                continue
            reason = ''
            if not r['发票号码']:
                reason = '发票号码列为空'
            elif norm_name(r.get('购方名称')) != norm_name(common.OWN_NAME):
                reason = '购方名称列发票抬头不是我们公司'
            elif total is None:
                reason = '价税合计列没有读出来'
            elif tax is None:
                reason = '专票有效税额没有读出来'
            if reason:
                if problems is not None:
                    problems.append(reason)
                print(f'!! {os.path.basename(f)} 第{n}行 {r["入账时间"]} {r["销方名称"]} 发票 {r["发票号码"]} {r["价税合计"]} 元，{reason}，请核对')
            elif tax:
                out.append((r['销方名称'], r['货物、应税劳务及服务'], total, tax))
    return out


# 专票对不上金额时，按发票项目归到报销单里的哪类费用
INVOICE_KEYS = [(('住宿', '机票', '旅客', '旅行'), ('差旅', '出差')), (('运输',), ('货拉拉', '运费', '物流'))]


def match_invoices(items, invoices, matched=None, context='', claimed=None):
    """每张专票归到一行报销明细：先找价税合计相等的，再按关键词。返回 {明细下标: 税额}。"""
    tax = defaultdict(float)
    options, used, blocked = [], set(), set()
    for i, (cat, desc, amount) in enumerate(items):
        ranks = {j: (bool(seller and norm_name(seller) in norm_name(desc)),
                     bool(product_tags(cat + desc) & product_tags(goods)))
                 for j, (seller, goods, total, _) in enumerate(invoices) if round(amount*100) == round(total*100)}
        if ranks:
            options.append((max(ranks.values()), i, ranks))
    for _, i, ranks in sorted(options, key=lambda x: x[0], reverse=True):
        free = [j for j in ranks if j not in used]
        if not free:
            continue
        best = max(ranks[j] for j in free)
        tied = [j for j in free if ranks[j] == best]
        if len({round(invoices[j][3]*100) for j in tied}) > 1:
            blocked.update(tied)
            choices = '、'.join(f'{invoices[j][0]} {invoices[j][1]} 税额{invoices[j][3]:.2f}' for j in tied)
            print(f'!! {context} {items[i][1]} {items[i][2]:,.2f} 元，同额专票税额不同，暂不抵税，请看一眼 {choices}')
        j = tied[0]
        used.add(j)
        if j not in blocked:
            tax[i] = invoices[j][3]
            if matched is not None:
                matched[i] = invoices[j][1]
    for j, inv in enumerate(invoices):
        if j in used or j in blocked:
            continue
        for ikeys, ckeys in INVOICE_KEYS:
            if any(k in inv[1] for k in ikeys):
                hit = next((i for i in range(len(items)) if any(k in items[i][0] + items[i][1] for k in ckeys)
                            and round(items[i][2] * 100) - round(tax[i] * 100) >= round(inv[2] * 100) - 5000), None)
                if hit is not None:
                    tax[hit] += inv[3]
                    used.add(j)
                break
    if claimed is not None:
        claimed.update(used)
    return tax


def split(items, invoices=None, context='', no_attachments=()):
    """invoices=None：没有发票清单，按规则里的税率估（只有货拉拉 9%）；有清单就只按专票的有效税额抵扣。"""
    per = defaultdict(float)
    tax = 0.0
    matched, claimed = {}, set()
    eligible = [k for k in range(len(items)) if k not in no_attachments]
    inv_tax = match_invoices([items[k] for k in eligible], invoices, matched, context, claimed) if invoices is not None else None
    if inv_tax is not None:
        inv_tax = {eligible[k]: v for k, v in inv_tax.items()}
        matched = {eligible[k]: v for k, v in matched.items()}
    for k, (cat, desc, amt) in enumerate(items):
        text = cat + desc
        for keys, acct, rate in RULES:
            if any(k2 in text for k2 in keys):
                break
        else:
            acct, rate = DEFAULT, 0
            if not re.search('物料|耗材', text):
                acct = rule_account(matched.get(k, '')) or DEFAULT
                print(f'!! {context} {desc} {amt:,.2f} 元，单据用途未认出科目，暂记{acct[1]}，请看一眼')
        if k in no_attachments:
            t = 0
            for j, (seller, goods, total, _) in enumerate(invoices or ()):
                if j not in claimed and round(total*100) == round(amt*100) and product_tags(text) & product_tags(goods):
                    print(f'!! {context} {seller} {amt:,.2f} 元，单子上写附件 0 张，可是有一张金额正好的专票，请看一眼')
        elif inv_tax is not None:
            t = round(inv_tax.get(k, 0.0), 2)
        else:
            t = round(amt / (1 + rate) * rate, 2)   # 会计的算法：先算税额再倒减
        per[acct] += amt - t
        tax += t
    lines = [(c, n, round(v, 2)) for (c, n), v in per.items()]
    if tax:
        lines.append((*INPUT_TAX, round(tax, 2)))
    return lines


def main():
    month = sys.argv[1]
    m = int(month[-2:])
    out = []
    problems = []
    invoices = load_invoices(month, problems)
    if not invoices and not problems:
        invoices = None
    if invoices is None:
        print(f'!! 没有 {month} 的进项发票清单，进项税按税率估算')
    for f in sorted(glob.glob(os.path.join(ROOT, 'data', 'raw', 'batch2', '报销单', f'*{m}月.xls'))):
        items = read_form(f)
        if not items:
            continue
        lines = split(items, invoices, f'{month} {os.path.basename(f)}')
        out.append((os.path.basename(f), sum(a for *_, a in items), lines))
    # 只有照片的月份：用识别出来的明细表（data/parsed/报销单_<月>_照片识别.csv），按付款对象合成一张
    # 优先用本地视觉模型的识别结果，没有再用人工抄录的
    csv = os.path.join(ROOT, 'data', 'parsed', f'报销单_{month}_本地模型识别.csv')
    if not os.path.exists(csv):
        csv = os.path.join(ROOT, 'data', 'parsed', f'报销单_{month}_照片识别.csv')
    if os.path.exists(csv):
        e = photo_table(csv)
        bad = photo_issues(e)
        for ph, why in bad.items():
            print(f'!! {month} {ph} {why}')
        e = e[~e['照片'].isin(bad)].copy()
        e['金额'] = e['金额'].astype(float)
        xls_totals = {round(t * 100) for _, t, _ in out}

        e = e[~(e.groupby('照片')['金额'].transform('sum') * 100).round().isin(xls_totals)]
        for who, g in e.groupby('付款对象', sort=False):
            items = list(zip(g['费用类别'], g['用途说明'], g['金额'].astype(float)))
            no_attachments = {i for i, count in enumerate(g['附件张数']) if count == 0}
            lines = split(items, invoices, f'{month} {who}', no_attachments)
            out.append((f'{who}（照片 {g["照片"].nunique()} 张）', round(g['金额'].sum(), 2), lines))
    with open(os.path.join(ROOT, 'out', f'报销拆分建议_{month}.txt'), 'w', encoding='utf-8') as fh:
        for name, total, lines in out:
            fh.write(f'{name}  合计 {total:,.2f}\n')
            for c, n, a in lines:
                fh.write(f'  借 {c} {n}  {a:,.2f}\n')
            fh.write(f'  贷 10029101 银行存款-中国银行  {total:,.2f}\n')
    print(open(os.path.join(ROOT, 'out', f'报销拆分建议_{month}.txt'), encoding='utf-8').read())


if __name__ == '__main__':
    main()
