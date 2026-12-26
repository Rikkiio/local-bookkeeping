"""python -E -X utf8 src/reconcile.py YYYY-MM。只读交付表和会计账，不回写凭证。"""
from collections import Counter, defaultdict
from dataclasses import dataclass
import json
import re
import sys

from openpyxl import Workbook

import delivery as d
from common import LOAN, norm_name
from delivery import BANK, ALIPAY, cents, same
from review_excel import note, table

KINDS = ('中行', '支付宝', '入库', '收入', '费用')
ACCOUNTANT = '看着像会计笔误，请核对'
PROGRAM = '看着像我们的问题，请核对'
UNKNOWN = '请会计看一眼'
REFUND = '退款记法不同'
FEE = '手续费'
CODES = {
    '22419001': '手续费', '22419002': '电信', '22119101': '工资', '22119102': '社保',
    '22119103': '公积金', '12219101': '社保', '22219102': '个税', '19019101': '售后',
    '56029101': '房租水电', '56029003': '房租水电', '56029105': '房租水电',
    '56039101': '利息', '56019002': '费用', '56019004': '费用',
    **{code: '增值税' for code in ('22219101', '22219103', '22219104', '22219105', '22219106')},
}
WORDS = [
    ('退货(?:快递|服务|运)费|寄件退货', '退货运费'),
    ('银行互转|支付宝.*(?:充值|提现)|(?:充值|提现|转入|转出|转到|转给|转).*支付宝', '转支付宝'),
    ('保证金|押金', '保证金'), ('售后|客诉', '售后'), ('手续费|结算费', '手续费'),
    (LOAN + '|借支|贷款', '借款'), ('工资|薪金', '工资'), ('公积金', '公积金'),
    ('社保|社会保险|工伤保险|养老保险|医疗保险', '社保'), ('个人所得税|个税', '个税'),
    ('增值税|附加税|城建税|教育费附加', '增值税'), ('房租|租金|租赁费|水电|水费|电费', '房租水电'),
    ('电信', '电信'), ('利息|结息', '利息'), ('报销', '费用'),
    ('退.*货款|货款.*退|退款|退回货|退货', '退货款'), ('^收.*货款|^收款', '收货款'),
    ('支付.*货款|付.*货款|采购款|支付.+[（(](?:阿里|1688|美团)[）)]', '付货款'),
    ('费用|费$|配送|差旅|外包|体检|设备|物料|办公|招待|快递|装修|维修|固定资产', '费用'),
]


def nature(text, incoming):
    for pattern, name in WORDS:
        if re.search(pattern, text):
            return name
    if '货款' in text:
        return '收货款' if incoming else '付货款'
    return ''


def account_nature(line, incoming):
    code, name = line['acct_code'], line['acct_name']
    if code.startswith('1122') or name.startswith('应收账款'):
        return '收货款' if incoming else '退货款'
    if code.startswith('1123') or name.startswith('预付账款'):
        return '退货款' if incoming else '付货款'
    if code in (ALIPAY, BANK) or '其他货币资金-支付宝' in name:
        return '转支付宝'
    if code.startswith('22419003'):
        return '保证金'
    if code in CODES:
        return CODES[code]
    if code.startswith(('2001', '2501')):
        return '借款'
    if '保证金' in name or '押金' in name:
        return '保证金'
    if code == '2241':
        return '借款'
    if code.startswith(('5601', '5602', '1601')):
        return '房租水电' if nature(name, incoming) == '房租水电' else '费用'
    return nature(name, incoming) or nature(line['summary'], incoming)


def party(line):
    if line.get('aux_name'):
        return line['aux_name']
    name = line['acct_name']
    if line['acct_code'].startswith(('2241', '2001', '2501')) and '-' in name:
        detail = name.rsplit('-', 1)[-1].strip()
        if not re.fullmatch(r'\d+|(?:临时|短期|长期|资金|股东|个人|门店|客户|其他|往来|周转|借款|保证金|押金|款)+', detail):
            return detail
        return ''
    return d.company(name) if '-' in name and line['acct_code'].startswith(('1122', '1123', '1402')) else ''


def account(line):
    text = (line['acct_code'] + ' ' + line['acct_name']).strip()
    other = line.get('aux_name')
    return text + '-' + other if other and other not in text else text


def combined(lines):
    """汇总只显示参与核对的分录，空摘要也不能借用凭证第一行。"""
    if len(lines) == 1:
        return lines[0]
    def join(field):
        return '、'.join(dict.fromkeys(x[field] for x in lines if x.get(field)))
    return dict(lines[0], parts=lines, value=sum(x['value'] for x in lines), vid=join('vid'),
                summary=join('summary'), position=join('position'))


def posting_text(v):
    where = f"第{v['position']}行" if v.get('position') else ''
    summary = f"摘要“{v['summary']}”" if v.get('summary') else '摘要留空'
    return f"{where}记在{account(v)}，{summary}。"


def fee(row):
    return (row.get('交易类型') in ('收费', '代发收费')
            or bool(re.search('手续费|结算费', row['我们写的摘要'])))


def refund_difference(c, v):
    if c.amount <= 0 or c.row.get('交易类型') == '冲正':
        return False
    ours = nature(c.row['我们写的摘要'], True)
    theirs = account_nature(v, True)
    if {ours, theirs} != {'退货款', '售后'}:
        return False
    # 冲预付时仍要确认确实是这家供应商，不能把挂错公司也当成两种记法。
    if theirs == '退货款' and (not v['acct_code'].startswith('1123') or not party(v)
                            or not c.name or not same(c.name, party(v))):
        return False
    c.status = REFUND
    c.why = f'我们按{ours}写，会计按{theirs}记。冲货款还是记售后，由会计定。'
    return True


def mentions(summary, name):
    """只认能在公司名里找到的具体称呼。合并摘要本身不能证明挂错。"""
    if not name:
        return False
    s = re.sub(r'\(.*?\)', '', norm_name(summary))
    match = re.fullmatch(r'(?:支付给?|收到|付给?|收)?(.+?)(?:货款|款项)?', s)
    return bool(match and match[1] not in ('阿里', '美团', '1688', '货款') and match[1] in norm_name(name))


@dataclass
class Check:
    kind: str
    row: dict
    actual: dict = None
    status: str = '没对上凭证'
    who: str = ''
    why: str = ''
    expected: str = ''
    expected_amount: int = None

    @property
    def marked(self):
        return str(self.row['待确认']) in ('是', '1', 'True', '待确认')

    @property
    def amount(self):
        return cents(self.row['金额'])

    @property
    def name(self):
        return self.row.get('订单公司') or self.row['对方户名']

    def match(self, line, why=''):
        self.actual, self.status, self.why = line, '一样', why

    def diff(self, who, why):
        self.status, self.who, self.why = '不一样', who, why
        self.expected = self.name
        self.expected_amount = self.amount

    def detail(self):
        r, v = self.row, self.actual
        ours = r['我们写的摘要'] or '留空'
        if r.get('订单公司') and r['订单公司'] != r['对方户名']:
            ours += '（订单供应商为' + self.name + '）'
        if self.kind == '费用':
            ours += '\n' + describe(json.loads(r['借方']))
        elif r.get('科目'):
            ours += '\n' + r['科目']
        who = self.who
        if self.marked and self.status == '不一样':
            who = '当时请人确认过，' + ('会计记的是' + account(v) if v else '还没找到对应的会计分录')
        return [self.kind, r['日期'], r['对方户名'], self.amount / 100, r.get('银行用途', ''), ours,
                v['summary'] if v else '', account(v) if v else '', v['vid'] if v else '',
                v['value']/100 if v and 'value' in v else None, who, self.why, int(r['导入文件行号'])]


def mismatch(check, actual, why, strong=False):
    other = party(actual)
    order = check.row.get('订单公司')
    if order and other and not same(order, other) and not check.marked:
        merged = '这几笔款合记在一起，' if actual.get('value') != check.amount else ''
        check.diff(ACCOUNTANT, f'订单和付款对得上，供应商是{order}。{merged}凭证' + posting_text(actual))
    elif (not actual.get('merged') and other and not same(check.name, other)
          and mentions(actual['summary'], check.name) and not mentions(actual['summary'], other)):
        check.diff(ACCOUNTANT, f'摘要写的是{check.name}，凭证' + posting_text(actual))
    elif strong and actual.get('link_method') != 'amount-ambiguous':
        check.diff(PROGRAM, why)
    else:
        check.diff(UNKNOWN, why)


def detect_swaps(checks):
    by_voucher = defaultdict(dict)
    for c in checks:
        if c.actual and c.status == '不一样' and c.name and c.actual.get('value') == c.amount:
            other = party(c.actual)
            if other and not same(c.name, other):
                by_voucher[c.actual['vid']][c.name, other] = c
    for pairs in by_voucher.values():
        for (a, b), c in pairs.items():
            other = next((x for (u, v), x in pairs.items() if same(a, v) and same(b, u)), None)
            if other and c.amount != other.amount:
                c.diff(ACCOUNTANT, f'看着像会计笔误，两家金额对调。{a}和{b}在同一张凭证，凭证' + posting_text(c.actual))
                c.expected, c.expected_amount = b, other.amount


def match_bank_lines(group, lines, labels, extra_payments):
    """标签只负责找凭证。先给各家留出自己的分录，再看余下的钱挂在哪里。"""
    free = {i: dict(r, position=str(i), value=cents(r['cr']) - cents(r['dr']))
            for i, r in enumerate(lines, 1) if r['acct_code'] != BANK}
    merged = len({party(v) for v in free.values() if party(v)}) > 1
    for v in free.values():
        v['merged'] = merged

    def own(c, v):
        return c.name and same(c.name, party(v)) and c.amount * v['value'] > 0

    for c in group:
        hits = [i for i, v in free.items() if v['value'] == c.amount and own(c, v)]
        incoming = (c.amount > 0) != (c.row['交易类型'] == '冲正')
        expected = nature(c.row['我们写的摘要'], incoming)
        hit = min(hits, key=lambda i: account_nature(free[i], incoming) != expected, default=None)
        if hit is not None:
            c.match(free.pop(hit))

    # 已逐笔对上的等额从两边同时扣掉。平台订单、直接付款都按实际供应商归到这张凭证。
    for c in group:
        if c.actual or not c.name:
            continue
        ids = [i for i, v in free.items() if own(c, v)]
        if not ids:
            continue
        members = [x for x in group if not x.actual and same(x.name, c.name) and x.amount * c.amount > 0]
        total = sum(x.amount for x in members)
        if c.amount < 0:
            total += sum(value for name, value in extra_payments if same(name, c.name))
        if total == sum(free[i]['value'] for i in ids):
            v = combined([free.pop(i) for i in ids])
            for x in members:
                x.match(v, f'同一张凭证，{c.name}合计 {abs(total)/100:,.2f} 元，和流水相等。')

    # 先找金额能唯一定位的行。两家挂反时各自的实记行都在这里，不能再按标签选最大行。
    demand = Counter(x.amount for x in group if not x.actual)
    for c in group:
        if c.actual:
            continue
        hits = [i for i, v in free.items() if v['value'] == c.amount]
        if len(hits) == demand[c.amount] == 1:
            c.match(free.pop(hits[0]))

    for c in group:
        if c.actual:
            continue
        # 一家几笔合挂到另一家或平台名下。
        members = [x for x in group if not x.actual and same(x.name, c.name) and x.amount * c.amount > 0]
        if len(members) < 2:
            continue
        total = sum(x.amount for x in members)
        hits = [i for i, v in free.items() if v['value'] == total]
        if len(hits) == 1:
            v = free.pop(hits[0])
            for x in members:
                x.match(v)

    # 多家订单也可能合挂到平台一行。只在余下金额完全相等时才能指认这行。
    for incoming in (True, False):
        members = [c for c in group if not c.actual and (c.amount > 0) == incoming]
        remaining = [v for v in free.values() if (v['value'] > 0) == incoming]
        if len(remaining) == 1 and sum(c.amount for c in members) == remaining[0]['value']:
            for c in members:
                c.match(remaining[0])
    for c in group:
        if c.actual:
            continue
        label = labels[d.key(c.row)]
        remaining = [v for v in free.values() if v['value'] * c.amount > 0]
        # 费用加进项税等拆分记法，按对应科目回查本行摘要，平台订单不使用标签科目。
        if not c.row.get('订单公司'):
            specific = [v for v in remaining if not party(v) and account(v) == account(label)]
            if len(specific) == 1:
                c.match(specific[0])
                continue
        if len(remaining) == 1 and not party(remaining[0]) and not c.row.get('订单公司'):
            c.match(remaining[0])
        else:
            c.diff(UNKNOWN, f'{label["vid"]} 里没找到能按公司和金额确定的明细，请核对原凭证。')


def compare_bank(rows, labels, vouchers):
    checks = [Check('中行', row) for row in rows]
    groups = defaultdict(list)
    delivered = {d.key(c.row) for c in checks}
    extra = defaultdict(list)
    for key, label in labels.items():
        # 留底后补来的直接付款只用于核实同一凭证的总数，不增加交付行数。
        if key not in delivered and label.get('vid') and label.get('cp_name') and key[2] < 0:
            extra[label['vid']].append((label['cp_name'], key[2]))
    for c in checks:
        label = labels.get(d.key(c.row), {})
        if (fee(c.row) or label.get('link_method') == 'fee-rule'
                or (not label.get('vid') and label.get('acct_code') == '22419001')):
            c.status, c.why = FEE, '手续费按月合记，不逐笔比。'
        elif not label.get('vid') or label['vid'] not in vouchers:
            c.why = '没有对应的凭证，不算错。'
        else:
            groups[label['vid']].append(c)
    for vid, group in groups.items():
        match_bank_lines(group, vouchers[vid], labels, extra[vid])
        for c in group:
            v, row = c.actual, c.row
            if not v or refund_difference(c, v):
                continue
            incoming = (c.amount > 0) != (row['交易类型'] == '冲正')
            ours = nature(row['我们写的摘要'], incoming)
            if not ours and not incoming and row.get('订单公司'):
                ours = '付货款'
            actual = account_nature(v, incoming)
            other = party(v)
            reasons = []
            if ours == actual and ours in ('借款', '保证金'):
                if ours == '保证金' and not other:
                    # 会计的保证金科目本来就不带公司名，店名只写在摘要里。两边都写了店名又对不上才问
                    mine, theirs = (set(re.findall('[一-鿿]{2,}?店', t)) - {'门店'} for t in (row['我们写的摘要'], v['summary']))
                    if mine and theirs and not any(a in b or b in a for a in mine for b in theirs):
                        c.diff(UNKNOWN, f'保证金的店名不一样，我们写{"、".join(sorted(mine))}，请核对。凭证' + posting_text(v))
                elif not other or not c.name:
                    # 无法验证户名，不能算一致，也不能把未核实的旧统记科目算成错账。
                    c.status = c.who = UNKNOWN
                    c.why = f'{ours}看不出具体公司，请会计看一眼。凭证' + posting_text(v)
                elif not same(c.name, other):
                    certain = (nature(row.get('银行用途', ''), incoming) == ours
                               and labels[d.key(row)].get('link_method') != 'amount-ambiguous')
                    c.diff(ACCOUNTANT if certain else UNKNOWN,
                           f'{ours}流水户名是{c.name}，科目挂在{other}，请核对。凭证' + posting_text(v))
                continue
            if any(account_nature(part, incoming) != actual for part in v.get('parts', ())):
                reasons.append('同一公司合计相等，但分录科目性质不同，请核对各行。')
            if not ours:
                reasons.append('我们留空了。' if not row['我们写的摘要'] else '从我们的摘要看不出这笔是什么款。')
            elif ours != actual:
                reasons.append(f'我们按{ours}写，凭证科目' + (f'是{actual}。' if actual else '看不出是哪类款。'))
            if v['acct_code'].startswith(('1122', '1123')):
                if not other:
                    reasons.append('应收或预付科目没写明细公司。')
                elif not row.get('订单公司') and re.search('三快|美团|1688|阿里巴巴', c.name):
                    reasons.append('缺少订单，无法确认平台背后的供应商。')
                elif not same(c.name, other):
                    reasons.append(f'这笔对应{c.name or "未写户名"}，科目挂在{other}。')
            if reasons:
                strong = bool(ours and actual and ours != actual and labels[d.key(row)].get('link_method') != 'amount-ambiguous')
                mismatch(c, v, ''.join(reasons), strong)
    detect_swaps(checks)
    return checks


def postings(kind, vouchers):
    """取各类凭证中代表往来单位的那一边。支付宝金额与导入表同号，支出为负。"""
    result = []
    for vid, lines in vouchers.items():
        codes = {r['acct_code'] for r in lines}
        if (ALIPAY in codes) != (kind == '支付宝') or (kind != '支付宝' and BANK in codes):
            continue
        summary = next((r['summary'] for r in lines if r['summary']), '')
        stock = any(c.startswith(('1405', '1402')) for c in codes) or re.search('入库|在途|冲暂估|仓$', summary)
        sales = any(c.startswith(('5001', '5051', '6001')) for c in codes) or '收入' in summary
        group = []
        for position, r in enumerate(lines, 1):
            code = r['acct_code']
            amount = cents(r['cr']) - cents(r['dr'])
            if kind == '支付宝':
                if code == ALIPAY:
                    continue
            elif kind == '入库':
                if not (code.startswith('1123') or (code.startswith('1402') and cents(r['cr']))):
                    continue
                if not stock and (sales or not cents(r['cr'])):
                    continue
            else:
                if not code.startswith('1122') or (not sales and (stock or not cents(r['dr']))):
                    continue
                amount = -amount
            group.append(dict(r, value=amount, position=str(position)))
        for r in group:
            r['merged'] = len(group) > 1
        result.extend(group)
    return result


def alipay_type(c):
    s = c.row['我们写的摘要']
    if '售后' in s:
        return '售后'
    if '互转' in s or '充值' in s or nature(s, c.amount > 0) == '转支付宝':
        return '转支付宝'
    return ''


def related(c, v):
    if c.kind == '支付宝':
        if alipay_type(c):
            return account_nature(v, c.amount > 0) == alipay_type(c)
        if not v['acct_code'].startswith(('1123', '1122')):
            return False
    return bool(c.name and same(c.name, party(v)))


def expected_code(c):
    if c.kind == '支付宝':
        incoming = c.amount > 0
        use = nature(c.row['我们写的摘要'], incoming)
        if use == '退货款':
            return '1123' if incoming else '1122'
        if use == '付货款' or (c.row.get('订单公司') and not incoming):
            return '1123'
        if use == '收货款':
            return '1122'
    else:
        match = re.match('1122|1123|1402', c.row.get('科目', ''))
        if match:
            return match[0]
    return ''


def verify_company_account(c):
    """同户同额只是定位，合记也要逐行比科目。付款抵退款可以同走预付。"""
    if c.status != '一样':
        return
    code = expected_code(c)
    v = c.actual
    if not code:
        return
    wrong = [p for p in v.get('parts', [v]) if not p['acct_code'].startswith(code)]
    if wrong:
        if len(wrong) == 1 and 'parts' not in v and c.kind == '支付宝' and refund_difference(c, v):
            return
        title = {'1122': '应收账款', '1123': '预付账款', '1402': '在途物资'}[code]
        why = f'{c.name}金额相同，按“{c.row["我们写的摘要"]}”应记{code} {title}，凭证' + posting_text(wrong[0])
        c.diff(ACCOUNTANT if c.row.get('订单公司') or '阿里' in c.row['我们写的摘要'] else UNKNOWN, why)


def match_combined(checks, free):
    """支付宝先按日再按月。互转按公户科目汇总，付款和退款按带符号的分相加。"""
    for daily in (True, False):
        visited = set()
        for c in checks:
            if c.actual:
                continue
            identity = (alipay_type(c) or norm_name(c.name), c.row['日期'] if daily else '')
            if identity in visited:
                continue
            visited.add(identity)
            same_day = lambda day: not daily or day == c.row['日期']
            group = [x for x in checks if not x.actual and same_day(x.row['日期'])
                     and alipay_type(x) == alipay_type(c) and (alipay_type(c) or same(x.name, c.name))]
            hits = [i for i, v in free.items() if related(c, v)]
            total = sum(x.amount for x in group)
            # 凭证有时隔天才做，先找一行正好等于合计的，再看同日多行。
            exact = sorted((i for i in hits if free[i]['value'] == total),
                           key=lambda i: (not free[i]['acct_code'].startswith(expected_code(c)),
                                          free[i]['date'] != c.row['日期']))
            ids = exact[:1] or [i for i in hits if same_day(free[i]['date'])]
            if not ids or sum(free[i]['value'] for i in ids) != total:
                continue
            v = combined([free.pop(i) for i in ids])
            scope = '当天' if daily else '当月'
            for x in group:
                x.match(v, f'{alipay_type(c) or c.name}{scope}合计 {total/100:,.2f} 元，和凭证相等。')


def match_voucher_totals(checks, free):
    """报异名前再查整张凭证，防止同一公司在凭证中拆行或合记。"""
    for c in checks:
        if c.actual or not c.name:
            continue
        grouped = defaultdict(list)
        for i, v in free.items():
            if related(c, v):
                grouped[v['vid']].append(i)
        for ids in grouped.values():
            total = sum(free[i]['value'] for i in ids)
            members = [c] if c.amount == total else [
                x for x in checks if not x.actual and same(c.name, x.name)
                and c.row.get('凭证号') == x.row.get('凭证号') and related(x, free[ids[0]])]
            if c.kind in ('收入', '入库') and total != sum(x.amount for x in members):
                members = [x for x in checks if not x.actual and same(c.name, x.name)
                           and expected_code(x) == expected_code(c)]
            if total == sum(x.amount for x in members):
                v = combined([free.pop(i) for i in ids])
                for x in members:
                    x.match(v, '同一张凭证里，这家公司的合计相等。')
                break


def check_platform_total(checks, free):
    """支付宝已拆成卖家，凭证仍整笔挂在平台。只加同一流水号拆出的订单。"""
    batches = defaultdict(list)
    for c in checks:
        if not c.actual and c.amount < 0 and c.row.get('订单公司') and c.row.get('流水号'):
            batches[c.row['日期'], c.row['流水号']].append(c)
    for orders in batches.values():
        if len(orders) < 2:
            continue
        total = sum(c.amount for c in orders)
        hits = [i for i, v in free.items() if v['value'] == total
                and re.search('三快|美团|1688|阿里巴巴|平台', party(v))
                and all(not same(c.name, party(v)) for c in orders)]
        if len(hits) == 1:
            v = free.pop(hits[0])
            for c in orders:
                c.match(v)
                mismatch(c, v, '几笔订单合计与平台科目金额相等，请核对供应商。')


def compare_companies(kind, rows, vouchers):
    checks = [Check(kind, r) for r in rows]
    free = dict(enumerate(postings(kind, vouchers)))
    if kind == '支付宝':
        for c in checks:
            if fee(c.row):
                c.status, c.why = FEE, '手续费按月合记，不逐笔比。'
    pending = [c for c in checks if c.status != FEE]
    amounts = defaultdict(list)
    for i, v in free.items():
        amounts[v['value']].append(i)
    for c in pending:
        hits = [i for i in amounts[c.amount] if i in free and related(c, free[i])]
        if hits:
            i = min(hits, key=lambda i: (not free[i]['acct_code'].startswith(expected_code(c)),
                                         free[i].get('vno') != c.row.get('凭证号'), free[i]['date'] != c.row['日期']))
            c.match(free.pop(i))
    if kind == '支付宝':
        match_combined(pending, free)
    match_voucher_totals(pending, free)
    for c in pending:
        verify_company_account(c)
    if kind == '支付宝':
        check_platform_total(pending, free)
    # 已经相同的行不再用。先找同额异名（含两家挂反），再找同名异额。
    for by_amount in (True, False):
        for c in pending:
            if c.actual:
                continue
            if by_amount:
                hits = [i for i in amounts[c.amount] if i in free]
            else:
                hits = [i for i, v in free.items() if related(c, v)]
            if len(hits) > 1:
                hits = [i for i in hits if (free[i].get('vno') == c.row.get('凭证号') and c.row.get('凭证号'))
                        or (kind == '支付宝' and free[i]['date'] == c.row['日期'])]
            if len(hits) != 1:
                continue
            v = free.pop(hits[0])
            c.match(v)
            if by_amount:
                if kind == '支付宝' and refund_difference(c, v):
                    continue
                pay_type = alipay_type(c) if kind == '支付宝' else ''
                mismatch(c, v, f'金额一样，我们按{pay_type or c.name or "户名空白"}记，凭证记在{party(v) or account(v)}。',
                         strong=bool(pay_type and v['acct_code'].startswith(('1123', '1122'))))
            else:
                mismatch(c, v, f'同一家，我们写了 {c.amount/100:,.2f} 元，凭证是 {v["value"]/100:,.2f} 元。')
    detect_swaps(checks)
    for c in pending:
        if not c.actual:
            c.why = '没找到能确定对应的凭证。'
            if kind != '支付宝':
                c.diff(UNKNOWN, '凭证里没找到这家公司和金额，请核对是否漏记或合并了。')
    return checks, list(free.values())


def describe(debits):
    return '，'.join(f'{name} {amount/100:,.2f} 元' for name, amount in debits if amount)


def debit_totals(entries):
    amounts = Counter()
    for name, amount in entries:
        amounts[name.split()[0]] += amount
    return {k: n for k, n in amounts.items() if n}


def compare_expense(rows, labels, vouchers):
    # 一张草稿可能分几次付款，会计也可能合并几张草稿。按共用的凭证号分组，只加一次。
    groups, checks = [], []
    for r in rows:
        c = Check('费用', r)
        checks.append(c)
        ids = {labels.get(tuple(k), {}).get('vid') for k in json.loads(r['付款'])}
        if not ids or not all(i and i in vouchers for i in ids):
            c.why = '没有找到全部付款对应的凭证，不算错。'
            continue
        members = [c]
        for prev, group in groups[:]:
            if ids & prev:
                groups.remove((prev, group))
                ids |= prev
                members += group
        groups.append((ids, members))
    for ids, members in groups:
        lines = [x for vid in sorted(ids) for x in vouchers[vid]]
        actual = [(account(x), cents(x['dr'])) for x in lines if x['acct_code'] != BANK and cents(x['dr'])]
        ours = [item for c in members for item in json.loads(c.row['借方'])]
        paid = sum(cents(x['cr']) - cents(x['dr']) for x in lines if x['acct_code'] == BANK)
        v = dict(vid='、'.join(sorted(ids)), summary='、'.join(dict.fromkeys(
                 x['summary'] for x in lines if x['acct_code'] != BANK and cents(x['dr']) and x['summary'])),
                 acct_code='', acct_name=describe(actual), value=sum(n for _, n in actual))
        for c in members:
            if paid and paid != sum(x.amount for x in members):
                c.why = '这张凭证还涉及别的付款，没法单独比，不算错。'
                continue
            c.match(v)
            if debit_totals(actual) != debit_totals(ours):
                c.diff(UNKNOWN, '同一组银行付款，借方科目或分摊的金额不同。草稿合计为' + describe(ours))
    return checks



def rate(bad, total):
    if not total:
        return '没有可比的行'
    text = f'{bad}/{total}（{bad/total:.2%}）'
    if bad:
        text += f'，约每 {max(1, round(total/bad))} 行有 1 行不同'
    return text


def counts(checks):
    compared = [x for x in checks if x.status in ('一样', '不一样')]
    diff = [x for x in compared if x.status == '不一样']
    hidden = [x for x in diff if not x.marked]
    n = sum(not x.marked for x in compared)
    bad = sum(x.who in (PROGRAM, UNKNOWN) for x in hidden)
    who = Counter(x.who for x in diff)
    return [len(compared), len(compared)-len(diff), len(diff), len(diff)-len(hidden),
            len(hidden), n, rate(bad, n), sum(abs(x.amount) for x in hidden)/100,
            sum(x.status == '没对上凭证' for x in checks), who[PROGRAM], who[ACCOUNTANT], who[UNKNOWN]]


def report(month, results, sources, extras):
    checks = [c for rows in results.values() for c in rows]
    hidden = sorted((c for c in checks if c.status == '不一样' and not c.marked), key=lambda c: -abs(c.amount))
    marked = [c for c in checks if c.marked]
    refunds = [c for c in checks if c.status == REFUND]
    fees = sum(c.status == FEE for c in checks)
    suspected = [c for c in checks if c.who == ACCOUNTANT]
    hidden_typos = sum(not c.marked for c in suspected)
    totals = counts(checks)
    overview = [[k, *counts(results[k]), sources[k]] for k in KINDS]
    main = counts([c for c in checks if c.kind != '费用'])
    expense = counts(results['费用'])
    record = {'月份': month, '没标比了多少': totals[5], '没标却不一样': totals[4],
              '没标的错误率': totals[6], '涉及金额': f'{main[7]:.2f}', **{r[0]: r[7] for r in overview},
              '费用另列（元）': f'{expense[7]:.2f}', '没标像会计笔误': hidden_typos}
    history = d.parsed('对账历史.csv')
    previous = {r['月份']: r for r in d.read(history)}
    previous[month] = record
    rows = [previous[m] for m in sorted(previous)]

    book = Workbook()
    ws = book.active
    ws.title = '结论'
    table(ws, ['项目', '比了多少', '一样', '不一样', '其中标过', '其中没标', '没标比了多少', '没标的错误率',
               '没标不同涉及金额（元）', '没对上凭证', '像我们的错', '像会计笔误', '说不清', '用的哪一版'],
          [13, 13, 11, 12, 14, 14, 15, 38, 20, 15, 14, 14, 12, 35], overview, money=(9,))
    summary = (f'{month} 中行、支付宝、入库和收入没标的行里，能比的有 {main[5]} 行，其中 {main[4]} 行和会计账不一样。'
               f'费用另比了 {expense[5]} 行没标的，其中 {expense[4]} 行不一样。费用和流水可能是同一笔钱。')
    note(ws, 8, summary, 11)
    note(ws, 9, f'不一样的行里，有 {len(suspected)} 行像会计笔误，其中 {hidden_typos} 行事先没标，不算我们的错。'
         '没标的错误率只看没标且能比的行里，有多少“像我们的错”或“说不清”。', 11)
    note(ws, 10, f'退款记法不同 {len(refunds)} 行，共 {sum(abs(c.amount) for c in refunds)/100:,.2f} 元'
         '（冲货款还是记售后，由会计定）', 11)
    note(ws, 11, f'手续费 {fees} 行，按月合记，不逐笔比。手续费、退款记法不同和没对上凭证的行都单列，不算错，也不计入比较行数。', 11)
    more = [f'{k} {len(v)} 行' for k, v in extras.items() if v]
    if more:
        note(ws, 12, '会计账中还有未配到表里的明细（' + '、'.join(more) + '），未算进错误率，请核对是否另记。', 11)
    heads = ['项目', '日期', '对方户名', '金额', '银行用途', '我们写的', '会计记的摘要', '会计记的科目',
             '凭证号', '凭证金额', '更像谁的问题', '为什么', '导入表或草稿行号']
    widths = [11, 15, 29, 16, 24, 35, 30, 40, 22, 16, 25, 45, 15]
    table(book.create_sheet('没标却不一样'), heads, widths, [c.detail() for c in hidden], money=(4, 10), freeze=3)
    answers = {'一样': '对', '不一样': '不一样，请核对', '没对上凭证': '没对上，暂时不知道', UNKNOWN: UNKNOWN,
               REFUND: '退款记法不同，由会计定', FEE: '按月合记，不逐笔比'}
    table(book.create_sheet('标出来过的'), heads + ['当时猜得对不对'], widths + [22],
          [c.detail() + [('当时没填' if not c.row['我们写的摘要'] else answers[c.status])] for c in marked],
          money=(4, 10), freeze=3)
    table(book.create_sheet('会计账里要核对的'),
          ['项目', '凭证号', '公司', '金额', '按资料应挂的公司', '应该是多少', '为什么', '更像谁的问题',
           '会计记的摘要', '会计记的科目', '凭证内第几行'],
          [12, 23, 33, 17, 33, 17, 49, 28, 30, 40, 16],
          [[c.kind, c.actual['vid'], party(c.actual), c.actual.get('value', c.amount)/100, c.expected,
            c.expected_amount/100, c.why, c.who, c.actual['summary'], account(c.actual), c.actual.get('position')]
           for c in suspected], money=(4, 6))
    table(book.create_sheet(REFUND), heads, widths, [c.detail() for c in refunds], money=(4, 10), freeze=3)
    table(book.create_sheet('历次'), list(record), [15, 18, 19, 38, 18] + [37]*5 + [18, 18],
          [[r['月份'], int(r['没标比了多少']), int(r['没标却不一样']), r['没标的错误率'], float(r['涉及金额']),
            *(r[k] for k in KINDS), float(r['费用另列（元）']) if r.get('费用另列（元）') else None,
            int(r['没标像会计笔误']) if r.get('没标像会计笔误') else None] for r in rows], money=(5, 11))
    unclear = [c.detail() for c in checks if c.status == UNKNOWN]
    if unclear:
        note(ws, 13, f'另有 {len(unclear)} 行看不出往来公司，见“{UNKNOWN}”，未计入对错。', 11)
        table(book.create_sheet(UNKNOWN), heads, widths, unclear, money=(4, 10), freeze=3)
    path = d.output('对账结果', month)
    path.parent.mkdir(exist_ok=True)
    book.save(path)
    d.write(history, rows, list(record))
    print(('!! ' if hidden else '') + summary)
    for c in checks:
        if c.who == ACCOUNTANT or c.status == UNKNOWN:
            print(f'!! {c.name or "户名空白"} {c.row["日期"]} {c.amount/100:,.2f} 元，'
                  f'{c.actual["vid"] if c.actual else ""} {c.why}请核对对账结果。')
    print('写入', path)


def run(month):
    vouchers = defaultdict(list)
    for v in d.read(d.parsed('vouchers.csv')):
        if d.book_month(v) == month:
            v['vid'] = v.get('vid') or month + '/' + v['vno']
            v['date'] = d.date(v.get('date'))
            vouchers[v['vid']].append(v)
    if not vouchers:
        print(f'还没有 {month} 的会计账，先不对')
        return
    labels = {d.key(r): r for r in d.read(d.parsed('bank_labeled.csv')) if d.date(r['date']).startswith(month)}
    results, sources, extras = {}, {}, {}
    for k in KINDS:
        path = d.snapshot(month, k)
        if path.exists():
            rows = d.read(path)
            sources[k] = '当时交出去的'
        else:
            rows = d.current(month, k)
            sources[k] = ('用现在的程序重算的，不是当时交出去的' if d.output(d.TITLES[k], month).exists()
                          else '没有交付记录，也没有本月的表')
        if k == '中行':
            results[k] = compare_bank(rows, labels, vouchers)
        elif k == '费用':
            results[k] = compare_expense(rows, labels, vouchers)
        else:
            results[k], extras[k] = compare_companies(k, rows, vouchers)
    report(month, results, sources, extras)


if __name__ == '__main__':
    run(sys.argv[1])
