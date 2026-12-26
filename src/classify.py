"""给每笔流水预测会计科目（含往来单位明细）。

判断顺序（越靠前越可靠）：
  1. 明确用途和固定规则：借款、货款、仓储服务、配送、工资、缴税等
  2. 查历史：同一个对方户名 + 同一方向，以前记到哪个科目
  3. 查往来单位名单：门店客户 → 应收账款-该客户；供应商 → 预付账款-该供应商
  4. 摘要关键词：保证金、配送费、租金……
  5. 都判断不了 → 交给人（以后可以交给大模型）
"""
import re
from collections import Counter, defaultdict
import pandas as pd
from common import LOAN, norm_name, tax_kind_with_basis

FEE = ('22419001', '其他应付款-模拟银行东城支行', '支付银行手续费')
ALIPAY = ('10129101', '其他货币资金-支付宝', '银行互转')
SALARY = ('22119101', '应付职工薪酬-职工工资', '支付工资')
VAT = ('22219101', '应交税费-未交增值税', '缴纳税费')
IIT = ('22219102', '应交税费-应交个人所得税', '缴纳个税')
SOCIAL = ('22119102', '应付职工薪酬-社会保险费', '缴纳社保')
FUND = ('22119103', '应付职工薪酬-住房公积金', '缴纳公积金')
DEPOSIT = ('224190030099', '其他应付款-保证金-门店', '门店保证金')
DELIVERY = ('56019002', '销售费用-配送费', '支付配送费')
OUTSOURCE = ('56019004', '销售费用-外包服务费', '支付外包服务费')
UNRELIABLE = ('amount-ambiguous', 'amount-swapped')
RENT = ('56029003', '管理费用-租赁费', '支付租金')
INTEREST = ('56039101', '财务费用-利息费用', '收到利息')
TELECOM = ('22419002', '其他应付款-示例电信服务商', '支付电信费用')
OFFICE_RENT = ('56029101', '管理费用-房租', '支付办公室房租')

NAME_FIX = {}  # 如需维护往来别名，请在独立的本地副本中配置。


def label_key(acct_code, acct_name):
    """比较用的标签：科目编码 + 明细名称。"""
    return f'{acct_code}|{acct_name}'


def customer_payment(purpose, supplied):
    if re.search('退|转错|多转|返还', purpose):
        return 'customer-refund'
    if supplied or re.search('采购|货款', purpose):
        return 'customer-supplier'
    return 'customer-unclear'


def explicit_use(r):
    """只认本笔写明的用途，不能从承运人名字、物料费或仓库名猜运费。"""
    p = r.purpose
    if re.search(LOAN, p):
        return '借款'
    if r.amount < 0:
        if re.search('仓储[^/]{0,6}服务|外包(?:服务)?费', p):
            m = re.search(r'(?<!\d)(0?[1-9]|1[0-2])月份?', p)
            return f'支付{m[1]}月外包服务费' if m else '支付外包服务费'
        if re.search('配送(?:服务)?费|快运(?:服务)?费', p):
            return '支付示例乙仓配送费'
    if r.amount > 0 and '货款' in p and not re.search('退|返还|保证金|押金|售后|客诉', p):
        return '收到货款'
    return ''


def is_verification(r):
    if re.search('验证|绑定|打款认证', getattr(r, 'purpose', '')):
        return True
    # 一元以内、写得出对方是谁的，才像验证款；几毛钱的代发手续费、结息不是
    return (0 < abs(round(r.amount * 100)) <= 100 and bool(str(getattr(r, 'cp_name', '')).strip())
            and getattr(r, 'type', '') not in ('收费', '代发收费', '结息', '实时缴税', '冲正'))


class Classifier:
    def __init__(self, partners):
        self.history = defaultdict(Counter)       # (cp_norm, 方向) -> Counter(label)
        self.cust = {}                            # cp_norm -> 客户编码/名称
        self.supp = {}
        for r in partners.itertuples():
            if r.kind == 'customer':
                self.cust[r.norm] = r
            elif r.kind == 'supplier':
                self.supp[r.norm] = r
        self.aux_code = {}                        # (科目, 往来名称) -> 历史凭证里的完整科目名
        self.meituan = {}
        self.month_suppliers = {}

    def fit(self, labeled):
        if 'link_method' in labeled:
            labeled = labeled[~labeled['link_method'].isin(UNRELIABLE)]
        # 越近的月份权重越大：会计中途改了做法（比如"房租"改成"租赁费"）时跟着最新的走
        months = sorted(labeled['date'].dt.strftime('%Y-%m').unique())
        w = {m: 1 + 2 * i for i, m in enumerate(months)}
        self.name_acct = {}                       # cp_norm -> 历史上用过的往来明细科目（应收/预付）
        self.deposit_codes = {r.acct_name: r.acct_code for r in labeled.itertuples()
                              if r.acct_code.startswith('2241900300') and r.acct_code != DEPOSIT[0]}
        for r in labeled.itertuples():
            if not r.acct_code:
                continue
            d = 'in' if r.amount > 0 else 'out'
            self.history[(r.cp_norm, d)][(r.acct_code, r.acct_name, r.summary)] += w[r.date.strftime('%Y-%m')]
            if r.acct_code in ('1122', '1123'):
                self.name_acct[(r.cp_norm, r.acct_code)] = r.acct_name
        return self

    def deposit(self, r):
        """示例按门店建立保证金明细，找不到原明细时退回到通用科目。"""
        name = f'其他应付款-保证金-{r.cp_name}'
        code = self.deposit_codes.get(name)
        if code:
            return (code, name, '门店保证金' if r.amount > 0 else '保证金退回')
        if r.amount > 0:
            return ('22419003新增', name, '门店保证金')   # 新公司要先在亿企里加明细科目
        return DEPOSIT[0], DEPOSIT[1], '保证金退回'

    # ---------- 各层判断 ----------
    def rule(self, r):
        t, cp, p = r.type, r.cp_name, r.purpose + r.memo
        if t in ('收费', '代发收费'):
            return FEE
        if t == '代发划转':
            return SALARY
        if '支付宝' in cp and r.amount < 0:
            return ALIPAY
        if t == '实时缴税':
            kind, sure = tax_kind_with_basis(r.date, r.amount, r.purpose, r.bid)
            if sure:
                return {'social': SOCIAL, 'injury': SOCIAL, 'iit': IIT, 'vat': VAT}.get(kind)
            return None
        if '住房公积金' in cp:
            return FUND
        if '中国电信' in cp and r.amount < 0:
            return TELECOM
        if '物业乙' in cp and r.amount < 0:
            return OFFICE_RENT
        if t == '结息':
            return INTEREST
        return None

    def from_history(self, r):
        d = 'in' if r.amount > 0 else 'out'
        c = self.history.get((r.cp_norm, d))
        if not c:
            return None, 0.0
        (lab, n), total = c.most_common(1)[0], sum(c.values())
        return lab, n / total

    def from_partners(self, r):
        cp = r.cp_norm
        # 历史上已经用过的明细科目优先（名单里有重名、重复编码的情况）
        order = [('1122', '收到货款' if r.amount > 0 else '货款退回'),
                 ('1123', '供应商货款退回' if r.amount > 0 else '支付货款')]
        if r.amount < 0:  # 付出去的钱优先当供应商（有的公司既是客户又是供应商）
            order.reverse()
        for code, summ in order:
            if (cp, code) in self.name_acct:
                return (code, self.name_acct[(cp, code)], summ)
        if r.amount > 0 and cp in self.cust:
            c = self.cust[cp]
            return ('1122', f'应收账款-{c.code}-{c.name}', '收到货款')
        if r.amount < 0 and cp in self.supp:
            s = self.supp[cp]
            return ('1123', f'预付账款-{s.code}-{s.name}', '支付货款')
        if r.amount > 0 and cp in self.supp:
            s = self.supp[cp]
            return ('1123', f'预付账款-{s.code}-{s.name}', '供应商货款退回')
        if r.amount < 0 and cp in self.cust:
            c = self.cust[cp]
            return ('1122', f'应收账款-{c.code}-{c.name}', '货款退回')
        return None

    def keyword(self, r):
        p = r.purpose
        if '保证金' in p or '押金' in p:
            return DEPOSIT
        if '配送费' in p or '快运' in p:
            return DELIVERY
        if '租金' in p:
            return RENT
        return None

    def predict_one(self, r):
        if r.type == '冲正':
            return None, 'unknown', 0.0  # 导出时按原交易处理
        if is_verification(r) and '滞纳金' not in r.purpose:
            return ('', '', '打款验证'), 'verification', 0.0
        cp = r.cp_norm
        use = explicit_use(r)
        if use == '借款':
            return ('2241', f'其他应付款-{r.cp_name}', use), 'keyword', 0.7
        if use.endswith('外包服务费'):
            return (*OUTSOURCE[:2], use), 'keyword', 0.8
        if use.endswith('配送费'):
            return DELIVERY, 'keyword', 0.8
        if use == '收到货款' and (cp in self.cust or (cp, '1122') in self.name_acct):
            old, conf = self.from_history(r)
            if old and old[0] == '1122' and conf >= 0.6:
                return old, 'history', conf
            name = self.name_acct.get((cp, '1122'))
            if not name:
                c = self.cust[cp]
                name = f'应收账款-{c.code}-{c.name}'
            return ('1122', name, use), 'partners', 0.8
        special = re.search('保证金|押金|客诉|售后', r.purpose)   # "保证金退回""售后退款"有各自的记法，不算退货款
        if r.amount < 0 and not special and customer_payment(r.purpose, False) == 'customer-refund':
            if cp in self.cust or (cp, '1122') in self.name_acct:
                name = self.name_acct.get((cp, '1122'))
                if not name:
                    c = self.cust[cp]
                    name = f'应收账款-{c.code}-{c.name}'
                return ('1122', name, '货款退回'), 'customer-refund', 0.8
        if r.amount > 0 and not special and '退' in r.purpose and (cp in self.supp or (cp, '1123') in self.name_acct):
            name = self.name_acct.get((cp, '1123'))
            if not name:
                s = self.supp[cp]
                name = f'预付账款-{s.code}-{s.name}'
            return ('1123', name, '供应商货款退回'), 'supplier-refund', 0.8
        lab = self.rule(r)
        if lab:
            return lab, 'rule', 1.0
        if r.type == '实时缴税':   # 和计提数、社保都对不上的税，交给人
            return None, 'unknown', 0.0

        if r.type == 'B2B支付' and '三快' in r.cp_name:
            co = self.meituan.get(r.bid)
            if co:
                lab = self.from_partners(r._replace(cp_norm=norm_name(co), amount=-abs(r.amount)))
                if lab:
                    return (lab[0], lab[1], '支付货款'), 'meituan-order', 0.85
            return None, 'need-meituan-order', 0.0
        # 保证金：同一个门店既有货款也有保证金，关键词优先于历史
        if ('保证金' in r.purpose or '押金' in r.purpose):
            return self.deposit(r), 'keyword', 0.8
        if (r.amount < 0 and '借款' not in r.purpose and (cp in self.cust or (cp, '1122') in self.name_acct)
                and (cp, '1123') not in self.name_acct
                and (cp not in self.supp or self.supp[cp].code == '(新增)' or (cp, '1122') in self.name_acct)):
            from new_partners import month_suppliers
            month = r.date.strftime('%Y-%m')
            if month not in self.month_suppliers:
                self.month_suppliers[month] = month_suppliers(month)
            role = customer_payment(r.purpose, cp in self.month_suppliers[month])
            if role == 'customer-supplier':
                s = self.supp.get(cp)
                code, name = (s.code, s.name) if s else ('(新增)', r.cp_name)
                return ('1123', f'预付账款-{code}-{name}', '支付货款'), role, 0.8
            return None, role, 0.0
        # 租金、水电、配送费这类用途写得很清楚的，先看关键词再看往来名单
        if any(k in r.purpose for k in ('租金', '水电', '配送费', '快运', '体检')):
            lab, conf = self.from_history(r)
            if lab and conf >= 0.6:
                return lab, 'history', conf
            lab = self.keyword(r)
            if lab:
                return lab, 'keyword', 0.6
        # 供应商退回的客诉/售后小钱：待处理财产损溢-售后
        if r.amount > 0 and any(k in r.purpose for k in ('客诉', '售后')):
            return ('19019101', '待处理财产损溢-售后', '供应商售后退款'), 'keyword', 0.8
        lab, conf = self.from_history(r)
        # 同一个供应商以前也可能报过办公费，不能让那笔费用盖过本次的采购货款。
        if (lab and lab[0] != '1123' and r.amount < 0 and cp in self.supp
                and '采购货款' in r.purpose and customer_payment(r.purpose, False) == 'customer-supplier'):
            return self.from_partners(r), 'partners', 0.8
        # 历史上只交过保证金的门店，之后打来的是货款，不能照搬保证金
        if lab and lab[0].startswith('22419003') and '保证金' not in r.purpose:
            lab, conf = None, 0.0
        if lab and conf >= 0.6:
            return lab, 'history', conf
        lab2 = self.from_partners(r)
        if lab2:
            return lab2, 'partners', 0.8
        if lab:
            return lab, 'history-weak', conf
        lab = self.keyword(r)
        if lab:
            return lab, 'keyword', 0.5
        # 名单和历史里都没有的公司：第一次打钱进来的公司先记应收（新开门店）；付出去写"货款"的记预付
        if r.type not in ('实时缴税', '代发退划', '冲正') and re.search(r'公司|行|店|部|厂|中心|坊', r.cp_name):
            if r.amount > 1 and '验证' not in r.purpose:
                return ('1122', f'应收账款-(新增)-{r.cp_name}', '收到货款'), 'new-store', 0.7
            if r.amount < 0 and '退' in r.purpose:
                return ('1122', f'应收账款-(新增)-{r.cp_name}', '货款退回'), 'new-store', 0.7
            if r.amount < 0 and '货款' in r.purpose:
                return ('1123', f'预付账款-(新增)-{r.cp_name}', '支付货款'), 'new-supplier', 0.7
        return None, 'unknown', 0.0

    def predict(self, df):
        out = [self.predict_one(r) for r in df.itertuples()]
        df = df.copy()
        df['pred_code'] = [o[0][0] if o[0] else '' for o in out]
        df['pred_name'] = [NAME_FIX.get(o[0][1], o[0][1]) if o[0] else '' for o in out]
        df['pred_summary'] = [o[0][2] if o[0] else '' for o in out]
        df['pred_source'] = [o[1] for o in out]
        df['pred_conf'] = [o[2] for o in out]
        return df
