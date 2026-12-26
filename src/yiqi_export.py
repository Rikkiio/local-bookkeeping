"""把中行流水转成亿企代账"日记账导入模板"（七列模板），并预测"支付摘要"。

亿企代账导入后按摘要/收支类型 + 对方户名生成凭证，所以 AI 要做的就是：
  1. 把 PDF 流水原样搬进模板（日期、金额、余额、对方户名）
  2. 按示例规则填写"支付摘要"（收到货款 / 支付手续费 / 支付××货款 / 银行互转 ……）

用法:
  python src/yiqi_export.py eval 2026-09     用此前月份的资料预测当月摘要，与示例月参考模板逐行对比
  python src/yiqi_export.py make 2026-09     生成 out/亿企导入_2026-09.xlsx（使用已有模板学习）
"""
import os, re, sys, glob
from collections import Counter, defaultdict
import pandas as pd
import delivery
from common import tax_kind_with_basis, tax_has_previous_month, ROOT, load_bank, load_vouchers, load_partners, norm_name
from common import LOAN, OTHER_TAX, tax_period_info, tax_penalty
from classify import is_verification, explicit_use, DELIVERY, OUTSOURCE, UNRELIABLE
from parse import read_table
from generate import short_name

# 仅为演示指定一个虚构的整额，单位为分。部署时按本单位规则另行设置。
DEMO_DEPOSIT_CENTS = 1_234_500
TEMPLATE_DIR = os.path.join(ROOT, 'data', 'raw', 'yiqi_template')
COLS = ['入账日期', '支付摘要', '收入金额', '支出金额', '余额', '对方户名', '备注']


def _read_template(path):
    t = read_table(path, COLS[:6], ['备注'], amounts=COLS[2:5])
    return t[t['入账日期'].ne('') & t['支付摘要'].ne('')]


def load_templates():
    """会计已经做好的导入模板。按行和中行流水对齐。"""
    out = []
    for f in glob.glob(os.path.join(TEMPLATE_DIR, '*.xlsx')):
        try:
            t = _read_template(f)
        except Exception as e:
            print(f'!! 旧导入模板 {os.path.basename(f)} 读不出来，本次未使用（{e}）')
            continue
        out.append(t)
    return pd.concat(out, ignore_index=True) if out else pd.DataFrame(columns=COLS)


def _template_key(r):
    income = round(r.收入金额 * 100) if pd.notna(r.收入金额) else 0
    expense = round(r.支出金额 * 100) if pd.notna(r.支出金额) else 0
    return r.入账日期, income - expense, round(r.余额 * 100)


def attach_template_labels(bank, tpl):
    """模板行和流水按 (日期, 金额, 余额) 对齐，把会计写的摘要挂到流水上。"""
    m = {_template_key(r): r.支付摘要 for r in tpl.itertuples()}
    bank = bank.copy()
    bank['tpl_summary'] = [m.get((str(r.day), round(r.amount * 100), round(r.balance * 100)), '') for r in bank.itertuples()]
    return bank


class SummaryModel:
    def __init__(self, partners=None):
        self.by_cp = defaultdict(Counter)      # (cp, 方向) -> Counter(摘要)，来自会计模板
        # 门店公司 -> 店名（往来单位名单"门店公司名称"的备注，如 示例超市（西街店））
        self.store = {}
        if partners is not None:
            for r in partners[partners['kind'] == 'customer'].itertuples():
                m = re.search(r'[（(]([^（）()]+店)[）)]', r.remark)
                if m:
                    self.store[r.norm] = m.group(1)
        self.pay_name = {}                     # cp -> '支付××货款'，来自历史凭证摘要

    def fit(self, bank_with_tpl, labeled, vouchers):
        self.first_in = {}                     # 户名 -> 第一次打钱进来是哪一笔
        self.first_deposit_amount = {}                  # 户名 -> 第一次转入约定金额的记录
        for frame in (bank_with_tpl, labeled):
            for r in frame[frame['amount'] > 0].itertuples():
                if getattr(r, 'type', '') != '冲正' and not is_verification(r):
                    key = (r.date, r.bid)
                    self.first_in[r.cp_norm] = min(key, self.first_in.get(r.cp_norm, key))
                    if round(r.amount * 100) == DEMO_DEPOSIT_CENTS:
                        self.first_deposit_amount[r.cp_norm] = min(key, self.first_deposit_amount.get(r.cp_norm, key))
        if 'link_method' in labeled:
            bad = labeled['link_method'].isin(UNRELIABLE)
            bank_with_tpl = bank_with_tpl[~bank_with_tpl['bid'].isin(labeled.loc[bad, 'bid'])]
            labeled = labeled[~bad]
        if 'link_method' in bank_with_tpl:
            bank_with_tpl = bank_with_tpl[~bank_with_tpl['link_method'].isin(UNRELIABLE)]
        self.mt_name = {}
        for r in bank_with_tpl.itertuples():
            co = getattr(self, 'meituan', {}).get(r.bid)
            if co and r.tpl_summary:
                self.mt_name[co] = r.tpl_summary
        for r in bank_with_tpl.itertuples():
            if r.tpl_summary:
                self.by_cp[(r.cp_norm, r.amount > 0)][r.tpl_summary] += 1
        # 历史凭证"支付××货款"：××出现在哪个供应商名字里，就记下这个供应商的叫法
        summ = vouchers.groupby('vid')['summary'].first().fillna('')
        self.pay_count = Counter()
        for vid, g in labeled[labeled['vid'] != ''].groupby('vid'):
            s = summ.get(vid, '')
            m = re.match(r'^支付(.+?)货款', s or '')
            if not m:
                continue
            key = re.sub(r'[（(].*?[）)]', '', m.group(1))
            for cp in g['cp_name'].unique():
                if key and key in cp:
                    self.pay_name[norm_name(cp)] = s.split(',')[0]
                    self.pay_count[norm_name(cp), s.split(',')[0]] += 1
        return self

    def predict(self, r, pred_code, pred_source):
        """r: 一行流水；pred_code: classify.py 预测的科目。返回 (摘要, 来源)。"""
        inflow = r.amount > 0
        if r.type == '冲正':
            return '', 'need-reversal'
        if r.type == '实时缴税' and tax_penalty(r.purpose):
            return tax_penalty(r.purpose), 'tax-penalty'
        if is_verification(r):
            return '打款验证', 'verification'
        use = explicit_use(r)
        if use and use != '收到货款':
            return use, 'keyword'
        if pred_source == 'customer-refund':
            return '货款退回', 'customer-refund'
        if pred_source == 'supplier-refund':
            return '供应商货款退回', 'supplier-refund'
        if r.type in ('收费', '代发收费'):
            return '支付手续费', 'rule'
        if r.type == '实时缴税':
            period, unclear = tax_period_info(r.purpose)
            if unclear:
                return '', 'tax-period'
            m = period or r.date.month
            k, sure = tax_kind_with_basis(r.date, r.amount, r.purpose, r.bid)
            iit_month = period or (m - 3) % 12 + 1
            vat = '增值税及附加税'
            if period and re.search(r'所属|20\d\d', r.purpose):
                vat = f'{period}月份' + vat
            s = {'injury': f'{m}月工伤保险费', 'social': f'{m}月份社保', 'iit': f'{iit_month}月份个税', 'vat': vat}.get(k, '')
            named = re.search(OTHER_TAX, r.purpose) if k == 'other' else None
            if named:
                s = '缴纳' + named[0]
            if '补缴' in r.purpose:
                return '补缴' + (s or '税费'), 'tax-backpay'
            if not sure:
                return s, ('unknown-tax' if tax_has_previous_month(r.date) else 'tax-no-history')
            return s, 'month-template'
        if r.type == 'B2B支付' and '三快' in r.cp_name:
            co = getattr(self, 'meituan', {}).get(r.bid)
            if co:
                return (self.mt_name.get(co) or self.pay_name.get(norm_name(co))
                        or f'支付{short_name(co)}货款'), 'meituan-order'
            return '', 'need-meituan-order'
        if '保证金' in r.purpose or '押金' in r.purpose or round(r.amount * 100) == DEMO_DEPOSIT_CENTS:
            m = re.search(r'([一-鿿]{1,6}店)', r.purpose)
            store = (m.group(1) if m else '') or self.store.get(r.cp_norm, '')
            if '保证金' in r.purpose or '押金' in r.purpose:
                return (f'{store}保证金' if inflow else f'{store}保证金退回'), 'deposit-keyword'

            first, big = self.first_in.get(r.cp_norm), self.first_deposit_amount.get(r.cp_norm)
            fresh = first is None or first[0].to_period('M') >= r.date.to_period('M')
            if fresh and (big is None or big >= (r.date, r.bid)) and '货款' not in r.purpose:
                return '收到货款', 'guess-deposit'
            return '收到货款', 'account'
        if r.type == '代发划转':
            salary = re.search(r'(?<!\d)(0?[1-9]|1[0-2])月份?工资', r.purpose)
            if salary:
                return f'支付{int(salary[1])}月工资', 'month-template'
        if pred_source == 'customer-unclear':
            return '', pred_source
        if pred_source == 'customer-supplier':
            return f'支付{short_name(r.cp_name)}货款', 'short-name-guess'

        if not inflow and 2 <= len(r.cp_name) <= 4 and re.search('报销|出差|差旅|油费|团建|住宿|车费|工伤|经费', r.purpose) and '物料' not in r.purpose:
            return '报销员工各项费用', 'keyword'
        c = self.by_cp.get((r.cp_norm, inflow))
        goods = not inflow and '货款' in r.purpose and not re.search('退|返还|多收', r.purpose)
        if use == '收到货款' and pred_code == '1122' and c and c.most_common(1)[0][0] != use:
            return use, 'account'
        if c and r.cp_norm:
            s, n = c.most_common(1)[0]
            if (n / sum(c.values()) >= 0.6 and not re.search(r'\d+月', s)
                    and ('保证金' not in s or '保证金' in r.purpose)     # 一次性的保证金不能套到以后的货款上
                    and not (goods and re.search(LOAN + '|配送费|外包服务费', s))):   # 以前付过别的，这次写明是货款
                return s, 'template-history'
        if '支付宝' in r.cp_name and not inflow:
            return '银行互转', 'rule'
        if goods and (pred_code or '').startswith(('2241', DELIVERY[0], OUTSOURCE[0])):
            return self.pay_name.get(r.cp_norm) or f'支付{short_name(r.cp_name)}货款', 'short-name-guess'
        if pred_code == '1122' and inflow:
            return '收到货款', 'account'
        if pred_code == '1123' and not inflow:
            if r.cp_norm in self.pay_name:
                return self.pay_name[r.cp_norm], 'voucher-history'
            txt = r.purpose.split('/')[0].strip()
            if re.search('设备|装修|维修|工程', txt):
                return txt, 'bank-purpose'
            return f'支付{short_name(r.cp_name)}货款', 'short-name-guess'
        if pred_code == '1123' and inflow:
            return '供应商货款退回', 'account'
        if pred_code == '1122' and not inflow:
            return '货款退回', 'account'

        m = r.date.month
        if '住房公积金' in r.cp_name:
            return f'{m}月份公积金', 'month-template'
        if r.type == '代发划转':
            return f'支付{(m - 2) % 12 + 1}月工资', 'month-template'
        if r.type == '代发退划':
            return '工资退回', 'month-template'

        pu = r.purpose
        mm = re.findall(r'(\d{1,2})月', pu)
        if '仓储' in pu and '服务' in pu:
            return (f'支付{mm[0]}月外包服务费' if mm else '支付外包服务费'), 'keyword'
        if any(k in pu for k in ('配送费', '快运', '仓储')):
            return '支付示例乙仓配送费', 'keyword'
        if '电信' in r.cp_name and not inflow:
            return '支付本地电信', 'keyword'
        if inflow and any(k in pu for k in ('客诉', '售后', '退货')):
            return '供应商售后退款', 'keyword'
        if '外包' in pu:
            return (f'支付{mm[0]}月外包服务费' if mm else '支付外包服务费'), 'keyword'
        if '体检' in pu:
            return '支付体检费', 'keyword'
        if '物料' in pu and '报销' in pu:
            return '示例乙仓物料费报销', 'keyword'

        person = 2 <= len(r.cp_name) <= 4 and not re.search(r'公司|中心|银行|店', r.cp_name)
        if not inflow and person and ('报销' in pu or not re.search(r'[一-鿿]{2,}', pu)):
            return '报销员工各项费用', ('keyword' if '报销' in pu else 'guess-reimburse')
        if '物业乙' in r.cp_name and mm:
            return f'{mm[-1]}月租金', 'keyword'
        if '物业甲' in r.cp_name:
            w = re.search(r'(\d{1,2})月水电', pu)
            z = re.search(r'(\d{1,2})月租金', pu)
            if w and z:
                return f'仓库{w.group(1)}月水电{z.group(1)}月租金', 'keyword'
        # 银行用途写了中文说明的（如"借款""10月报销"），直接用
        txt = r.purpose.split('/')[0].strip()
        if re.search(r'[一-鿿]{2,}', txt) and not re.search(r'[A-Z]{3,}\d', txt):
            return txt, 'bank-purpose'
        return '', 'need-human'


ORDER_ISSUES = {}   # 流水 bid -> 美团订单上要人看的地方（如订单写的公司和店铺对照表不一样）


def _meituan_details(bank, missed=None):
    """missed: 传一个字典进来，没配上订单的付款会把原因（缺哪个单号）写进去。"""
    from meituan import load_orders, match_orders, missing_company
    payments = bank[(bank['type'] == 'B2B支付') & bank['cp_name'].str.contains('三快')]
    if payments.empty:
        return {}
    try:
        orders = load_orders()
    except Exception as e:
        print(f'!! 美团订单或店铺对照表读不出来，请按待确认表核对美团付款（{type(e).__name__}）')
        return {}
    result = {}
    for month, group in payments.groupby(payments['date'].dt.strftime('%Y-%m')):
        od = orders[orders['paid'].dt.strftime('%Y-%m') == month]
        issues = {}
        hits = match_orders(group, od, issues)
        if missed is not None:
            missed.update({i: why for i, why in issues.items() if i not in hits})
        for bid, hit in hits.items():
            companies = od.loc[hit, 'company'].unique()
            incomplete = [i for i in hit if missing_company(od, i)]
            if len(companies) == 1 and not incomplete:
                shops = dict.fromkeys(f'{od.at[i, "paid"]:%m月%d日} {od.at[i, "店铺"]}' for i in hit)
                result[bid] = (companies[0], '美团订单 ' + '、'.join(shops), issues.get(bid, ''))
            elif incomplete:
                r = group.loc[bid]
                shops = '、'.join(od.loc[incomplete, '店铺'].unique())
                print(f'!! {r.cp_name} {r.date:%Y-%m-%d} {r.amount:,.2f} 元，美团「{shops}」缺公司名，请补店铺对照表')
    return result


def _meituan_by_month(bank):
    return {i: info[0] for i, info in _meituan_details(bank).items()}


def _reversals(bank):
    """按流水顺序找仍未被冲正的原交易，跨月也沿用同一规则。"""
    pending, refs = defaultdict(list), defaultdict(list)
    used, matched, seen_refs = set(), {}, set()
    latest = bank['date'].max() if len(bank) else None
    for r in bank.itertuples():
        amount = round(r.amount * 100)
        if r.type != '冲正':
            ref = str(getattr(r, 'ref', '')).strip().rsplit('/', 1)[-1]
            if ref:
                refs[ref, amount].append(r)
                seen_refs.add(ref)
            if r.cp_norm or (r.purpose and (r.type in ('收费', '代发收费') or '手续费' in r.purpose)):
                pending[r.cp_norm, amount].append(r)
            continue
        text = r.purpose
        pattern = r'(?:冲正(?:原?流水号?)?|原流水号?)\s*[:：#]?\s*([A-Za-z]*\d+)'
        number = re.search(pattern, text) or re.search(pattern, getattr(r, 'memo', ''))
        ref = number[1] if number else ''
        # 短的业务代码如“冲正123/货款”不是九位流水号，旧表也可能给出原流水 P002。
        numbered = ref and (len(ref) > 3 or not ref.isdigit() or (ref, -amount) in refs or '原流水' in text)
        if numbered:
            candidates = refs.get((ref, -amount), [])
            if ref not in seen_refs and len(ref) > 9 and ref.isdigit():
                # 手续费和它的冲正都没有户名，这时比用途
                candidates = [x for x in refs.get((ref[:9], -amount), []) if x.cp_norm == r.cp_norm
                              and (r.cp_norm or (x.purpose and x.purpose in f'{text}/{getattr(r, "memo", "")}'))]
                hint = re.sub(pattern, '', text).strip('/ :：')
                if re.search(LOAN + '|货款|采购', hint):
                    loan = bool(re.search(LOAN, hint))
                    candidates = [x for x in candidates if not re.search(LOAN + '|货款|采购', x.purpose)
                                  or bool(re.search(LOAN, x.purpose)) == loan]
            candidates = [x for x in candidates if x.bid not in used]
            if len(candidates) > 1 and r.cp_norm:
                candidates = [x for x in candidates if x.cp_norm == r.cp_norm] or candidates
        else:
            candidates = [x for x in pending[r.cp_norm, -amount]
                          if x.bid not in used and 0 <= (r.date - x.date).days <= 40]
        if not candidates:
            if numbered:
                old = (r.date.year, r.date.month) != (latest.year, latest.month)      # 老账不反复提
                print(f'{"  （以前的月份）" if old else "!!"} {r.cp_name or "户名空白"} {r.date:%Y-%m-%d} {r.amount:,.2f} 元冲正，'
                      f'未找到能对应的原流水号{ref}，请核对户名、金额和方向')
            continue
        hint = re.sub(pattern, '', text).replace('冲正', '').strip('/ :：')
        if not numbered and not r.cp_norm:
            candidates = [x for x in candidates if x.purpose == hint]
        elif hint and hint not in ('退回', '退款') and len(candidates) > 1:
            exact = [x for x in candidates if x.purpose == hint]
            related = [x for x in candidates if x.purpose and (x.purpose in hint or hint in x.purpose)]
            candidates = exact or related or candidates
        if candidates:
            orig = candidates[-1]
            matched[r.bid] = orig.bid
            used.add(orig.bid)
            if len({(x.cp_norm, x.purpose) for x in candidates}) > 1:
                options = '、'.join(f'流水{x.bid} {x.purpose}' for x in candidates)
                print(f'!! {r.cp_norm} {r.date:%Y-%m-%d} {r.amount:,.2f} 元冲正，暂用流水{orig.bid}，请看一眼候选 {options}')
    return matched


def _apply_forms(month, t, reversed_bids):
    fp = os.path.join(ROOT, 'data', 'parsed', f'费用付款_{month}.csv')
    if not os.path.exists(fp):
        return
    try:
        forms = read_table(fp, ['bid', 'summary'])
        confirmed = {}
        for row, bid, summary in forms.itertuples():
            if not bid.isdecimal():
                raise ValueError(f'第{row}行「bid」列读不出流水编号（{bid!r}）')
            confirmed[int(bid)] = summary
    except (OSError, KeyError, ValueError) as e:
        print(f'!! {os.path.basename(fp)} 费用付款表读不出来，报销摘要未核对，请检查费用凭证草稿（{e}）')
        return
    names = set()
    for i, s in confirmed.items():
        # 社保扣款也在这张表里，按缴税依据核对，不能当作报销单。
        if i not in t.index or t.at[i, 'type'] in ('实时缴税', '冲正') or t.at[i, 'amount'] >= 0:
            continue
        old = t.at[i, 'pred_summary']
        if (t.at[i, 'summary_source'] in ('verification', 'customer-refund', 'need-meituan-order')
                or old == '借款' or (t.at[i, 'summary_source'] == 'keyword'
                                     and old.endswith(('配送费', '外包服务费')))
                or t.at[i, 'type'] == '代发划转'):
            if old != s:
                print(f'!! {t.at[i, "cp_name"]} {t.at[i, "date"]:%Y-%m-%d} {t.at[i, "amount"]:,.2f} 元，'
                      f'按银行用途保留「{old}」，与费用付款表「{s}」不同，请核对')
            continue
        names.add(t.at[i, 'cp_norm'])
        if t.at[i, 'summary_source'] == 'template-history' and any(
                word in old and word in s for word in ('配送费', '外包服务费', '体检', '网络设备', '报销员工各项费用')):
            continue
        t.at[i, 'pred_summary'], t.at[i, 'summary_source'] = s, 'form'
    for i in t.index.intersection(reversed_bids):
        if t.at[i, 'cp_norm'] in names and t.at[i, 'summary_source'] in ('guess-reimburse', 'bank-purpose'):
            t.at[i, 'summary_source'] = 'form'   # 付错又冲正的那一笔


def _predict_month(month, train_before, bank, lab, vs, partners, meituan, matched):
    from classify import Classifier
    bm = bank['date'].dt.strftime('%Y-%m')
    lm = lab['date'].dt.strftime('%Y-%m')
    cut = train_before or '9999-99'
    tr_bank = bank[bm < cut] if train_before else bank
    history = lab[lm < cut] if train_before else lab[lm != month]
    clf = Classifier(partners).fit(history)
    sm = SummaryModel(partners)
    sm.meituan = meituan
    if 'link_method' in lab:
        bad = lab.loc[lab['link_method'].isin(UNRELIABLE), 'bid']
        if len(bad):
            tr_bank = tr_bank.copy()
            tr_bank.loc[tr_bank['bid'].isin(bad), 'tpl_summary'] = ''
    sm.fit(tr_bank, history, vs[vs['vid'] < cut] if train_before else vs)
    test = bank[bm == month]
    pred = clf.predict(lab[lm == month])
    out = []
    evidence = {}
    for r, p in zip(test.itertuples(), pred.itertuples()):
        s, src = sm.predict(r, p.pred_code, p.pred_source)
        use = explicit_use(r)
        if src in ('customer-refund', 'supplier-refund') or (use and use == s):
            old, confidence = clf.from_history(r)
            past = sm.by_cp.get((r.cp_norm, r.amount > 0))
            prior = past.most_common(1)[0][0] if past else ''
            conflict = ('退' not in prior if src.endswith('-refund') else
                        '配送费' not in prior if use.endswith('配送费') else
                        '外包服务费' not in prior if use.endswith('外包服务费') else prior != s)
            if ((old and confidence >= 0.6 and old[0] != p.pred_code)
                    or (prior and conflict)):
                print(f'!! {r.cp_name} {r.date:%Y-%m-%d} {r.amount:,.2f} 元，银行用途「{r.purpose}」'
                      f'与历史不同，先按「{s}」，请核对往来科目')
        out.append((s, src))
        if src == 'template-history':
            evidence[r.bid] = f'以前的导入表里有 {sm.by_cp[r.cp_norm, r.amount > 0][s]} 次这样写'
        elif src == 'voucher-history':
            evidence[r.bid] = f'以前的凭证里有 {sm.pay_count[r.cp_norm, s]} 次这样写'
        elif src == 'account':
            evidence[r.bid] = p.pred_source
        if train_before and r.amount > 0 and r.type != '冲正' and not is_verification(r):
            sm.first_in.setdefault(r.cp_norm, (r.date, r.bid))
            if round(r.amount * 100) == DEMO_DEPOSIT_CENTS:
                sm.first_deposit_amount.setdefault(r.cp_norm, (r.date, r.bid))
    test = test.copy()
    test['pred_summary'] = [o[0] for o in out]
    test['summary_source'] = [o[1] for o in out]
    if not train_before:
        _apply_forms(month, test, [o for i, o in matched.items() if i in test.index])
        test.attrs['evidence'] = evidence
    return test


def _previous_summaries(month, bank):
    """原月已有导入表时按日期、金额、余额、户名核实，避免重跑后流水编号变化。"""
    path = os.path.join(ROOT, 'out', f'亿企导入_{month}.xlsx')
    if not os.path.exists(path):
        return {}
    try:
        book = _read_template(path)
        old = {}
        for r in book.dropna(subset=['支付摘要']).itertuples():
            old[_template_key(r) + (norm_name(r.对方户名),)] = r.支付摘要
        return {r.bid: old.get((str(r.day), round(r.amount * 100), round(r.balance * 100), r.cp_norm))
                for r in bank[bank['date'].dt.strftime('%Y-%m') == month].itertuples()}
    except Exception as e:
        print(f'!! {os.path.basename(path)} 旧中行导入表读不出来，跨月冲正将按原流水重新核对摘要（{e}）')
        return {}


def build(month, train_before=None):
    """train_before: 只用这个月份之前的资料学（做测试用）；None = 用全部已有资料。"""
    bank = attach_template_labels(load_bank(), load_templates())
    lab = pd.read_csv(os.path.join(ROOT, 'data', 'parsed', 'bank_labeled.csv'), keep_default_na=False,
                      dtype={'acct_code': str}, parse_dates=['date'])
    lab['amount'] = lab['amount'].astype(float)
    lab['cp_norm'] = lab['cp_name'].map(norm_name)
    matched = _reversals(bank)
    ORDER_ISSUES.clear()
    orders = _meituan_details(bank, ORDER_ISSUES)
    ORDER_ISSUES.update({i: x[2] for i, x in orders.items() if x[2]})
    args = (train_before, bank, lab, load_vouchers(), load_partners(), {i: x[0] for i, x in orders.items()}, matched)
    test = _predict_month(month, *args)
    test.attrs['orders'] = orders
    test['reversal'] = test['type'] == '冲正'
    previous, calculated = {}, {}
    for i in test.index[test['reversal']]:
        if i not in matched:
            continue
        orig = matched[i]
        if orig in test.index:
            s = test.at[orig, 'pred_summary']
        else:
            m = bank.at[orig, 'date'].strftime('%Y-%m')
            if m not in previous:
                previous[m] = {} if train_before else _previous_summaries(m, bank)
            s = previous[m].get(orig)
            if not s:
                if m not in calculated:
                    calculated[m] = _predict_month(m, *args)
                s = calculated[m].at[orig, 'pred_summary']
        test.at[i, 'pred_summary'] = s
        test.at[i, 'summary_source'] = 'reversal' if s else 'reversal-blank'
    return test


def to_template(df):
    rows = pd.DataFrame({
        '入账日期': df['day'].astype(str),
        '支付摘要': df['pred_summary'],
        '收入金额': df['amount'].where((df['amount'] > 0) ^ df['reversal']),
        '支出金额': (-df['amount']).where((df['amount'] < 0) ^ df['reversal']),
        '余额': df['balance'],
        '对方户名': df['cp_name'].replace('', None),
        '备注': None,
    })
    return rows


def _check_statement(month):
    from parse import check_merged
    fp = os.path.join(ROOT, 'data', 'parsed', '中行流水核对.csv')
    problems = []
    if os.path.exists(fp):
        d = pd.read_csv(fp, dtype=str, keep_default_na=False)
        problems = d.loc[d['月份'] == month, '问题'].tolist()
    bank = load_bank()
    if bank.empty or not bank['date'].dt.strftime('%Y-%m').eq(month).any():
        problems.append(f'{month} 没有读到中行流水')
    for m, cross, msg in check_merged(bank):
        if m == month and not cross and msg not in problems:
            problems.append(msg)
    if problems:
        print(f'!! {month} 中行导入表未生成，请补齐流水后重跑，别用旧表。{problems[0]}')
        raise SystemExit(1)


def main():
    mode, month = sys.argv[1], sys.argv[2]
    if mode == 'eval':
        t = build(month, train_before=month)
        has = t['tpl_summary'] != ''
        ok = t['pred_summary'] == t['tpl_summary']
        cat = lambda s: s.str.replace(r'^支付.+货款.*$', '支付货款', regex=True)
        ok_cat = cat(t['pred_summary']) == cat(t['tpl_summary'])
        lines = [f'{month}：流水 {len(t)}，会计模板里有摘要的 {has.sum()}',
                 f'摘要一字不差 {ok[has].mean():.1%}；类别对（支付××货款算一类） {ok_cat[has].mean():.1%}；AI 留空交给人 {(t["pred_summary"] == "").mean():.1%}',
                 '', '按来源：', t[has].assign(ok=ok, ok_cat=ok_cat).groupby('summary_source')[['ok', 'ok_cat']].agg(['mean', 'size']).to_string(),
                 '', '不一致的例子：',
                 t[has & ~ok][['day', 'type', 'cp_name', 'purpose', 'amount', 'tpl_summary', 'pred_summary', 'summary_source']].head(80).to_string()]
        path = os.path.join(ROOT, 'out', f'eval_yiqi_{month}.txt')
        open(path, 'w', encoding='utf-8').write('\n'.join(lines))
        print('\n'.join(lines[:2]))
    else:
        _check_statement(month)
        t = build(month)
        path = os.path.join(ROOT, 'out', f'亿企导入_{month}.xlsx')
        with delivery.excel_writer(path) as writer:
            to_template(t).to_excel(writer, index=False)
        # 导入文件保持和模板一模一样；要人看的另外列一个表（带行号，方便在导入文件里找）
        round_receipt = (t['amount'] * 100).round().eq(DEMO_DEPOSIT_CENTS) & ~t['reversal']
        need = round_receipt | t['summary_source'].isin(['need-human', 'need-meituan-order', 'guess-deposit', 'deposit-keyword',
                                         'bank-purpose', 'guess-reimburse', 'unknown-tax', 'tax-no-history',
                                         'need-reversal', 'reversal-blank', 'customer-unclear',
                                         'verification', 'tax-penalty', 'tax-backpay', 'tax-period']) | t.index.isin(list(ORDER_ISSUES))
        rv = t[need].assign(导入文件行号=[t.index.get_loc(i) + 2 for i in t[need].index])
        rv = rv[['导入文件行号', 'day', 'type', 'cp_name', 'purpose', 'amount', 'pred_summary', 'summary_source']].rename(columns={
            'day': '日期', 'type': '交易类型', 'cp_name': '对方户名', 'purpose': '银行用途', 'amount': '金额',
            'pred_summary': 'AI 填的摘要', 'summary_source': '原因'})
        rv['原因'] = rv['原因'].map({'need-human': 'AI 判断不了，请填摘要', 'unknown-tax': '缴税，和上月计提数对不上，请确认是什么税', 'need-meituan-order': '美团付款，请按美团订单填供应商',
                                  'tax-no-history': '上个月的凭证还没给，按日期猜的，请确认是什么税',
                                  'verification': '打款验证，请核对账户及是否需要退回',
                                  'tax-penalty': '滞纳金，请单独核对科目，不计入正常税款或社保',
                                  'tax-backpay': '补缴，请核对税费种类和所属月份',
                                  'tax-period': '用途有多个年月，请确认税费所属月份后填写摘要',
                                  'need-reversal': '冲正，前 40 天没有找到对应的原交易，请核对原流水和摘要',
                                  'reversal-blank': '冲正，原交易的摘要还没确定，请一并核对',
                                  'customer-unclear': '以前是客户，这笔付款看不出是退款还是采购，请确认',
                                  'deposit-keyword': '保证金，请确认店名',
                                  'short-name-guess': '新供应商，简称是 AI 起的，可改成您习惯的叫法',
                                  'guess-reimburse': '付给个人、银行用途没写字，AI 按报销处理，请确认',
                                  'bank-purpose': '直接用了银行用途，请确认写法'})
        rv.loc[rv.index.intersection(t.index[round_receipt]), '原因'] = '恰为示例金额，可能是门店保证金，请确认'
        for i in rv.index.intersection(list(ORDER_ISSUES)):
            rv.at[i, '原因'] = ORDER_ISSUES[i]
        for i in t.index[t['summary_source'].isin(['verification', 'tax-penalty', 'tax-backpay', 'tax-period'])]:
            print(f'!! {t.at[i, "cp_name"] or "户名空白"} {t.at[i, "date"]:%Y-%m-%d} '
                  f'{t.at[i, "amount"]:,.2f} 元，{t.at[i, "pred_summary"]}，{rv.at[i, "原因"].split("，", 1)[-1]}')
        with delivery.excel_writer(os.path.join(ROOT, 'out', f'亿企导入_待确认_{month}.xlsx')) as writer:
            rv.to_excel(writer, index=False)
        delivery.save(month, '中行', lambda: delivery.bank_rows(t, need))
        print('写入', path, len(t), '行；待确认', len(rv))


if __name__ == '__main__':
    main()
