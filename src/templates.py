"""把一笔（或同一对方的几笔）流水展开成会计习惯的多行凭证。

从历史凭证里学 4 种拆法：
  tax_rate   费用 + 待认证进项税：按这个对方以前的税率拆（外包 6%、配送 9% 等）
  vat_pay    缴纳增值税及附加：附加税按增值税的 3.5% / 1.5% / 1%（小规模减半后的税率）倒推
  social     社保：个人承担部分按上月比例，公司部分里固定的几行照抄，其余放到管理费用
  recurring  每月固定的凭证（公积金、仓库租金水电）：金额不变的行照抄，变的行按上月比例分
拆不出来就返回 None，交给人。
"""
from collections import defaultdict
import pandas as pd

BANK = '10029101'
INPUT_TAX = ('22219001', '应交税费-待认证进项税额')
STD_RATES = [0.01, 0.03, 0.05, 0.06, 0.09, 0.13]
VAT_PARTS = [('22219104', '应交税费-应交城市维护建设税', 0.035),
             ('22219105', '应交税费-应交教育费附加', 0.015),
             ('22219106', '应交税费-应交地方教育费附加', 0.01)]


def r2(x):
    return round(x + 1e-9, 2)


class Templates:
    def fit(self, labeled, vouchers):
        """labeled: 带 vid 的流水；vouchers: 凭证序时簿。只学"一张凭证只对应一个对方"的。"""
        self.hist = defaultdict(list)   # key -> [(month, total, lines)]
        self.rates = {}
        v = vouchers.set_index('vid')
        for vid, g in labeled[labeled['vid'] != ''].groupby('vid'):
            if g['cp_norm'].nunique() != 1 or len(g) > 5:
                continue
            lines = v.loc[[vid]]
            if len(lines) <= 2:
                continue  # 两行的普通凭证不需要模板
            other = lines[lines['acct_code'] != BANK]
            key = self.key(g.iloc[0])
            total = r2(abs(g['amount'].sum()))
            self.hist[key].append((vid[:7], total,
                                   [(r.acct_code, r.acct_name, r2(r.dr), r2(r.cr)) for r in other.itertuples()]))
            tax = other[other['acct_code'] == INPUT_TAX[0]]['dr'].sum()
            if tax and len(other) == 2:
                net = total - tax
                rate = min(STD_RATES, key=lambda s: abs(tax / net - s))
                if abs(tax / net - rate) < 0.002:
                    exp = other[other['acct_code'] != INPUT_TAX[0]].iloc[0]
                    self.rates[key] = (rate, exp['acct_code'], exp['acct_name'])
        return self

    @staticmethod
    def key(r):
        if r['type'] == '实时缴税':
            return ('tax', 'social' if r['date'].day >= 20 else ('iit' if abs(r['amount']) < 10000 else 'vat'))
        return ('cp', r['cp_norm'])

    # ---------- 展开 ----------
    def expand(self, rows):
        """rows: 同一对方、要合成一张凭证的流水（DataFrame）。返回 (lines, 方法) 或 (None, None)。
        lines 不含银行行，为 [(code, name, dr, cr)]。"""
        r0 = rows.iloc[0]
        key = self.key(r0)
        total = r2(abs(rows['amount'].sum()))
        if key == ('tax', 'vat'):
            return self._vat(total), 'vat_pay'
        if key == ('tax', 'social'):
            return self._social(total), 'social'
        hist = sorted(self.hist.get(key, []))
        if key in self.rates:
            rate, code, name = self.rates[key]
            net = r2(total / (1 + rate))
            return [(code, name, net, 0.0), (*INPUT_TAX, r2(total - net), 0.0)], 'tax_rate'
        if len(hist) >= 2:
            same = abs(hist[-1][1] - total) < 0.005
            return self._recurring(hist, total), ('recurring_same' if same else 'recurring')
        return None, None

    @staticmethod
    def _vat_parts(vat_cents):
        """税务局算法（示例计算顺序）：先按全额税率算并四舍五入到分，再减半、舍去分以下。"""
        out = []
        for c, n, half_rate in VAT_PARTS:
            full = round(vat_cents * half_rate * 2)      # 全额税率，单位分
            out.append((c, n, (full // 2) / 100, 0.0))
        return out

    def _vat(self, total):
        """返回 lines；金额凑不平（比如当月还交了印花税）就返回 None 交给人。"""
        t = round(total * 100)
        guess = round(t / (1 + sum(p for *_, p in VAT_PARTS)))
        for v in sorted(range(guess - 10, guess + 11), key=lambda x: abs(x - guess)):
            parts = self._vat_parts(v)
            if v + round(sum(p[2] for p in parts) * 100) == t:
                return [('22219101', '应交税费-未交增值税', v / 100, 0.0)] + parts
        return None

    def _social(self, total):
        hist = sorted(self.hist.get(('tax', 'social'), []))

        normal = [h for h in hist
                  if abs(sum(l[3] for l in h[2] if l[0] == '22119102') - sum(l[2] for l in h[2] if l[0] == '22119102')) < 0.005]
        if not normal:
            return None
        _, t0, lines = normal[-1]
        personal0 = sum(l[2] for l in lines if l[0] == '12219101')
        personal = r2(total * personal0 / t0)
        company = r2(total - personal)
        # 固定的公司部分行（连续两个月金额一样的费用行）照抄，其余进最大的那行
        exp = [l for l in lines if l[0].startswith('5')]
        fixed = self._fixed_amounts(hist)
        out, used = [], 0.0
        big = max(exp, key=lambda l: l[2])
        for l in exp:
            if l is big:
                continue
            amt = l[2] if l[2] in fixed else r2(l[2] * company / sum(e[2] for e in exp))
            out.append((l[0], l[1], amt, 0.0))
            used += amt
        out.insert(0, (big[0], big[1], r2(company - used), 0.0))
        return out + [('22119102', '应付职工薪酬-社会保险费', 0.0, company),
                      ('22119102', '应付职工薪酬-社会保险费', company, 0.0),
                      ('12219101', '其他应收款-社保个人承担', personal, 0.0)]

    @staticmethod
    def _fixed_amounts(hist):
        seen = [set(l[2] or l[3] for l in lines) for _, _, lines in hist]
        return set.intersection(*seen) if len(seen) >= 2 else set()

    def _recurring(self, hist, total):
        _, t0, lines = hist[-1]
        if abs(t0 - total) < 0.005:
            return list(lines)
        fixed = self._fixed_amounts(hist)
        var = [l for l in lines if (l[2] or l[3]) not in fixed]
        if not var or any(l[3] for l in lines):
            return None  # 有贷方行的复杂凭证，不硬拆
        fixed_sum = sum(l[2] for l in lines if l[2] in fixed)
        rest = r2(total - fixed_sum)
        base = sum(l[2] for l in var)
        out, used = [], 0.0
        for l in lines:
            if l[2] in fixed:
                out.append(l)
            elif l is var[-1]:
                out.append((l[0], l[1], r2(rest - used), 0.0))
            else:
                a = r2(l[2] * rest / base)
                used += a
                out.append((l[0], l[1], a, 0.0))
        return out
