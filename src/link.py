"""把每一笔银行流水和会计做的凭证行对应起来，得到"标准答案"标签。

示例规则如下多笔流水合成一张凭证，同一对方单位的多笔合成一行。
所以按 (凭证, 对方行) 去找能凑出这个金额的流水。

输出 data/parsed/bank_labeled.csv：每笔流水加上 vid / acct_code / acct_name / summary / link_method。
"""
import os, re
import pandas as pd
from common import ROOT, LOAN, load_bank, load_vouchers, norm_name

BANK_ACCT = '10029101'
WIN_BEFORE, WIN_AFTER = 25, 5  # 凭证日期前后多少天内找流水


def subset_sum(cands, target_cents, max_n=40):
    """在候选 [(bid, cents)] 里找和为 target 的组合；优先用日期在前的。返回 bid 列表或 None。"""
    cands = cands[:max_n]
    if cands and target_cents == 0:
        return []
    if target_cents > 0 and all(c >= 0 for _, c in cands):
        import math
        target = int(target_cents)
        items = [(bid, int(c)) for bid, c in cands if 0 < c <= target]
        total = sum(c for _, c in items)
        if total < target:
            return None
        if total == target:
            return [bid for bid, _ in items]  # 全部正数加起来才够，不能少任何一单。
        unit = math.gcd(*(c for _, c in items))
        if target % unit:
            return None
        target //= unit
        if target <= 20000000:
            # 第 s 位为 1 表示前面的单能凑到 s 分。每 8 单留一份，回找时只展开一段。
            mask = (1 << (target + 1)) - 1
            bits, blocks = 1, []
            for i, (_, c) in enumerate(items):
                if i % 8 == 0:
                    blocks.append(bits)
                bits |= (bits << (c // unit)) & mask
                if bits.bit_length() > target:
                    break
            else:
                return None
            # 能不用靠后的订单就不用，等同于原来每个金额只保留首次到达的路径。
            hit = []
            while target:
                bits = blocks.pop()
                start = len(blocks) * 8
                before = [bits]
                for _, c in items[start:i]:
                    bits |= (bits << (c // unit)) & mask
                    before.append(bits)
                for j in range(i, start - 1, -1):
                    if not (before[j - start] >> target) & 1:
                        bid, c = items[j]
                        hit.append(bid)
                        target -= c // unit
                i = start - 1
            return hit[::-1]
    # 负数或超大且稀疏的金额仍按原规则处理。
    reach = {0: []}
    for bid, c in cands:
        new = {}
        for s, path in reach.items():
            t = s + c
            if t <= target_cents and t not in reach and t not in new:
                new[t] = path + [bid]
        reach.update(new)
        if target_cents in reach:
            return reach[target_cents]
    return None


def _words(text):
    # 银行常把店名、用途连在一起写，比较连续两个字。家家都有的字样不算线索，只留店名、地名、公司字号这类。
    text = re.sub(r'股份有限公司|有限公司|有限责任公司|公司|个体工商户|支付|收到|退回|货款|保证金|押金|示例乙仓|仓库|门店|其他应付款|预付账款|应收账款|费用|报销', ' ', norm_name(text))
    return {s[i:i+2] for s in re.findall(r'[一-鿿A-Za-z]{2,}', text) for i in range(len(s) - 1)} - {'代付'}


def _ref(r):
    return str(getattr(r, 'ref', '')).strip().rsplit('/', 1)[-1].removesuffix('.0')


def _references(text, known):
    """有“流水”提示的号即使查不到也保留。没有提示只认完整命中的号。"""
    token = r'(?:[A-Za-z0-9]+/)*[A-Za-z]*\d+[A-Za-z0-9]*'
    explicit = rf'流水(?:编号|号码|号)?\s*[:：#]?\s*({token}(?:\s*[和及、,，+]\s*{token})*)'
    result = set()
    for group in re.findall(explicit, text):
        result.update(x.rsplit('/', 1)[-1] for x in re.findall(token, group))
    for number in re.findall(r'(?<![A-Za-z0-9])[A-Za-z]*\d{4,}(?![A-Za-z0-9]|号?分?店)', text):
        if number in known:
            result.add(number)
    return result


def _branches(text):
    return set(re.findall(r'(\d+)号?分?店', text))


def _rank_amount(rows, summary, main, date=None):
    """同额候选按原来的距离、bid 排好。返回并列最优的行。"""
    if len(rows) == 1:
        return rows
    same = len({r.cp_norm for r in rows}) == 1
    code = norm_name(main.get('acct_code'))
    acct = norm_name(main.get('acct_name'))
    hints = ' '.join(norm_name(x) for x in (main['summary'], summary))
    numbers = set(re.findall(r'[A-Za-z]*\d{4,}', hints))
    if not numbers and same and len({r.purpose for r in rows}) == 1:
        return rows[:1]
    words = _words(summary) | _words(main['summary']) | _words(main['aux_name']) | _words(acct)
    details = _words(main['summary']) | _words(main['aux_name']) | _words(acct)
    branches = _branches(hints + ' ' + acct + ' ' + norm_name(main['aux_name']))

    def score(r):
        name = '美团' if r.type == 'B2B支付' and '三快' in r.cp_norm else r.cp_norm
        purpose = norm_name(r.purpose)
        # 借款和采购有时只在科目上有区别。分店名称也可能只出现在明细科目里。
        match = 0
        if re.search(LOAN, purpose):
            match = 1 if code.startswith('2241') or '其他应付款' in acct else -int(code == '1123')
        elif re.search('货款|采购', purpose):
            match = 1 if code in ('1123', '1122') or '预付' in acct else -int(code.startswith('2241'))
        purpose_words = _words(purpose)
        overlap = (len((details | words) & purpose_words) if same else
                   len(words & (_words(name) | purpose_words)))
        # 合并凭证总摘要可能同时写了两家分店，优先看当前对方行。
        line_match = len(details & purpose_words) if same else 0
        if branches and branches & _branches(purpose):
            line_match += 1
        ref = _ref(r)
        has_number = bool(numbers and (ref in numbers or numbers.intersection(re.findall(r'[A-Za-z]*\d{4,}', purpose))))
        dist = r.dist.value if date is None else abs(r.date.value - date)
        company = len(r.cp_norm) >= 6 and r.cp_norm in acct      # 明细科目直接写着这家，如"其他应付款-保证金-××公司"
        return has_number, company, match, line_match, overlap, -dist

    scores = [score(r) for r in rows]
    best = max(scores)
    tied = [r for r, s in zip(rows, scores) if s == best]
    if len({(r.cp_norm, r.purpose) for r in tied}) == 1:
        return tied[:1]
    return tied


def _evidence(r, summary, main, date):
    """同额凭证之间先比号码、分店，再比公司、用途和日期。"""
    acct = norm_name(main.get('acct_name'))
    words = _words(summary) | _words(main['summary']) | _words(main['aux_name']) | _words(acct)
    company = len(r.cp_norm) >= 6 and r.cp_norm in acct
    hints = ' '.join(norm_name(t) for t in (summary, main['summary'], main['aux_name'], acct))
    numbers = set(re.findall(r'[A-Za-z]*\d{4,}', norm_name(summary) + ' ' + norm_name(main['summary'])))
    numbered = _ref(r) in numbers or bool(numbers.intersection(re.findall(r'[A-Za-z]*\d{4,}', r.purpose)))
    branch = bool(_branches(hints) & _branches(r.purpose))
    return numbered, branch, company, len(words & (_words(r.cp_norm) | _words(r.purpose))), -abs(r.date.value - date)


def _choose_amount(exact, summary, main):
    # 保留原入口，dist 已由调用者算好。
    tied = _rank_amount(list(exact.itertuples()), summary, main)
    return tied[0].Index, 'amount-ambiguous' if len(tied) > 1 else 'amount'


def different_seller_totals(cands, hit):
    """候选为 (行号, 正数分, 卖家)。能否同额另凑，且至少一家分到的钱不同？"""
    from math import gcd
    chosen = set(hit)
    target = sum(int(c) for i, c, _ in cands if i in chosen)
    groups = {}
    for i, c, name in cands:
        if 0 < c <= target:
            groups.setdefault(norm_name(name), []).append((i, int(c)))
    if len(groups) < 2 or sum(c for group in groups.values() for _, c in group) == target:
        return False
    unit = gcd(*(c for group in groups.values() for _, c in group))
    mask = (1 << (target // unit + 1)) - 1
    # 按卖家处理。changed 只存前面已有卖家分到的钱不同的可达金额。
    # 一旦又凑到原组合的累计数，剩下的卖家照原组合选就行。
    changed = subtotal = 0
    for group in groups.values():
        own, amount = 1, 0
        for i, c in group:
            c //= unit
            changed |= (changed << c) & mask
            own |= (own << c) & mask
            if i in chosen:
                amount += c
        subtotal += amount
        if (changed >> subtotal) & 1:
            return True
        # 前面都相同、从这家开始不同。排除同一个卖家换订单但小计相同的情况。
        changed |= ((own ^ (1 << amount)) << (subtotal - amount)) & mask
    return False


def link(bank, vs):
    from bisect import bisect_left
    from collections import Counter, defaultdict

    bank = bank.copy()
    columns = ['vid', 'acct_code', 'acct_name', 'aux_name', 'summary', 'link_method']
    labels = {}
    cents = (bank['amount'].abs() * 100).round().astype(int).to_dict()
    rows = {r.Index: r for r in bank.itertuples()}
    # 每个索引内按日期排序，二分取 31 天的窗口，最后仍按距离和流水号排序。
    by_name, by_amount, by_direction = defaultdict(list), defaultdict(list), defaultdict(list)
    by_ref = defaultdict(list)
    for r in sorted(rows.values(), key=lambda r: r.date):
        if not r.amount:
            continue
        direction = 1 if r.amount > 0 else -1
        item = (r.date.value, r.Index)
        by_name[direction, r.cp_norm].append(item)
        by_amount[direction, cents[r.Index]].append(item)
        by_direction[direction].append(item)
        if _ref(r):
            by_ref[_ref(r)].append(r.Index)
    before = pd.Timedelta(days=WIN_BEFORE).value
    after = pd.Timedelta(days=WIN_AFTER).value

    def window(index, date):
        lo = bisect_left(index, (date - before,))
        hi = bisect_left(index, (date + after + 1,))
        ids = [i for _, i in index[lo:hi] if i not in labels and i not in reserved]
        return sorted(ids, key=lambda i: (abs(rows[i].date.value - date), rows[i].bid))

    def amount(line):
        return abs(round(line['dr'] * 100) - round(line['cr'] * 100))

    def assign(hit, candidates, method, line, vid, summary, date):
        # 凑金额仍用原算法。只有可以同额替换时才比较用途，整组都用到就不用选。
        counts = defaultdict(int)
        for i in hit:
            counts[cents[i]] += 1
        groups = {n: [] for n in counts}
        for i in candidates:
            if cents[i] in groups:
                groups[cents[i]].append(i)
        aux = line['aux_name'] if isinstance(line['aux_name'], str) else ''
        for n, count in counts.items():
            ids = groups[n]
            for left in range(count, 0, -1):
                tied = ([rows[ids[0]]] if left == len(ids) else
                        _rank_amount([rows[i] for i in ids], summary, line, date))
                r = tied[0]
                chosen = method
                if len(tied) > 1:
                    chosen = 'amount-ambiguous'
                    options = '、'.join(f'{a.date:%Y-%m-%d} {a.cp_norm or "空户名"} '
                                       f'流水{a.bid} {a.purpose or "用途空白"}' for a in tied)
                    print(f'{"!!" if str(vid)[:7] == latest else "  （以前的月份）"} {vid} {r.amount:,.2f} 元，同额流水请看一眼，暂用流水{r.bid}，候选有 {options}')
                ids.remove(r.Index)
                labels[r.Index] = (vid, line['acct_code'], line['acct_name'], aux, summary, chosen)
                done[vid] += n
                paid[id(line)] += n

    done, paid = Counter(), Counter()
    reserved, blocked = set(), set()
    pieces, requests = {}, defaultdict(list)
    latest = max((str(v)[:7] for v in vs['vid']), default='')   # 只提醒最近那个月的，老账不反复提
    vb = vs[vs['vid'].isin(vs.loc[vs['acct_code'] == BANK_ACCT, 'vid'])]
    jobs = []
    for vid, g in vb.groupby('vid', sort=False):
        is_bank = g['acct_code'] == BANK_ACCT
        bl = g[is_bank]
        direction = 1 if bl['dr'].sum() > 0 else -1
        bank_lines = bl.to_dict('records')
        total = abs(sum(round(l['dr'] * 100) - round(l['cr'] * 100) for l in bank_lines))
        others = g[~is_bank].to_dict('records')
        job = (vid, g['date'].iloc[0].value, g['summary'].iloc[0], direction, total, others)
        jobs.append(job)
        pieces[vid] = [amount(l) for l in bank_lines if amount(l)]
        if sum(pieces[vid]) != total:  # 同一张有收有付，不能把各行绝对值相加
            pieces[vid] = []
        refs = set()
        for line in bank_lines + others:
            for key in ('summary', 'acct_name'):
                if isinstance(line.get(key), str):
                    refs.update(_references(line[key], by_ref))
        for ref in sorted(refs):
            requests[ref].append(job)

    def unfilled(others):
        return [l for l in others if paid[id(l)] < amount(l)]

    def detail(others, n, name='', ref=''):
        # 摘要点名单笔的分录优先，再比户名和本行尚未分配的金额。
        def rank(l):
            left = amount(l) - paid[id(l)]
            return (bool(ref and ref in norm_name(l['summary'])),
                    bool(name and name == norm_name(l['aux_name'])), left == n, left)
        return max(unfilled(others) or others, key=rank)

    def warn(job, why):
        vid, date, summary, direction, total, others = job
        who = '、'.join(dict.fromkeys(norm_name(l['aux_name']) for l in others if norm_name(l['aux_name'])))
        who = who or (others and others[0]['acct_name']) or summary
        print(f'{"!!" if str(vid)[:7] == latest else "  （以前的月份）"} {vid} {pd.Timestamp(date):%Y-%m-%d} {who} '
              f'{direction*total/100:,.2f} 元，{why}，请核对原流水和凭证')

    # 先把所有写明的流水号拿出来，凑金额时即便碰上同户同额也不能占用。
    for ref, owners in requests.items():
        ids = by_ref.get(ref, [])
        # 付款和它的手续费常共用一个流水号：每张凭证都只有一笔正好等于自己的金额，就各认各的
        exact = [[i for i in ids if rows[i].amount * job[3] > 0 and cents[i] == job[4]] for job in owners]
        shared = len(owners) > 1 and all(len(x) == 1 for x in exact) and len({x[0] for x in exact}) == len(owners)
        for job in owners:
            vid, date, summary, direction, total, others = job
            options = [i for i in ids if rows[i].amount * direction > 0 and cents[i] <= total
                       and (not shared or cents[i] == total)]
            if len(options) > 1:
                options = [i for i in options if cents[i] in pieces[vid]] or options
                options = [i for i in options if any(rows[i].cp_norm == norm_name(l['aux_name']) for l in others)] or options
                options = [i for i in options if rows[i].date.value == date] or options
            if (len(owners) != 1 and not shared) or len(options) != 1 or not others or done[vid] + cents[options[0]] > total:
                reserved.update(ids)
                blocked.add(vid)
                choices = '、'.join(f'{rows[i].cp_norm} {rows[i].date:%Y-%m-%d} {rows[i].amount:,.2f}' for i in ids)
                warn(job, f'流水号{ref}未找到唯一对应交易或被重复指定，候选 {choices or "无"}，不再按金额猜')
                continue
            i = options[0]
            line = detail(others, cents[i], rows[i].cp_norm, ref)
            assign([i], [i], 'ref', line, vid, summary, date)
            if cents[i] in pieces[vid]:
                pieces[vid].remove(cents[i])

    jobs = [job for job in jobs if job[0] not in blocked and done[job[0]] < job[4]]

    # 同户同额跨月出现时，未写流水号的凭证只能取本月的那几笔。
    months = {i: (r.date.year, r.date.month) for i, r in rows.items()}
    across = set()
    for group in by_amount.values():
        if len(group) > 1:
            seen_months = defaultdict(set)
            for _, i in group:
                seen_months[rows[i].cp_norm].add(months[i])
            across.update(i for _, i in group if rows[i].cp_norm and len(seen_months[rows[i].cp_norm]) > 1)

    def local(ids, date, target=None):
        day = pd.Timestamp(date)
        return [i for i in ids if i not in across or (target and cents[i] != target)
                or months[i] == (day.year, day.month)]

    def swapped(job):
        """只接受两家都能唯一反查、合计精确相等的互换。每笔保留实记科目。"""
        vid, date, summary, direction, total, others = job
        left = unfilled(others)
        if len(left) != 2 or any(paid[id(l)] for l in left):
            return False
        a, b = left
        names = [norm_name(l['aux_name']) for l in left]
        if not all(names) or names[0] == names[1] or amount(a) == amount(b) or amount(a) + amount(b) != total - done[vid]:
            return False
        day = pd.Timestamp(date)
        pairs = []
        for name, own, other in zip(names, left, (b, a)):
            ids = [i for i in window(by_name[direction, name], date) if months[i] == (day.year, day.month)]
            options = [i for i in ids if cents[i] == amount(other)]
            if len(options) != 1 or any(cents[i] == amount(own) for i in ids):
                return False
            pairs.append((options, other))
        for ids, line in pairs:
            assign(ids, ids, 'amount-swapped', line, vid, summary, date)
        warn(job, '看着像会计笔误，两家金额对调，请看一眼')
        return True

    # 多个银行分录比整张合计更具体。按分录找，不能拿一笔等于合计的流水代替。
    for job in jobs:
        vid, date, summary, direction, total, others = job
        if len(pieces[vid]) < 2 or not others:
            continue
        if Counter(pieces[vid]) == Counter(map(amount, unfilled(others))) and swapped(job):
            continue
        for n in pieces[vid]:
            if n > total - done[vid]:
                continue
            line = detail(others, n)
            ids = local(window(by_amount.get((direction, n), ()), date), date)
            own = [i for i in ids if rows[i].cp_norm and rows[i].cp_norm == norm_name(line['aux_name'])]
            if ids:
                candidates = own or ids
                assign(candidates[:1], candidates, 'name+amount' if own else 'amount', line, vid, summary, date)
        if done[vid] != total:
            warn(job, '银行分录未逐笔对齐，请看一眼')
        blocked.add(vid)
    jobs = [job for job in jobs if job[0] not in blocked]

    # 同户同额的凭证先一起比较，先留足同日、同月的流水，再处理合记。
    repeated = defaultdict(list)
    for job in jobs:
        for line in unfilled(job[-1]):
            name = norm_name(line['aux_name'])
            if name:
                repeated[job[3], name, amount(line) - paid[id(line)]].append((job, line))
    for (direction, name, n), group in repeated.items():
        if len(group) < 2:
            continue
        pairs = []
        for k, (job, line) in enumerate(group):
            date = pd.Timestamp(job[1])
            ids = window(by_name[direction, name], job[1])
            ids = [i for i in ids if cents[i] == n and months[i] == (date.year, date.month)]
            if ids:
                pairs.append((abs(rows[ids[0]].date.value - job[1]), k, ids))
        for _, k, ids in sorted(pairs):
            job, line = group[k]
            vid, date, summary, _, total, _ = job
            ids = [i for i in ids if i not in labels]
            if ids and n <= total - done[vid]:
                assign(ids[:1], ids, 'name+amount', line, vid, summary, date)

    # 第 1 轮：有往来单位名称的行，按名称 + 金额凑。
    for vid, date, summary, direction, total, others in jobs:
        for line in unfilled(others):
            if not isinstance(line['aux_name'], str):
                continue
            needed = amount(line) - paid[id(line)]
            if needed > total - done[vid]:
                continue
            ids = window(by_name.get((direction, norm_name(line['aux_name'])), ()), date)
            if not ids:
                continue
            ids = local(ids, date, needed)
            hit = subset_sum([(i, cents[i]) for i in ids], needed)
            if not hit:
                continue
            method = 'name+amount'
            # 一笔和几笔合计均可行时，比较两种配法的用途和日期。分录已拆开的在上面处理。
            exact = [i for i in ids if cents[i] == needed]
            if exact:
                smaller = [(i, cents[i]) for i in ids if cents[i] < needed]
                parts = hit if len(hit) > 1 else subset_sum(smaller, needed)
                if parts:
                    single = _rank_amount([rows[i] for i in exact], summary, line, date)[0]
                    one = _evidence(single, summary, line, date)
                    many = min(_evidence(rows[i], summary, line, date) for i in parts)
                    if one != many:
                        hit = [single.Index] if one > many else parts
                    else:
                        method = 'amount-ambiguous'
                        opts = '、'.join(f'{rows[i].date:%Y-%m-%d} 流水{_ref(rows[i]) or rows[i].bid} '
                                        f'{rows[i].amount:,.2f} 元' for i in exact + parts)
                        print(f'{"!!" if str(vid)[:7] == latest else "  （以前的月份）"} {vid} {line["aux_name"]} {needed/100:,.2f} 元，单笔和合计都对得上，'
                              f'请看一眼，候选有 {opts}')
            assign(hit, ids, method, line, vid, summary, date)

    for job in jobs:
        if done[job[0]] < job[4]:
            swapped(job)

    # 第 2 轮之前：几张凭证抢同样金额的流水（如好几笔 同额保证金），放在一起比，谁更像就先给谁，
    # 免得排在前面的凭证把别人的拿走。没有线索的留给下面按日期配。
    rivals = defaultdict(list)
    for job in jobs:
        vid, date, summary, direction, total, others = job
        unmatched = unfilled(others)
        if total > done[vid] and unmatched:
            rivals[direction, total - done[vid]].append((job, max(unmatched, key=amount)))
    for (direction, remain), group in rivals.items():
        if len(group) < 2:      # 没人抢的，按下面第 2 轮的办法细挑
            continue
        pairs = []
        for k, (job, main) in enumerate(group):
            for i in local(window(by_amount.get((direction, remain), ()), job[1]), job[1]):
                score = _evidence(rows[i], job[2], main, job[1])
                if any(score[:-1]):
                    pairs.append((score, -k, i))
        given = set()
        for score, k, i in sorted(pairs, key=lambda x: (x[0], x[1], -rows[x[2]].bid), reverse=True):
            if -k in given or i in labels:
                continue
            same = {(rows[j].cp_norm, rows[j].purpose) for x, m, j in pairs if m == k and j not in labels and x == score}
            if len(same) > 1:      # 同额线索打平，留给第 2 轮列出候选
                given.add(-k)
                continue
            given.add(-k)
            (vid, date, summary, *_), main = group[-k]
            assign([i], [i], 'amount', main, vid, summary, date)

    # 第 2 轮：凭证银行金额扣掉已匹配部分，剩下的按金额找，取最大对方行作标签。
    for vid, date, summary, direction, total, others in jobs:
        remain = total - done[vid]
        if remain <= 0:
            continue
        unmatched = unfilled(others)
        if not unmatched:
            continue
        main = max(unmatched, key=amount)
        exact = local(window(by_amount.get((direction, remain), ()), date), date)
        if exact:
            assign(exact[:1], exact, 'amount', main, vid, summary, date)
            continue
        # 按该户第一笔出现的顺序逐户尝试，与原来 groupby(sort=False) 一致。
        groups = defaultdict(list)
        for i in local(window(by_direction[direction], date), date):
            groups[rows[i].cp_norm].append(i)
        for ids in groups.values():
            hit = subset_sum([(i, cents[i]) for i in ids], remain, max_n=15)
            if hit:
                assign(hit, ids, 'amount-multi', main, vid, summary, date)
                break

    blank = ('',) * len(columns)
    for j, col in enumerate(columns):
        bank[col] = [labels.get(i, blank)[j] for i in bank.index] if len(bank) else ''
    return bank


def main():
    bank = load_bank()
    vs = load_vouchers()
    lab = link(bank, vs)
    if 'page_end' in lab:
        lab['page_end'] = lab.pop('page_end')
    # 手续费：会计按月汇总记一张，不逐笔对应
    fee = (lab['vid'] == '') & lab['type'].isin(['收费', '代发收费'])
    lab.loc[fee, ['acct_code', 'acct_name', 'summary', 'link_method']] = ['22419001', '其他应付款-模拟银行东城支行', '支付银行手续费', 'fee-rule']
    lab.to_csv(os.path.join(ROOT, 'data', 'parsed', 'bank_labeled.csv'), index=False, encoding='utf-8-sig')
    lab['month'] = lab['date'].dt.strftime('%Y-%m')
    lab['linked'] = lab['acct_code'] != ''
    print(lab.groupby('month')['linked'].agg(['sum', 'size']))
    print(lab['link_method'].value_counts())
    un = lab[~lab['linked']]
    print('unlinked by type'); print(un.groupby(['type', un['amount'] > 0]).size())


if __name__ == '__main__':
    main()
