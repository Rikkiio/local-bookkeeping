"""费用类凭证草稿：报销单（本地模型识别）+ 发票 PDF + 中行付款 三边对上后出凭证；另加房租水电、社保、公积金。

发票怎么配到报销单的每一行（越靠前越可靠，每张都记下是怎么对上的）：
  1. 价税合计相等；付给公司的只看这家公司开的，可以几张加起来
  2. 不含税金额相等（有人按不含税报）；两三张加起来正好相等
  3. 差旅、团建这类一行对应一堆小票的：先把同一趟出行的票归成一堆，再看哪一行的金额、附件张数最吻合
  4. 同一家公司开的、金额对不上的：放在一起，写明请看一眼
进项税只抵专票。

用法: python src/expense_vouchers.py 2026-11
"""
import glob, os, re, sys
import pandas as pd
import common
import delivery
from common import LOAN, ROOT, load_bank, load_vouchers, month_files, norm_name
from expense import RULES, DEFAULT, photo_issues, product_tags, rule_account
from vision_ocr import FORM_COLS, num, pages, csv_rows, photo_table, form_files
from invoices import parse_invoice
from link import subset_sum
from generate import tidy

# 演示用的 OCR 文本纠错规则。
OCR_FIX = {'示例乙食物料': '示例乙仓物料', r'(国庆|中秋|春|元旦|端午|劳动)节.{0,3}物流': r'\1节日配送'}
TAX, BANK = '22219001 应交税费-待认证进项税额', '10029101 银行存款-中国银行'
GUESS = '按类型归的，请看一眼'


# ---------- 读资料 ----------
def load_invoices(month):
    """当月的费用发票。供应商的货物发票（发票汇总表里有的、雪糕的）归入库凭证，不在这里。"""
    from stockin import load_summary
    try:
        d = load_summary(month)
    except Exception as exc:
        print(f'!! {month} 发票汇总表读不出来，分不清货物票和费用票，这批发票请人工核对（{type(exc).__name__}）')
        return []
    goods = set(d['inv'].astype(str)) if d is not None else set()
    fs = month_files(month, '.', ('.pdf',))
    out, seen = [], set()
    for f in sorted(set(fs)):
        if re.search(r'流水|货单|送货', f):
            continue
        try:
            p = parse_invoice(f)
        except Exception as exc:
            print(f'!! {month} {os.path.basename(f)} 读不出来，请看原件（{type(exc).__name__}）')
            continue
        if p['number'] in seen or p['number'] in goods or re.search('冰甲|冰乙', p['seller']):
            continue
        if p['total'] is None and not p['kind']:
            continue
        if p['number']:
            seen.add(p['number'])
        out.append({**p, 'path': f, 'type': inv_type(p)})
    return out


def _usage_path(month):
    return os.path.join(ROOT, 'data', 'parsed', f'发票使用_{month}.csv')


def _other_usage(month):
    used = {}
    for path in sorted(glob.glob(_usage_path('????-??'))):
        if path == _usage_path(month):
            continue
        try:
            rows = csv_rows(path, ['月', '发票号', '凭证'])
            for n, (m, no, v) in zip(rows.index, rows[['月', '发票号', '凭证']].values):
                if not no or path != _usage_path(m):
                    raise ValueError(f'第{n}行发票号或月列有误')
                used[no] = (m, v)
        except (OSError, ValueError, KeyError) as exc:
            print(f'!! {os.path.basename(path)} 打不开（{exc}），无法核对重复票号，{month} 的费用发票请人工核对')
            return None
    return used


def _save_usage(month, vouchers):
    rows = [(month, d['number'], v['no']) for v in vouchers if v['no']
            for d in v['docs'] if d.get('number')]
    path = _usage_path(month)
    pd.DataFrame(rows, columns=['月', '发票号', '凭证']).to_csv(path + '.tmp', index=False, encoding='utf-8-sig')
    os.replace(path + '.tmp', path)


def _invoice_issue(p, used):
    why = []
    buyer = norm_name(p.get('buyer'))
    if buyer != norm_name(common.OWN_NAME) and (buyer or p['kind'] != '火车票'):
        why.append(f'发票抬头不是我们公司（{buyer}）' if buyer else '发票抬头没有读出来')
    if p['kind'] == '专票' and (p.get('ok') is not True or num(p.get('tax')) is None):
        why.append('专票税额没读出来或金额核对没通过，请看原票')
    if p['total'] is None:
        why.append('价税合计没有读出来')
    if not p['number']:
        why.append('发票号没有读出来，无法核对是否用过')
    elif used is None:
        why.append('其他月份的发票使用记录打不开，无法核对是否用过')
    elif p['number'] in used:
        m, v = used[p['number']]
        why.append(f'这张发票 {m[-2:].lstrip("0")}月已经用过（{m} {v}）')
    return '，'.join(why)


def read_forms(month):
    path = os.path.join(ROOT, 'data', 'parsed', f'报销单_{month}_本地模型识别.csv')
    if not os.path.exists(path):
        return pd.DataFrame(columns=FORM_COLS)
    f = photo_table(path)
    for a, b in OCR_FIX.items():
        f['用途说明'] = f['用途说明'].str.replace(a, b, regex=True)
    return f


def _months(month):
    return [(pd.Period(month) - i).strftime('%Y-%m') for i in range(6, -1, -1)]


def load_forms(month, origins=None, payments=None):
    """从早到晚逐月重算，每月都把拖过来的旧单和新单放在一起找付款。"""
    carry = pd.DataFrame(columns=FORM_COLS)
    for m in _months(month):
        f = read_forms(m)
        overlap = set(f['照片']) & set(carry['照片'])
        if overlap:
            for table in (f, carry):
                table.loc[table['照片'].isin(overlap), '自检'] = '和之前还没付款的照片重名，请核对是哪一张'
        if origins is not None:
            origins.update(dict.fromkeys(f['照片'], m))
        if m == month:
            if carry.empty:
                return f.assign(上月=False)
            if f.empty:
                return carry.assign(上月=True).reset_index(drop=True)
            return pd.concat([f.assign(上月=False), carry.assign(上月=True)], ignore_index=True)
        if not f.empty:
            carry = pd.concat([f, carry], ignore_index=True) if len(carry) else f
        if len(carry):
            unpaid = [g['photos'][0] for g in match_payments(carry, net_payments(m, payments)) if not g['bids']]
            carry = carry[carry['照片'].isin(unpaid)]


def form_paths(month, months=None):
    """报销单照片的文件名 → 完整路径（含跨月付款的照片）"""
    return {os.path.basename(p): p for x in (_months(month) if months is None else sorted(months))
            for p in form_files(x)}


def _active_payments():
    """先在完整流水里核对跨月冲正。回查旧报销单时也用同一份结果。"""
    from yiqi_export import _reversals
    b = load_bank()
    if b.empty:
        return b
    for c in ('cp_name', 'cp_norm', 'type', 'purpose', 'memo'):
        if c in b:
            b[c] = b[c].fillna('').astype(str).str.strip()
    matched = _reversals(b)
    return b[(b['amount'] < 0) & (b['type'] != '冲正') & ~b.index.isin(matched.values())]


def net_payments(month, payments=None):
    """当月中行付款，不含冲正和被冲掉的原付款。"""
    b = _active_payments() if payments is None else payments
    return b if b.empty else b[b['date'].dt.strftime('%Y-%m') == month]


# ---------- 报销单 ↔ 银行付款 ----------
def _payment_plan(photos, bids, cents, owed, dates, paid, evidence=None, alternatives=None, payees=None):
    """同一收款人所有能凑齐的单付、合付、分付，一起比较，避免先拿走后面要用的款。"""
    choices = {p: [] for p in photos}
    steps = 0
    best, score, review = (), (-1,), set()

    def combinations(keys, values, target):
        # 只枚举能凑到目标的正数，金额大于目标的流水不用参与。
        keys = [k for k in keys if 0 < values[k] <= target]
        tail = [0] * (len(keys) + 1)
        for j in reversed(range(len(keys))):
            tail[j] = tail[j + 1] + values[keys[j]]

        def find(start, remain, path):
            nonlocal steps
            steps += 1
            for j in range(start, len(keys)):
                if tail[j] < remain or steps > 50000:
                    break
                k = keys[j]
                if values[k] == remain:
                    yield path + (k,)
                elif values[k] < remain:
                    yield from find(j + 1, remain - values[k], path + (k,))
        yield from find(0, target, ())

    def offer(ps, ids):
        gaps = [(paid[i] - dates[p]).days if pd.notna(dates[p]) and pd.notna(paid[i]) else 365
                for p in ps for i in ids]
        if min(gaps) <= -3 or evidence is not None and any((p, i) not in evidence for p in ps for i in ids):
            return
        if payees and len({payees[i] for i in ids}) > 1:
            return
        weight = sum(evidence[p, i] * min(cents[p], owed[i]) for p in ps for i in ids) if evidence else 0
        # 相隔天数的平方能区分总天数相同的方案，优先避免隔得太远。
        cost = (-weight, sum(x < 0 for x in gaps), sum(x * x for x in gaps))
        choices[ps[0]].append((cost, ps, ids))

    for i in bids:
        for ps in combinations(photos, cents, owed[i]):
            offer(ps, (i,))
    if len(bids) > 1:
        for p in photos:
            for ids in combinations(bids, owed, cents[p]):
                if len(ids) > 1:
                    offer((p,), ids)
    for options in choices.values():
        options.sort(key=lambda x: (x[0], len(x[1]) + len(x[2])))

    def walk(todo, free, plan, amount, weight, early, gap):
        nonlocal best, score, review, steps
        steps += 1
        if steps > 100000 or amount + sum(cents[p] for p in todo) < score[0]:
            return
        if not todo or not free:
            # 先尽量核清款项，再少用单据日之前的付款，最后看相隔天数。
            rank = (amount, weight, -early, -gap, len(plan))
            if rank[:3] > score[:3]:
                review = set()
                if alternatives is not None:
                    alternatives.clear()
            elif rank[:3] == score[:3]:
                for ps, ids in set(plan) ^ set(best):
                    review.update(ps)
                    if alternatives is not None:
                        for p in ps:
                            alternatives.setdefault(p, set()).update(ids)
            if rank > score:
                score, best = rank, plan
            return
        for (cost, e, distance), ps, ids in choices[todo[0]]:
            if steps > 100000:
                return
            if all(p in todo for p in ps) and free.issuperset(ids):
                walk([p for p in todo if p not in ps], free.difference(ids), plan + ((ps, ids),),
                     amount + sum(owed[i] for i in ids), weight - cost, early + e, gap + distance)
        walk(todo[1:], free, plan, amount, weight, early, gap)

    limited = steps > 50000
    steps = 0
    walk(photos, set(bids), (), 0, 0, 0, 0)
    if limited or steps > 100000:
        review.update(photos)
        print(f'!! {photos[0]} 等单据的付款组合太多，没能逐笔比完，请核对')
    return best, review


PURCHASE = '货款|采购|预付货款'
NON_EXPENSE = ('工资|薪资|薪酬|奖金|代发划转', LOAN + '|借支|贷款', PURCHASE,
               '保证金|押金|定金', '退款|退回|退还', '备用金')
PROXY = r'代(?:收|付|领)|代[一-鿿]{2,4}(?:收|付|领)'


def _proxy(text, names):
    """代甲收、由甲代领、代付给甲。空字符串为没有代办，None 为没有唯一姓名。"""
    if not re.search(PROXY, text):
        return ''
    hits = {n for n in names if n and len(n) >= 2 and re.search(
        rf'代{re.escape(n)}[收付领]|{re.escape(n)}代[收付领]|代[收付领](?:人|给|款人)?[：:]?{re.escape(n)}', text)}
    return hits.pop() if len(hits) == 1 else None


def _topics(s):
    return {j for j, word in enumerate(('差旅|出差|住宿|车费|机票', '体检', '团建', '外包|仓储', '油费|加油',
                                        '物流|运费|货拉拉|配送|快运|运送', '网络设备|监控|摄像', '纸巾|办公用品|办公费',
                                        '物料|耗材|卡板', '招待', '工伤|医疗', '房租|租金')) if re.search(word, s)}


def match_payments(f, pay, review=None):
    """返回 [{'photos': [...], 'bids': [...]}]：一单一付、几单合付、一单分付都认；没找到付款的 bids 为空。"""
    if '自检' in f:
        f = f[~f['照片'].isin(photo_issues(f))]
    if f.empty:
        return []
    g = f.groupby('照片', sort=False)
    cents = {p: sum(round(x * 100) for x in rows['金额']) for p, rows in g}
    who = {p: norm_name(x) for p, x in g['付款对象'].first().items()}
    said = {p: ''.join(rows.reindex(columns=['费用类别', '用途说明'], fill_value='').fillna('').astype(str).values.flat)
            for p, rows in g}
    fallback = set(f.loc[f['按经办人'] == '是', '照片']) if '按经办人' in f else set()
    dates = {p: pd.to_datetime(x, errors='coerce') for p, x in g['单据日期'].first().items()} if '单据日期' in f else dict.fromkeys(cents, pd.NaT)
    todo, used, out = list(cents), set(), []
    # 专用扣款留给各自的凭证。即使照片的收款单位恰好写了税务局也不能占用。
    bank_text = pay.reindex(columns=['type', 'purpose', 'memo', 'cp_name'], fill_value='').fillna('').astype(str)
    reserved = bank_text.apply(lambda s: s.str.contains('缴税|扣税|税务局|公积金|代发工资|代发收费|手续费')).any(axis=1)
    reserved |= bank_text['type'].str.strip().eq('冲正')
    pay = pay[~reserved]
    owed = {i: round(-a * 100) for i, a in pay['amount'].items()}
    name = pay['cp_norm'].map(norm_name).to_dict()
    paid = pd.to_datetime(pay['date'], errors='coerce').to_dict() if 'date' in pay else dict.fromkeys(owed, pd.NaT)
    purpose = {i: re.sub(r'\s+', '', bank_text.at[i, 'purpose'] or bank_text.at[i, 'memo']) for i in owed}
    people, payees = set(who.values()), set(name.values())
    owner = {i: _proxy(s, people) for i, s in purpose.items()}
    agent = {p: _proxy(re.sub(r'\s+', '', s), payees) for p, s in said.items()}
    # 银行写代谁收时按实际报销人归组。只有单子写了代收人时按代收人找流水。
    recipient = {i: owner[i] or name[i] for i in owed}
    target = {p: who[p] if who[p] in owner.values() else agent[p] or who[p] for p in todo}
    depts = g['部门'].first().to_dict() if '部门' in f else {}
    topics = {p: _topics(s) for p, s in said.items()}
    bank_topics = {i: _topics(s) for i, s in purpose.items()}
    unclear = '代收、代付或代领的人没写清，请看一眼'

    def eligible(p, i):
        def reject(why):
            if review is not None and owed[i] == cents[p] and (name[i] == target[p] or owner[i] == who[p]):
                review[p] = f'流水{i} {name[i]} 用途“{purpose[i]}”，{why}，请看一眼'
            return False

        if pd.notna(dates[p]) and pd.notna(paid[i]) and (dates[p] - paid[i]).days >= 3:
            return reject(f'单据日期比付款日 {paid[i].date()} 晚至少3天，没配这笔')
        if any(re.search(k, purpose[i] + bank_text.at[i, 'type']) and not re.search(k, said[p])
               for k in NON_EXPENSE if k != PURCHASE or '报销' not in purpose[i]):
            return reject('银行用途与报销单不符，没配这笔')
        if p in fallback and bank_topics[i] and topics[p].isdisjoint(bank_topics[i]):
            return reject('只认出经办人且用途不符，没配这笔')
        if ((owner[i] and owner[i] != who[p]) or (agent[p] and agent[p] != name[i])
                or (agent[p] is None and not owner[i]) or (owner[i] is None and not agent[p])):
            return reject('代收、代付或代领的人没写清或不一致')
        return True

    def weight(p, i):
        text = purpose[i]
        dept = depts.get(p)
        ref = str(pay.at[i, 'ref']).strip() if 'ref' in pay else ''
        return (8 * int(bool(ref and ref in said[p])) + 4 * int(bool(owner[i] or agent[p])) +
                2 * int(bool(dept and dept in text)) + int(bool(topics[p] & bank_topics[i])) +
                int('报销' in text))

    def add(photos, bids):
        if review is not None and bids:
            for p in photos:
                review.pop(p, None)
        out.append({'photos': photos, 'bids': bids})
        used.update(bids)
        for p in photos:
            todo.remove(p)

    for person in dict.fromkeys(target.values()):
        mine = [p for p in todo if target[p] == person]
        bids = [i for i in owed if recipient[i] == person]
        if not person or not bids:
            continue
        evidence = {(p, i): weight(p, i) for p in mine for i in bids if eligible(p, i)}
        bids = [i for i in bids if any((p, i) in evidence for p in mine)]
        options = {}
        plan, uncertain = _payment_plan(mine, bids, cents, owed, dates, paid, evidence, options, name)
        for ps, ids in plan:
            add(list(ps), list(ids))
            if review is not None and uncertain.intersection(ps):
                for p in ps:
                    other = '、'.join(f'流水{i} {purpose[i]} {owed[i]/100:.2f}元' for i in bids
                                     if i not in ids and i in options.get(p, ()))
                    review[p] = '同一个人有几种付款方式都能对上，按日期选了这笔，请看一眼' + ('，另有' + other if other else '')

    if '用途说明' in f:   # 单子写的是经办人，钱付给了用途里提到的那个人，如"×××工伤医疗费"
        for p in list(todo):
            h = [i for i in owed if i not in used and owed[i] == cents[p] and eligible(p, i)]
            if len(h) == 1 and re.fullmatch('[一-鿿]{2,4}', name[h[0]]) and name[h[0]] in said[p]:
                add([p], h)

    def similar(a, b):
        return (len(a) == len(b) and re.fullmatch('[一-鿿]{2,4}', a) and re.fullmatch('[一-鿿]{2,4}', b)
                and not re.search(r'公司|银行|中心|商行|经营部|门诊|商店|[厂店]\b|支库', a + ' ' + b)
                and sum(x != y for x, y in zip(a, b)) == 1)

    for p in list(todo):  # 只有一笔同额付款，且不能有两个人都像
        h = [i for i in owed if i not in used and owed[i] == cents[p] and eligible(p, i)]
        if len(h) != 1 or not similar(who[p], name[h[0]]):
            continue
        if re.search('代发|工资|薪资|收费|缴纳税', ''.join(bank_text.loc[h[0]])):
            continue
        if not any(q != p and cents[q] == cents[p] and similar(who[q], name[h[0]]) for q in todo):
            add([p], h)
    for p in list(todo):
        if agent[p] is None and review is not None:
            review[p] = unclear
        add([p], [])
    order = {p: k for k, p in enumerate(cents)}
    return sorted(out, key=lambda x: order[x['photos'][0]])


# ---------- 发票 ↔ 报销单每一行 ----------
TYPES = [('体检', '体检'), ('油费', '汽油|柴油|成品油'), ('运费', '货物运输|道路运输|快递服务|收件服务|收派|搬运|仓储打包'),
         ('住宿', '住宿'), ('活动', '餐饮|门票|租车|景区|旅游服务'),
         ('交通', '客运|航空旅客|意外伤害|机票|经纪代理|车费')]


def inv_type(p):
    if p['kind'] == '火车票':
        return '交通'
    body = ' '.join(re.findall(r'\*[一-鿿]+\*[^*¥]{0,20}', p['text'])) or p['items']
    return next((t for t, k in TYPES if re.search(k, body)), '物品')


def accepts(cat, desc):
    """报销单这一行可能附哪几类票。"""
    s = cat + desc
    for k, t in [('油费', {'油费'}), ('耗材物料', {'物品'}), ('货拉拉|运费|快运|物流|配送|运送', {'运费'}), ('团建|旅游|活动', {'交通', '住宿', '活动'}),
                 ('招待', {'活动', '物品'}), ('体检', {'体检'}), ('差旅|出差|住宿|车费|机票|打车', {'交通', '住宿', '活动'})]:
        if re.search(k, s):
            return t
    return {'物品'}


def trips(invs, idx):
    """把票按"同一趟出行"归堆：地名相同（商家名开头、火车站名），或者同一天买的机票和保险。"""
    place, root = {}, {i: i for i in idx}

    def find(i):
        while root[i] != i:
            i = root[i]
        return i
    for i in idx:
        p = invs[i]
        if p['type'] not in ('交通', '住宿', '活动'):
            continue
        if p['kind'] == '火车票':
            keys = {x[:2] for x in re.findall(r'([一-鿿]{2,4})站', p['text'])}
        else:
            keys = {p['seller'][:2], p['seller'][2:4]}
        if re.search('航空旅客|意外伤害|机票|经纪代理', p['text']):
            keys.add('机票' + p['date'])
        for k in keys - {'广州', '中国', '有限', '公司'}:
            if k in place:
                root[find(i)] = find(place[k])
            else:
                place[k] = i
    out = {}
    for i in idx:
        out.setdefault(find(i), []).append(i)
    return list(out.values())


def _goods(p):
    # items 往往只有星号里的大类，具体品名紧跟第二个星号。
    body = re.findall(r'\*[^*¥￥]{1,24}\*[^*¥￥]{0,30}', p.get('text', ''))
    return ' '.join([p.get('items', ''), *(s.split('合计')[0] for s in body)]).strip()


def _bill_rank(it, p):
    text = norm_name(it['desc'])
    number, seller = str(p.get('number', '')), norm_name(p.get('seller'))
    by_no = bool(number and re.search(r'(?<!\d)' + re.escape(number) + r'(?!\d)', text))
    short = re.sub(r'(?:有限责任公司|股份有限公司|有限公司)$', '', seller)
    by_name = bool(seller and seller in text or len(short) >= 3 and short in text)
    goods = _goods(p)
    tags = product_tags(goods)
    wanted = product_tags(it['cat'] + it['desc'])
    specific = bool(tags & wanted) or any(
        len(word) >= 2 and word in text for word in re.split(r'[\s*；，、]+', goods)
        if word not in ('用品', '商品', '服务', '物品', '物料', '耗材', '办公用品'))
    fits = p['type'] in accepts(it['cat'], it['desc'])
    date = pd.to_datetime(p['date'], errors='coerce')
    distance = abs((date - it['date']).days) if pd.notna(date) else 999
    return by_no, by_name, specific, fits, -distance


def _candidate(p):
    tax = num(p.get('tax'))
    return f'{p["number"]} {p["seller"]} {p["kind"]} 税额' + (f'{tax:.2f}' if tax is not None else '不详')


def _tax_key(p):
    tax = num(p.get('tax'))
    return p['kind'], round(tax * 100) if tax is not None else None


def _warn(it, why, stop_tax=False):
    it.setdefault('warnings', []).append(why)
    if stop_tax:
        it['stop_tax'] = True


def assign_invoices(items, invs, paid=()):
    """给每一行配发票，结果写进 item['inv'] = [(发票下标, 怎么对上的)]。返回没归出去的发票下标。
    paid：这个月银行直接付过款的公司，它们开的发票留给那笔付款，不拿来配个人的报销。"""
    items = [it for it in items if it['pages'] != 0]
    c = [round(p['total'] * 100) for p in invs]
    left = set(range(len(invs)))
    companies = {norm_name(it['co']) for it in items if it['co']} | set(paid)
    seller = [norm_name(p['seller']) for p in invs]

    uncertain = {}

    def give(it, hit, why):
        for i in hit:
            if i in uncertain:
                _warn(it, uncertain[i], True)
        it['inv'] += [(i, why) for i in hit]
        left.difference_update(hit)

    def pool(it):
        if it['co']:
            return [i for i in left if seller[i] == norm_name(it['co'])]
        return [i for i in left if seller[i] not in companies]

    fits = lambda it, i: bool(invs[i]['type'] in accepts(it['cat'], it['desc']))
    # 先让有票号、商家、商品等依据的行选。不能让只写金额的行先占掉别人的票。
    ranked = []
    for it in items:
        ranks = {i: _bill_rank(it, invs[i]) for i in sorted(pool(it)) if c[i] == it['cents']}
        if ranks and not it['inv']:
            ranked.append((max(ranks.values()), it, ranks))
    for _, it, ranks in sorted(ranked, key=lambda x: x[0], reverse=True):
        h = [i for i in ranks if i in left]
        if not h:
            continue
        best = max(ranks[i] for i in h)
        tied = [i for i in h if ranks[i] == best]
        if len(h) > 1:
            it['other_numbers'] = {invs[i]['number'] for i in h if i != tied[0]}
        if len({_tax_key(invs[i]) for i in tied}) > 1:
            why = '同额发票的税额或票种不同，暂不抵税，请看一眼候选发票 ' + '、'.join(_candidate(invs[i]) for i in tied)
            uncertain.update(dict.fromkeys(tied, why))
        elif len(tied) == 1 and tied[0] not in uncertain:
            # 同一张票也可能同时落在两张同额单上，不能凭行序决定抵在哪一个科目。
            contest = [other for _, other, scores in ranked if not other['inv'] and scores.get(tied[0]) == best
                       and len([i for i in scores if i in left and scores[i] >= best]) == 1]
            if len({account(r['cat'], r['desc']) for r in contest}) > 1:
                photos = '、'.join(f'{r["ph"]} {r["desc"]}' for r in contest)
                why = f'发票 {_candidate(invs[tied[0]])} 能配不同科目的明细 {photos}，暂不抵税，请看一眼'
                for r in contest:
                    _warn(r, why, True)
        alike = it['co'] or fits(it, tied[0]) or len(tied) > 1
        give(it, tied[:1], '金额相等' if alike else '金额相等，但票的类型不太像，请看一眼')
    for it in items:                                                 # 同一家公司几张加起来
        if it['co'] and not it['inv']:
            hit = subset_sum([(i, c[i]) for i in sorted(pool(it))], it['cents'], max_n=30)
            if hit:
                give(it, hit, f'同一家公司 {len(hit)} 张加起来相等')
    for it in items:                                                 # 按不含税金额报的
        if not it['co'] and not it['inv']:
            h = [i for i in pool(it) if invs[i]['tax'] and invs[i]['amount'] is not None and round(invs[i]['amount'] * 100) == it['cents'] and fits(it, i)]
            if len(h) == 1:
                diff = c[h[0]] - it['cents']
                give(it, h, f'不含税金额相等，差税额 {diff/100:.2f} 元，请看一眼')
    for it in items:                                                 # 两张、三张加起来正好，而且只有一种凑法
        if not it['co'] and not it['inv']:
            p = [i for i in sorted(pool(it)) if fits(it, i) and c[i] < it['cents']]
            sets = [(a, b) for x, a in enumerate(p) for b in p[x + 1:] if c[a] + c[b] == it['cents']]
            if not sets:
                sets = [(a, b, d) for x, a in enumerate(p) for y, b in enumerate(p[x + 1:], x + 1) for d in p[y + 1:] if c[a] + c[b] + c[d] == it['cents']]
            if len(sets) == 1:
                give(it, sets[0], f'{len(sets[0])} 张加起来相等')

    # 剩下的小票：一堆一堆地试放到还没有发票的行，挑最吻合的放法
    # （普通物品只认金额，不按类型猜）
    open_ = [it for it in items if not it['co'] and not it['inv']]
    piles = trips(invs, sorted(i for i in left if seller[i] not in companies and invs[i]['type'] != '物品'))
    opts = []
    for p in piles:
        last = max(pd.to_datetime(invs[i]['date'], errors='coerce') for i in p)
        opts.append([k for k, it in enumerate(open_) if all(fits(it, i) for i in p) and last <= it['date'] + pd.Timedelta(days=3)
                     and sum(c[i] for i in p) * 100 <= it['cents'] * 105 + 100000] + [None])
    written = {}
    for it in items:
        if it['pages'] != '':
            written[it['ph']] = int(it['pages'])
    have = {ph: sum(len(it['inv']) for it in items if it['ph'] == ph) for ph in written}
    best = [(-1, 0, 0), None]

    def score(plan):
        put = [sum(c[i] for p, k in zip(piles, plan) if k == j for i in p) for j in range(len(open_))]
        if any(s * 100 > it['cents'] * 105 + 100000 for s, it in zip(put, open_)):
            return None
        full = sum(s * 100 >= it['cents'] * 97 for s, it in zip(put, open_))
        n = dict(have)
        for p, k in zip(piles, plan):
            if k is not None and open_[k]['ph'] in n:
                n[open_[k]['ph']] += len(p)
        return full, -sum(abs(n[ph] - written[ph]) for ph in n), sum(put)

    def walk(plan):
        if len(plan) == len(piles):
            s = score(plan)
            if s and s > best[0]:
                best[:] = [s, list(plan)]
            return
        for k in opts[len(plan)]:
            walk(plan + [k])
    n_plans = 1
    for o in opts:
        n_plans *= len(o)
    if piles and n_plans <= 300_000:
        walk([])
        for p, k in zip(piles, best[1] or []):
            if k is not None:
                give(open_[k], p, GUESS)
    for it in items:                                                 # 最后再看一眼留给公司的那些里有没有金额正好相等的
        h = [i for i in sorted(left) if c[i] == it['cents'] and not it['co'] and not it['inv'] and fits(it, i)]
        if len(h) == 1:
            give(it, h, '金额相等，但这家公司也有直接付款，请看一眼')
    return sorted(left)


def account(cat, desc):
    return rule_account(cat + desc) or DEFAULT


def _check_lines(items, invs, left):
    """按原图内的明细检查金额串行。保留抄录值，指出两行供人复核。"""
    for j, it in enumerate(items):
        if it['pages'] == 0:
            found = [i for i in left if invs[i]['kind'] == '专票' and round(invs[i]['total']*100) == it['cents']
                     and (not it['co'] or norm_name(invs[i]['seller']) == norm_name(it['co']))
                     and _bill_rank(it, invs[i])[2]]
            if found:
                it['other_numbers'] = {invs[i]['number'] for i in found}
                _warn(it, f'单子上写附件 0 张，可是有一张金额正好的专票，{it["amt"]:,.2f} 元，请看一眼 ' +
                      '、'.join(_candidate(invs[i]) for i in found))
        if len(it['inv']) != 1 or not it['inv'][0][1].startswith('金额相等'):
            continue
        for other in items[:j]:
            if (it['ph'] != other['ph'] or it['cents'] == other['cents'] or len(other['inv']) != 1
                    or not other['inv'][0][1].startswith('金额相等')):
                continue
            a, b = (product_tags(x['cat'] + x['desc']) for x in (it, other))
            x, y = (product_tags(_goods(invs[r['inv'][0][0]])) for r in (it, other))
            if not (a & x or b & y) and a & y and b & x:
                why = (f'{other["desc"]} {other["amt"]:.2f} 元和{it["desc"]} {it["amt"]:.2f} 元，'
                       '这两行金额可能认反了，请看一眼原图和发票')
                for r in (other, it):
                    _warn(r, why, True)


def _line_account(it, bank, invs, single):
    text = it['cat'] + it['desc']
    form = rule_account(text)
    stated = rule_account(bank.replace('仓储服务', '仓储托管服务'))
    if form or re.search('物料|耗材', text):
        if single and stated and stated != (form or DEFAULT):
            # 单据写得比银行备注细（如单据是"货拉拉"，付款时只备注了"外地出差"），按单据记；付给公司的用途一般写得准，提醒一下
            if it['co']:
                _warn(it, f'银行用途“{bank}”和单据“{text}”科目不同，按单据记{(form or DEFAULT)[1]}，请看一眼')
        return form or DEFAULT
    goods = ' '.join(_goods(invs[i]) for i, _ in it['inv'])
    invoice = rule_account(goods.replace('仓储服务', '仓储托管服务'))
    choice = stated or invoice or DEFAULT
    source = f'根据银行用途“{bank}”' if stated else f'根据发票商品“{goods}”' if invoice else '暂按默认科目'
    conflict = bool(stated and invoice and stated != invoice)
    _warn(it, f'费用类别和用途未认出科目，{source}记{choice[1]}，请看一眼' +
          (f'，发票商品对应{invoice[1]}，暂不抵税' if conflict else ''), conflict)
    return choice


def _rent_matches(pay, invs, left, alternatives):
    """先留出实付房租水电的票，附件为零的报销单只检查剩下的专票。"""
    result, uncertain = {}, {}
    for r in pay.itertuples():
        mine = [i for i in left if norm_name(invs[i]['seller']) == r.cp_norm]
        cents = round(-r.amount*100)
        exact = [i for i in mine if round(invs[i]['total']*100) == cents]
        if len(exact) > 1:
            it = {'desc': r.purpose, 'cat': '', 'date': r.date}
            ranks = {i: _bill_rank(it, invs[i]) for i in exact}
            best = max(ranks.values())
            tied = [i for i in exact if ranks[i] == best]
            hit = tied[:1]
            alternatives.update(invs[i]['number'] for i in exact if i not in hit)
            if len({(_tax_key(invs[i]), _utility(invs[i])) for i in tied}) > 1:
                why = '同额房租水电票有不同配法，暂不抵税，请看一眼候选发票 ' + '、'.join(_candidate(invs[i]) for i in tied)
                uncertain.update(dict.fromkeys(tied, why))
        else:
            hit = subset_sum([(i, round(invs[i]['total']*100)) for i in mine], cents) or []
        left[:] = [i for i in left if i not in hit]
        result[r.Index] = hit, next((uncertain[i] for i in hit if i in uncertain), '')
    return result


def _utility(p):
    return bool(re.search('供电|水冰雪|自来水|电费|水费', p['items']))


# ---------- 出凭证 ----------
def _carried_invoices(month, origins, items, invs, paid, used):
    """旧单这月才付，允许补配收单当月未用的票。旧票不能流到其他单或房租里。"""
    seen = {p['number'] for p in invs}
    for m in sorted({origins[it['ph']] for it in items if not it['inv'] and it['pages'] != 0} - {month}):
        pending = [it for it in items if origins[it['ph']] == m and not it['inv']]
        old = [p for p in load_invoices(m) if p['number'] not in seen and not _invoice_issue(p, used)]
        if not old:
            continue
        assign_invoices(pending, old, paid)
        for it in pending:
            matched = []
            for i, why in it['inv']:
                if not os.path.exists(_usage_path(m)):
                    why += f'，没有 {m} 的发票使用记录，请看一眼'
                matched.append((len(invs), why))
                invs.append(old[i])
                seen.add(old[i]['number'])
            it['inv'] = matched


def build(month):
    """已付款的费用凭证和未付款报销单分开列。bundle.py 也用这个结果整理资料。"""
    origins, review = {}, {}
    bank = _active_payments()
    f, pay = load_forms(month, origins, bank), net_payments(month, bank)
    where = form_paths(month, {origins[ph] for ph in f['照片']})
    groups, unpaid, invs, rejected = [], [], [], []
    items, vouchers, missing, confirmed = [], [], [], {}
    for ph, why in photo_issues(f).items():
        rows = f[f['照片'] == ph]
        r = rows.iloc[0]
        missing.append([ph, r['付款对象'], r['单据日期'], rows['金额'].sum(min_count=1), why])
    for g in match_payments(f, pay, review):
        if g['bids']:
            groups.append(g)
        else:
            rows = f[f['照片'].isin(g['photos'])]
            r = rows.iloc[0]
            unpaid.append({'party': r['付款对象'], 'photos': g['photos'], 'date': r['单据日期'],
                           'amount': sum(round(x * 100) for x in rows['金额']) / 100, 'rows': rows.to_dict('records')})
            if r['照片'] in review:
                missing.append([r['照片'], r['付款对象'], r['单据日期'], unpaid[-1]['amount'], review[r['照片']]])
    history = _other_usage(month)
    for p in load_invoices(month):
        why = _invoice_issue(p, history)
        if why:
            missing.append([p['number'] or os.path.basename(p['path']), p['seller'], p['date'], p['total'], why])
            rejected.append(p)
        else:
            invs.append(p)
    for k, g in enumerate(groups):
        p = pay.loc[g['bids']]
        g['name'] = p['cp_name'].iloc[0]
        co = g['name'] if re.search('公司|门诊|商行|经营部|中心$', g['name']) else ''
        for r in f[f['照片'].isin(g['photos'])].itertuples():
            items.append({'g': k, 'ph': r.照片, 'cat': r.费用类别, 'desc': r.用途说明, 'amt': r.金额, 'cents': round(r.金额 * 100), 'co': co,
                          'date': pd.to_datetime(r.单据日期, errors='coerce') if r.单据日期 else pd.Timestamp(f'{month}-28'), 'pages': r.附件张数, 'inv': []})
    for it in items:
        if pd.isna(it['date']):
            it['date'] = pd.Period(month).end_time.normalize()
    paid = set(pay.loc[pay['cp_name'].str.contains('公司|门诊|商行|经营部'), 'cp_norm'])
    left = assign_invoices(items, invs, paid)
    _carried_invoices(month, origins, items, invs, paid, history)
    used = {i for g in groups for i in g['bids']}
    rentals = pay[pay['cp_name'].str.contains('物业甲|物业乙') & ~pay.index.isin(used)]
    alternatives = set()
    rent_matches = _rent_matches(rentals, invs, left, alternatives)
    _check_lines(items, invs, left)

    def tax_of(inv):
        return sum(round(num(invs[i]['tax']) * 100) for i, why in inv if invs[i]['kind'] == '专票' and not why.startswith('不含税金额相等')) / 100

    def doc(i, why, use):
        p = invs[i]
        return {'path': p['path'], 'kind': p['kind'], 'label': f'{p["kind"]}_{p["seller"]}_{p["total"]:.2f}', 'amount': p['total'], 'why': why, 'use': use, 'number': p['number']}

    for k, g in enumerate(groups):
        mine, p = [it for it in items if it['g'] == k], pay.loc[g['bids']]
        bank_use = '、'.join(dict.fromkeys(x for x in p['purpose'] if x))
        photo_review = {}
        for it in mine:
            it['acct'] = _line_account(it, bank_use, invs, len(mine) == 1)
            if it['ph'] in review:
                it['stop_tax'] = True
            photo_review.setdefault(it['ph'], []).extend(it.get('warnings', []))
        v = {'date': p['date'].max(), 'party': g['name'], 'bids': g['bids'], 'src': '、'.join(g['photos']), 'notes': [], 'missing': [], 'rows': [], 'docs': []}
        for ph in g['photos']:
            amount = sum(it['cents'] for it in mine if it['ph'] == ph) / 100
            notes = list(dict.fromkeys(filter(None, [review.get(ph), *photo_review[ph]])))
            v['notes'].extend(w for w in notes if w not in v['notes'])
            if ph in where:
                v['docs'].append({'path': where[ph], 'kind': '报销单', 'label': f'报销单 {amount:.2f}', 'amount': amount, 'why': '，'.join(notes), 'use': ''})
            else:
                v['missing'].append([ph, g['name'], str(p['date'].max().date()), amount, '找不到报销单原图，请核对'])
        per, tax = {}, 0.0
        for it in mine:
            t, ac = (0 if it.get('stop_tax') else tax_of(it['inv'])), ' '.join(it['acct'])
            per[ac] = (round(per.get(ac, 0) * 100) + it['cents'] - round(t * 100)) / 100
            tax = (round(tax * 100) + round(t * 100)) / 100
            got = sum(round(invs[i]['total'] * 100) for i, _ in it['inv'])
            why = '、'.join(dict.fromkeys(w for _, w in it['inv']))
            if why.startswith('不含税金额相等'):
                v['notes'].append(why)
            why = '，'.join(filter(None, [why, review.get(it['ph']), *it.get('warnings', [])]))
            v['docs'] += [doc(i, '，'.join([w, *it.get('warnings', [])]), it['desc']) for i, w in it['inv']]
            v['rows'].append([it['ph'], g['name'], it['cat'], it['desc'], it['amt'], ac,
                              '、'.join(f'{invs[i]["seller"]} {invs[i]["total"]:,.2f}（{invs[i]["kind"]}）' for i, _ in it['inv']), t or None, why])
            if not it['inv'] and it['pages'] == 0 and not it.get('warnings'):
                v['notes'].append(f'{it["desc"]} {it["amt"]:,.2f}：报销单上写附件 0 张，本来就没附发票')
            elif not it['inv'] and it['pages'] != 0:
                v['missing'].append([it['ph'], g['name'], it['desc'], it['amt'], '没有发票'])
            elif GUESS in why and got * 100 < it['cents'] * 97:
                v['missing'].append([it['ph'], g['name'], it['desc'], it['amt'], f'只找到 {len(it["inv"])} 张，共 {got/100:,.2f}，差 {(it["cents"] - got)/100:,.2f}'])
        for ph in g['photos']:   # 单子上写的附件张数
            n, w = sum(len(it['inv']) for it in mine if it['ph'] == ph), next(it['pages'] for it in mine if it['ph'] == ph)
            if w != '' and int(w) > n:
                v['notes'].append(f'报销单上写附件 {int(w)} 张，这里有 {n} 张')
        s = '报销员工各项费用'
        if mine[0]['co']:
            txt = ''.join(it['cat'] + it['desc'] for it in mine)
            m = re.search(r'(\d+)月', ''.join(it['desc'] for it in mine))
            if len(mine) == 1 and mine[0]['acct'] != account('', txt):
                txt = {'16019001': '网络设备', '56029002': '体检'}.get(mine[0]['acct'][0], mine[0]['acct'][1])
                m = re.search(r'(\d+)月', bank_use) or m
            s = ('支付' + (f'{m.group(1)}月' if m else '') + '外包服务费' if re.search('外包|仓储', txt) else '支付网络设备费用' if '设备' in txt
                 else '支付体检费' if '体检' in txt else '支付示例乙仓配送费')
        v['summary'] = s
        v['lines'] = [(ac, x, 0.0) for ac, x in per.items()] + ([(TAX, tax, 0.0)] if tax else [])
        v['lines'] += [(BANK, 0.0, round(-x, 2)) for x in p['amount']]
        confirmed.update({i: s for i in g['bids']})   # 给 yiqi_export 用：有报销单对上的就不用再人工确认
        vouchers.append(v)

    # 房租水电（没有报销单，凭发票和付款）
    for r in rentals.itertuples():
        used.add(r.Index)
        hit, warning = rent_matches[r.Index]
        s = r.purpose.split('/')[0]
        s = f'支付{s}' if '物业乙' in r.cp_name else s
        v = {'date': r.date, 'party': r.cp_name, 'bids': [r.Index], 'summary': s, 'src': f'发票 {len(hit)} 张' if hit else '银行付款', 'notes': [], 'missing': [], 'rows': [],
             'docs': [doc(i, '金额相等' if len(hit) == 1 else f'同一家公司 {len(hit)} 张加起来相等', s) for i in hit], 'lines': []}
        if hit:
            if warning:
                v['notes'].append(warning)
                v['docs'][0]['why'] = warning
            costs = {i: round(invs[i]['amount' if invs[i]['kind'] == '专票' and not warning else 'total'] * 100) for i in hit}
            water = sum(costs[i] for i in hit if _utility(invs[i]))
            util, rent = water / 100, (sum(costs.values()) - water) / 100
            t = 0 if warning else tax_of([(i, '') for i in hit])
            code = '56029101 管理费用-房租' if '物业乙' in r.cp_name else '56029003 管理费用-租赁费'
            v['lines'] = [(code, rent, 0.0)] + ([('56029105 管理费用-水电费', util, 0.0)] if util else [])
            if t or (not warning and all(not invs[i]['tax'] for i in hit)):
                v['lines'].append((TAX, t, 0.0))
            v['lines'].append((BANK, 0.0, -r.amount))
            v['rows'].append(['（银行付款）', r.cp_name, '房租水电', s, -r.amount, code, '、'.join(f'{invs[i]["total"]:,.2f}（{invs[i]["kind"]}）' for i in hit), t, v['docs'][0]['why']])
        else:
            v['missing'].append(['（银行付款）', r.cp_name, s, -r.amount, '没有发票'])
        vouchers.append(v)

    # 同一家公司多出来的发票：和那家的凭证放一起，再找找是不是以前哪笔付款的
    alternatives.update(no for it in items for no in it.get('other_numbers', ()))
    for i in list(left):
        if invs[i]['number'] in alternatives:
            continue  # 未选的同额候选保留在“没用上的发票”，不能又作额外附件登记使用。
        own = next((v for v in vouchers if norm_name(v['party']) == norm_name(invs[i]['seller'])), None)
        if own:
            old = bank[(bank['cp_norm'] == norm_name(invs[i]['seller'])) & ((bank['amount'] * 100).round() == -round(invs[i]['total'] * 100)) & ~bank.index.isin(used)]
            why = f'是 {old["date"].iloc[-1].date()} 付的那笔 {invs[i]["total"]:,.2f} 的发票，这次一起给的' if len(old) else '同一家公司开的，但金额和这笔付款不同，请看一眼'
            own['docs'].append(doc(i, why, ''))
            own['notes'].append(f'{invs[i]["seller"]} {invs[i]["total"]:,.2f} 的发票{why if len(old) else "金额和付款不同"}')
            left.remove(i)

    # 社保、公积金
    m = int(month[-2:])
    files = lambda word: month_files(month, word, ('.jpg', '.jpeg', '.png', '.bmp', '.xlsx', '.xls', '.pdf'))
    sp = os.path.join(ROOT, 'data', 'parsed', f'社保汇总_{month}.csv')
    from social import voucher, match_bank, extra_payments, checked_rows, SAVED
    try:
        d = csv_rows(sp, SAVED) if os.path.exists(sp) else None
        depts, issue = checked_rows(d, month)
    except (OSError, ValueError, KeyError) as exc:
        depts, issue = [], f'{month} {os.path.basename(sp)} 社保汇总表读不出来，请看原表（{exc}）'
    if depts:
        rows = voucher(m, depts)
        available = pay[~pay.index.isin(used)]
        hit = match_bank(rows[-1][4], available)
        if not hit:
            issue = f'{month} 社保汇总表 {rows[-1][4]:,.2f} 元和未使用的银行扣款对不上，请核对'
    if not issue:
        used.update(hit)
        notes = extra_payments(available, hit)
        confirmed.update({i: f'{m}月份社保' for i in hit})
        lines = [(f'{c} {n}', a, b) for _, c, n, a, b in rows[:-1]]
        lines += [(BANK, 0.0, round(-x, 2)) for x in pay.loc[hit, 'amount']]
        vouchers.append({'date': pay.loc[hit, 'date'].max(), 'party': '社保', 'bids': hit, 'summary': rows[-1][0], 'src': f'社保汇总表（{d["来源"].iloc[0]}）',
                         'lines': lines, 'notes': notes, 'missing': [], 'rows': [],
                         'docs': [{'path': x, 'kind': '社保汇总表', 'label': '社保汇总表', 'amount': rows[-1][4], 'why': '总计和银行扣款相等' + ('，另有扣款请看一眼' if notes else ''), 'use': ''}
                                  for x in files('社保') if os.path.basename(x) == d['来源'].iloc[0]]})
    else:
        missing.append(['社保汇总表', '税务局', '社保', None, issue])
    vs = load_vouchers()
    gj = pay[pay['cp_name'].str.contains('住房公积金') & ~pay.index.isin(used)]
    last = vs[vs['summary'].str.contains('份公积金', na=False) & (vs['month'] < month)]
    if len(gj):
        used.update(gj.index)
        v = {'date': gj['date'].iloc[0], 'party': '公积金', 'bids': list(gj.index), 'summary': f'计提{m}月份公积金', 'src': '金额和上月一样，照上月拆', 'notes': [], 'missing': [], 'rows': [], 'docs': [], 'lines': []}
        last = last[last['vid'] == last['vid'].iloc[-1]] if len(last) else last
        if sum(round(x * 100) for x in last.loc[last['acct_code'] == '10029101', 'cr']) == sum(round(-x * 100) for x in gj['amount']):   # 金额没变 → 照上月
            v['lines'] = [(f'{c} {n}', a, b) for c, n, a, b in zip(last['acct_code'], last['acct_name'], last['dr'], last['cr'])]
        social = {open(x, 'rb').read() for x in files('社保')}
        real = [x for x in files('公积金') if open(x, 'rb').read() not in social]
        v['docs'] = [{'path': x, 'kind': '公积金明细', 'label': '公积金明细', 'amount': None, 'why': '文件名', 'use': ''} for x in real]
        if not v['lines']:
            v['missing'].append(['（银行付款）', '住房公积金', '公积金', -gj['amount'].sum(), '金额和上月不同，需要缴存明细'])
        elif not real:
            v['missing'].append(['（银行付款）', '住房公积金', '公积金', -gj['amount'].sum(), '没有公积金明细' + ('（收到的公积金图和社保图是同一张）' if files('公积金') else '')])
        vouchers.append(v)

    vouchers.sort(key=lambda v: (pd.isna(v['date']), v['date']))
    n = 0
    seen = set()
    for v in vouchers:
        for bid in v['bids']:
            if bid in seen:
                raise ValueError(f'{month} 中行流水 {bid} 重复记入费用凭证，请核对 {v["party"]} 的付款')
            seen.add(bid)
        missing += v['missing']
        dr = sum(round(a * 100) for _, a, _ in v['lines'])
        cr = sum(round(b * 100) for _, _, b in v['lines'])
        if dr != cr:
            reason = f'借贷不平，借方 {dr/100:,.2f} 元、贷方 {cr/100:,.2f} 元，这张未出凭证，请核对{v["summary"]}'
            missing.append([v['src'], v['party'], str(v['date'].date()), cr/100, reason])
            for bid in v['bids']:
                confirmed.pop(bid, None)
            numbers = {doc.get('number') for doc in v['docs']}
            left.extend(i for i, p in enumerate(invs) if p['number'] in numbers and i not in left)
            v['lines'], v['rows'] = [], []
        if v['lines']:
            n += 1
            v['no'] = f'费-{n:02d}'
        else:
            v['no'] = ''
    if history is not None:
        _save_usage(month, vouchers)
    return {'vouchers': vouchers, 'left': [invs[i] for i in left] + rejected, 'missing': missing, 'confirmed': confirmed,
            'invoices': invs + rejected, 'unpaid': unpaid}


def main():
    month = sys.argv[1]
    r = build(month)
    for doc, party, desc, amount, why in r['missing']:
        if why.startswith(('照片认得不准', '发票', '专票', '价税合计', '这张发票', '其他月份', '找不到报销单', '借贷不平', month)) or '可能认反了' in why:
            value = f'{amount:,.2f} 元' if pd.notna(amount) else ''
            print(f'!! {month} {doc} {party} {desc} {value} {why}')
    for v in r['vouchers']:
        for note in v['notes']:
            if '看一眼' in note:
                amount = sum(round(b * 100) for ac, _, b in v['lines'] if ac == BANK)
                print(f'!! {v["date"].date()} {v["party"]} {amount/100:,.2f} 元 {v["src"]} {note}')
    for u in r['unpaid']:
        extra = ''.join(x[-1] for x in r['missing'] if x[0] in u['photos'])
        print(f'!! {u["date"]} {u["party"]} 报销 {u["amount"]:,.2f} 元还没找到付款，未记账（{"、".join(u["photos"])}）{extra}')
    pd.DataFrame(r['confirmed'].items(), columns=['bid', 'summary']).to_csv(os.path.join(ROOT, 'data', 'parsed', f'费用付款_{month}.csv'), index=False, encoding='utf-8-sig')
    out = []
    for v in r['vouchers']:
        for j, (ac, a, b) in enumerate(v['lines']):
            out.append({'记账日期': v['date'].strftime('%Y-%m-%d') if j == 0 and pd.notna(v['date']) else '', '凭证号': v['no'] if j == 0 else '', '摘要': v['summary'],
                        '科目': ac, '借方金额': a or None, '贷方金额': b or None, '依据': v['src'] if j == 0 else ''})
    path = os.path.join(ROOT, 'out', f'费用凭证草稿_{month}.xlsx')
    with delivery.excel_writer(path) as w:
        pd.DataFrame(out, columns=['记账日期', '凭证号', '摘要', '科目', '借方金额', '贷方金额', '依据']).to_excel(w, sheet_name='凭证草稿', index=False)
        pd.DataFrame([x for v in r['vouchers'] for x in v['rows']], columns=['单据', '收款人', '费用类别', '用途', '金额', '科目', '对上的发票', '可抵扣税额', '怎么对上的']).to_excel(w, sheet_name='单据对发票', index=False)
        pd.DataFrame(r['missing'], columns=['单据', '收款人', '用途', '金额', '说明']).to_excel(w, sheet_name='缺的资料', index=False)
        pd.DataFrame([[p['number'], p['date'], p['kind'], p['seller'], p['total']] for p in r['left']], columns=['发票号', '日期', '类型', '销方', '价税合计']).to_excel(w, sheet_name='没用上的发票', index=False)
        pd.DataFrame([[u['date'], u['party'], u['amount'], '、'.join(u['photos']), '、'.join(x['用途说明'] for x in u['rows'])]
                      for u in r['unpaid']], columns=['单据日期', '付款对象', '金额', '照片', '用途']).to_excel(w, sheet_name='还没付款的报销单', index=False)
    tidy(path)
    delivery.save(month, '费用', lambda: delivery.expense_rows(month, out, r['vouchers']))
    n = sum(1 for v in r['vouchers'] if v['lines'])
    print('写入', path, f'{n} 张 {len(out)} 行；发票 {len(r["invoices"])} 张，没用上 {len(r["left"])} 张；缺资料 {len(r["missing"])} 处')


if __name__ == '__main__':
    main()
