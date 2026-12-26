"""python -E -X utf8 src/spotcheck.py YYYY-MM。只出抽查表，绝不改导入表。"""
from collections import Counter, defaultdict
from decimal import InvalidOperation
from itertools import islice
from pathlib import Path
import hashlib
import json
import math
import random
import re
import sys
import unicodedata
import zipfile

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.datavalidation import DataValidation

import common
import delivery as d
from common import norm_name
from delivery import cents
from classify import UNRELIABLE
from parse import _header, _num, read_table
from review_excel import note, table

HEAD = ['序号', '为什么抽到它', '日期', '对方户名', '收入', '支出', '银行用途', '我们写的摘要',
        '我们为什么这么写', '流水 PDF 第几页第几行', '导入文件第几行', '对不对（会计填：对 / 不对）', '应该是（不对的话填）', '流水号']
FIELDS = ['月份', '哪一行', '为什么抽到', '对不对', '应该是什么', '导入文件', '导入文件行号',
          '日期', '流水号', '金额', '对方户名']
INFERRED = {'short-name-guess', 'account', 'keyword', 'bank-purpose', '卖家名单'}
HISTORY = {'history', 'history-weak', 'template-history', 'voucher-history'}


def is_fee(r):
    return r['交易类型'] in ('收费', '代发收费') or bool(
        re.search('手续费|结算费', r['我们写的摘要'] + r['银行用途']))


def large_candidate(r):
    text = ' '.join((r['我们写的摘要'], r['银行用途'], r['交易类型']))
    if is_fee(r) or re.search('工资|薪金|薪酬|代发划转|代发退划', text):
        return False
    if re.search(r'互转|支付宝.*(?:充值|提现|转.*(?:公户|对公|银行|中行))|(?:转|提现|充值).*支付宝', text):
        return False
    if r['渠道'] == '支付宝' and re.search('充值|提现', text):
        return False
    return not ('支付宝' in r['对方户名'] and not r['订单公司']
                and re.search('充值|提现|公户|转账', text))


def upper95(n, wrong):
    """单侧 Clopper-Pearson 上限。求 P(X<=wrong)=0.05，按相邻项的比值累加以免溢出。"""
    if n == 0:
        return None
    if wrong == n:
        return 1.0
    if wrong == 0:
        return -math.expm1(math.log(0.05) / n)
    low, high = wrong/n, 1.0
    choose = math.lgamma(n+1) - math.lgamma(wrong+1) - math.lgamma(n-wrong+1)
    for _ in range(55):
        p = (low+high)/2
        if p == 1:
            break
        term = math.exp(choose + wrong*math.log(p) + (n-wrong)*math.log1p(-p))
        prob = term
        for i in range(wrong, 0, -1):
            term *= i/(n-i+1) * (1-p)/p
            prob += term
            if term < 1e-17 or prob > .05:
                break
        if prob > .05:
            low = p
        else:
            high = p
    return high


def previous_writing(month, selected):
    """只用以前月份能查到的写法。模板、凭证、交付表分开计数，避免同一笔算三遍。"""
    history = defaultdict(list)
    wanted = {norm_name(r['订单公司'] or r['对方户名']) for r, _ in selected}

    def add(source, name, day, amount, summary):
        day = d.date(day)
        name = norm_name(name)
        if (name in wanted and name and summary and amount and day[:7] < month
                and re.fullmatch(r'\d{4}-\d{2}-\d{2}', day)):
            history[source, name, amount > 0].append((day, summary))

    if any(r['依据'] == 'template-history' for r, _ in selected):
        for path in Path(common.RAW, 'yiqi_template').glob('*.xlsx'):
            if path.name.startswith('~$'):
                continue
            try:
                rows = read_table(path, ['对方户名', '入账日期', '收入金额', '支出金额', '支付摘要'],
                                  amounts=['收入金额', '支出金额'])
                for r in rows.itertuples():
                    add('模板', r.对方户名, r.入账日期, cents(r.收入金额) - cents(r.支出金额), r.支付摘要)
            except Exception as e:
                print(f'!! {path.name} 没读到历史写法，抽查表改用其他记录（{e}）')

    labels = d.read(d.parsed('bank_labeled.csv'))
    vouchers = defaultdict(list)
    for v in d.read(d.parsed('vouchers.csv')):
        if d.book_month(v) < month:
            vouchers[v.get('vid')].append(v)
    seen = set()
    ambiguous = {r.get('vid') for r in labels if r.get('link_method') in UNRELIABLE}
    for r in labels:
        if r.get('link_method') in UNRELIABLE or d.date(r['date'])[:7] >= month:
            continue
        name, vid = r['cp_name'], r.get('vid')
        if norm_name(name) not in wanted:
            continue
        lines = vouchers.get(vid, [])
        amount = cents(r['amount'])
        own = [v for v in lines if v.get('aux_name') and d.same(v['aux_name'], name)
               and (cents(v['cr']) - cents(v['dr'])) * amount > 0]
        # 合并凭证的标签摘要可能来自另一家，只认本公司的原行。
        if own:
            summary = next((v['summary'] for v in own if v.get('summary')), '')
        elif any(v.get('aux_name') for v in lines):
            continue
        else:
            summary = r.get('summary')
        add('流水', name, r['date'], amount, summary)
        code = (own[0] if own else r).get('acct_code', '')
        if code.startswith(('1122', '1123')):
            add('往来科目', name, r['date'], amount, code[:4])
        key = vid, name, amount > 0
        if not vid or key not in seen:
            add('凭证', name, r['date'], amount, summary)
            seen.add(key)
    for vid, lines in vouchers.items():
        if vid in ambiguous or not any(v['acct_code'] == d.BANK for v in lines):
            continue
        for v in lines:
            name = v.get('aux_name')
            amount = cents(v['cr']) - cents(v['dr'])
            key = vid, name, amount > 0
            if name and key not in seen:
                add('凭证', name, v['date'], amount, v['summary'])
                seen.add(key)
    for path in d.parsed('.').glob('交付_*.csv'):
        if re.fullmatch(r'交付_(支付宝_)?\d{4}-\d{2}', path.stem) and path.stem[-7:] < month:
            channel = '支付宝' if '支付宝' in path.stem else '中行'
            for r in d.read(path):
                add(channel, r.get('订单公司') or r['对方户名'], r['日期'], cents(r['金额']), r['我们写的摘要'])
    return history


def add_evidence(month, selected):
    partners = defaultdict(set)
    for file in ('partners.csv', 'partners_new.csv'):
        for p in d.read(d.parsed(file)):
            if p['kind'] in ('customer', 'supplier'):
                partners[norm_name(p['name'])].add('门店' if p['kind'] == 'customer' else '供应商')
    past = past_companies(month)
    history = previous_writing(month, selected)
    for r, _ in selected:
        name = norm_name(r['订单公司'] or r['对方户名'])
        roles = partners.get(name, set())
        if roles:
            r['名单'] = '和'.join(sorted(roles))
            r['首次'] = name not in past and not any(d.same(name, other) for other in past)
        sources = {'template-history': ('模板', '中行', '流水'),
                   'voucher-history': ('凭证', '中行', '流水')}.get(r['依据'], ('流水', '中行', '凭证'))
        if r['渠道'] == '支付宝':
            sources = ('支付宝',)
        for source in (*sources, '往来科目'):
            records = history[source, name, r['分'] > 0]
            target, action = r['我们写的摘要'], '这么写'
            if source == '往来科目':
                if r['依据'] != 'account' or r['说明'] not in HISTORY:
                    continue
                # 旧凭证只证明科目一致时，不能说摘要也一样。
                target = {'收到货款': '1122', '货款退回': '1122', '供应商货款退回': '1123'}.get(target)
                action = '记在应收账款' if target == '1122' else '记在预付账款'
            hits = [day for day, text in records if text == target]
            if hits:
                day = max(hits)
                count = f'以前 {len(hits)} 次都{action}' if len(hits) == len(records) else f'以前有 {len(hits)} 次{action}'
                r['历史说明'] = f'{count}，最近一次是 {int(day[5:7])}月{int(day[8:])}日'
                break


def explain(r):
    source, why = r['依据'], r['说明']
    purpose = r.get('银行用途', '').strip()
    summary = r['我们写的摘要']
    if source in ('meituan-order', '美团订单', '1688订单') or r.get('订单公司'):
        if why:
            return why
        if summary == '货款退回':
            return f"退款上的号和原来付款的号一样，那笔是付给{r['对方户名']}的"
        platform = '1688' if '1688' in source else '美团' if '美团' in source else ''
        return f"{platform}订单和金额对上了，卖家是{r.get('订单公司') or r['对方户名']}"
    if source == 'form':
        return '付款和报销单对上了'
    if source == 'reversal':
        return '冲正，照原来那笔的摘要填写'
    if r.get('交易类型') == '实时缴税':
        return '银行写的是缴税' + ('，金额和上个月计提的税或社保对得上' if source == 'month-template' else '')
    if source in ('keyword', 'bank-purpose', 'deposit-keyword') and purpose:
        return '用途写了“' + purpose + '”'
    if r.get('历史说明'):
        return r['历史说明']
    if source in HISTORY and why and why not in HISTORY:
        return why
    if r.get('名单'):
        return ('第一次出现，' if r.get('首次') else '') + '名单上是' + r['名单']
    if source == '卖家名单':
        return '对方在1688的卖家名单里'
    if why == 'new-store':
        return '第一次出现，先按门店收货款处理'
    if why == 'customer-refund':
        return f'用途写了“{purpose}”，按门店退款处理' if purpose else '按门店退款处理'
    if source == 'short-name-guess':
        return '按供应商处理，简称从公司名里取' + (f'，用途写了“{purpose}”' if purpose else '')
    if source == '支付宝账单':
        if '售后' in summary:
            return '个人或平台转来退款，按售后处理'
        if '互转' in summary:
            return '支付宝账单写的是充值'
        if '货款退回' in summary:
            return '以前的供应商转回款项，按退货款处理'
    if purpose:
        return '用途写了“' + purpose + '”'
    if source in HISTORY or why in HISTORY:
        return '以前同一户名这样记过，没留下具体次数和日期'
    if source in ('rule', 'month-template') and r.get('交易类型'):
        return f"银行交易类型是“{r['交易类型']}”"
    if source == 'keyword' and r.get('对方户名'):
        return '按户名“' + r['对方户名'] + '”判断'
    if why == 'partners':
        return '按往来名单填写，没留下当时的类别'
    return why if why and re.search('[一-鿿]', why) else '没有留下依据'


def past_companies(month):
    names = set()
    for file in ('bank_boc.csv', 'bank_labeled.csv', 'alipay.csv'):
        for r in d.read(d.parsed(file)):
            if r.get('date') and d.date(r['date'])[:7] < month:
                names.add(norm_name(r['cp_name']))
    if not d.parsed('alipay.csv').exists():
        from ali import load_alipay
        for r in load_alipay().itertuples():
            if r.time.strftime('%Y-%m') < month:
                names.add(norm_name(r.cp_name))
    for path in d.parsed('.').glob('交付_*.csv'):
        if re.fullmatch(r'交付_(支付宝_)?\d{4}-\d{2}', path.stem) and path.stem[-7:] < month:
            names.update(norm_name(r.get('订单公司') or r['对方户名']) for r in d.read(path))
    return names


def candidates(month):
    rows = {}
    seen = Counter()
    for kind in ('中行', '支付宝'):
        path = d.snapshot(month, kind)
        saved = d.read(path)
        current = d.output(d.TITLES[kind], month)
        if current.exists():
            # 老月份可能只有当前表。只有原行还相同才能用留底的依据。
            try:
                data = d.current(month, kind)
            except Exception as e:
                print(f'!! {current.name} 抽查时未使用，请核对导入表（{e}）')
                continue
            for r, old in zip(data, saved):
                if (r['日期'] == old['日期'] and cents(r['金额']) == cents(old['金额']) and cents(r['余额']) == cents(old['余额'])
                        and (not r['流水号'] or d.key(r) == d.key(old))
                        and r['对方户名'] == old['对方户名'] and r['我们写的摘要'] == old['我们写的摘要']):
                    for k in ('说明', '订单公司', '依据', '银行用途', '流水号', '页', '行', '交易类型'):
                        r[k] = old[k]
                    if old['待确认'] == '是':
                        r['待确认'] = '是'
        else:
            data = saved
        for r in data:
            if r['待确认'] == '是' or not r['我们写的摘要'] or is_fee(r):
                continue
            base = (kind, *d.key(r), norm_name(r['对方户名']))
            seen[base] += 1
            uid = json.dumps([*base, seen[base]], ensure_ascii=False)
            rows[uid] = dict(r, 渠道=kind, 分=cents(r['金额']))
    return rows


def sample(month, rows):
    # 另补旧月份会改变“首次出现”的名单。只要本月可选的流水不变，就沿用第一次的选择。
    path = d.parsed(f'抽查选行_{month}.csv')
    # 旧版选行可能包含互转、工资或过多同一家。首次用新规则时重选一次。
    fields = [(k, rows[k]['订单公司'], large_candidate(rows[k])) for k in sorted(rows)]
    stamp = hashlib.sha256(json.dumps(fields, ensure_ascii=False).encode()).hexdigest()
    saved = d.read(path)
    if saved and all(x['流水清单'] == stamp and x['定位'] in rows for x in saved):
        return [(rows[x['定位']], x['原因']) for x in saved]
    rng = random.Random(month)
    ranked = sorted(rows, key=lambda k: (-abs(rows[k]['分']), k))
    left = Counter(r['渠道'] for r in rows.values())
    reserve = {'中行': 20, '支付宝': 5}
    chosen = {}

    def pick(count, reason, test, distinct=False):
        companies = set()
        for k in ranked:
            r = rows[k]
            co = norm_name(r['订单公司'] or r['对方户名'])
            if (k in chosen or left[r['渠道']] <= reserve[r['渠道']] or
                    (distinct and co in companies) or not test(r, co)):
                continue
            chosen[k] = reason
            left[r['渠道']] -= 1
            companies.add(co)
            count -= 1
            if not count:
                break

    large_names = []

    def pick_large(count, reason, incoming):
        selected = []
        alipay = 0
        for k in ranked:
            r = rows[k]
            if not r['分'] or (r['分'] > 0) != incoming or not large_candidate(r):
                continue
            co = r['订单公司'] or r['对方户名']
            if co and sum(d.same(co, name) for name in large_names) >= 2:
                continue
            if r['渠道'] == '支付宝':
                if alipay >= count // 2:
                    continue
                alipay += 1
            selected.append(k)
            large_names.append(co)
            if len(selected) == count:
                break
        # 中行候选不足时，实际入选的支付宝笔数也不能超过中行。
        remaining = len(selected) - alipay
        for k in selected:
            r = rows[k]
            if r['渠道'] == '支付宝':
                if not remaining:
                    large_names.remove(r['订单公司'] or r['对方户名'])
                    continue
                remaining -= 1
            chosen[k] = reason
            left[r['渠道']] -= 1

    pick_large(8, '大额付款', False)
    pick_large(5, '大额收款', True)
    past = past_companies(month)
    pick(7, '以前没出现过的公司', lambda r, co: co not in past and re.search('公司|店|厂|商行|中心|经营部|商贸|合作社', co)
         and not any(d.same(co, old) for old in past), True)
    pick(5, '靠推断填写', lambda r, co: r['依据'] in INFERRED and r['说明'] not in HISTORY)
    for kind, n in reserve.items():
        pool = sorted(k for k, r in rows.items() if k not in chosen and r['渠道'] == kind)
        for k in rng.sample(pool, min(n, len(pool))):
            chosen[k] = '随机抽查（' + kind + '）'
    records = [dict(流水清单=stamp, 定位=k, 原因=why) for k, why in chosen.items()]
    if records:
        d.write(path, records, list(records[0]))
    return [(rows[k], why) for k, why in chosen.items()]


def feedback(path, month):
    # 销项原表可能有几十万行明细，不能为了找回表把全表的文字都读进来。
    with zipfile.ZipFile(path) as archive:
        if '发票基础信息'.encode() in archive.read('xl/workbook.xml'):
            return []
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = book.worksheets[0]
        lines = sheet.iter_rows(values_only=True)
        keys = ['序号', '为什么抽到', '日期', '对方户名', '收入', '支出', '导入文件', '对不对', '应该是']
        for num, row in enumerate(islice(lines, 10), 1):
            text = [re.sub(r'\s+', '', str(x or '')) for x in row]
            if sum(any(x.startswith(k) for x in text) for k in ('为什么抽到', '对不对', '应该是')) >= 2:
                break
        else:
            return []
        aliases = {x: k for k in keys for x in text if x.startswith(k)}
        try:
            _, cols = _header([text], keys, ['流水号'], aliases)
        except ValueError as e:
            raise ValueError(f'第{num}行{str(e).split("表头")[-1]}') from None
        page = next((i for i, x in enumerate(text) if 'PDF' in x), None)
        result = {}
        for lineno, row in enumerate(lines, num + 1):
            values = {k: str(row[i] or '').strip() if i < len(row) else '' for k, i in cols.items()}
            if values['对不对'] not in ('对', '不对'):
                continue
            date = d.date(unicodedata.normalize('NFKC', values['日期']))
            if not re.fullmatch(r'20\d\d-\d\d-\d\d', date):
                print(f'!! {Path(path.name).name} 第{lineno}行「日期」列无法识别，请核对抽查回复')
                continue
            when = date[:7]
            if month and when != month:
                continue
            reason = values['为什么抽到']
            where = unicodedata.normalize('NFKC', values['导入文件'])
            kind = '支付宝' if '支付宝' in reason + where + (str(row[page]) if page is not None else '') else '中行'
            n = re.search(r'\d+', where)
            if not n:
                print(f'!! {Path(path.name).name} 第{lineno}行「导入文件第几行」列缺行号，请核对')
                continue
            money = []
            for col in ('收入', '支出'):
                try:
                    money.append(cents(_num(values[col])))
                except (ValueError, InvalidOperation, OverflowError):
                    print(f'!! {Path(path.name).name} 第{lineno}行「{col}」列金额读不出，请核对抽查回复')
                    break
            if len(money) != 2:
                continue
            inc, exp = money
            result[when, kind, n[0]] = dict(zip(FIELDS, (when, values['序号'], reason, values['对不对'],
                values['应该是'], kind, n[0], date, values.get('流水号', ''), f'{(inc-exp)/100:.2f}', values['对方户名'])))
        return list(result.values())
    finally:
        book.close()


def returned(month, all_months=False):
    # 登记顺序优先，后收到的同名补件可能保留了较早的“修改时间”。
    try:
        batches = common.batch_table().to_dict('records')
    except Exception as e:
        print(f'!! 批次月份.csv 读不出来，请核对批次顺序，暂按回复文件时间处理（{e}）')
        batches = []
    dirs = [Path(common.RAW, x['目录']) for x in batches if x['月份'] >= month]
    root = Path(common.RAW, '收到的')
    files = {}
    if root.exists():
        for p in root.rglob('*.xlsx'):
            if not any(p.is_relative_to(Path(common.RAW, x['目录'])) for x in batches) and '换下来的旧文件' not in p.parts:
                files[p] = -1
    for i, folder in enumerate(dirs):
        for p in folder.rglob('*.xlsx'):
            files[p] = i
    latest = {}
    for path in sorted(files, key=lambda p: (files[p], p.stat().st_mtime_ns, p.name), reverse=True):
        if path.name.startswith('~$'):
            continue
        try:
            with path.open('rb') as f:
                rows = feedback(f, None if all_months else month)
        except Exception as e:
            if '抽查' in path.name or '回表' in path.name or '第' in str(e):
                print(f'!! {path.name} 抽查回复未使用，请核对原表（{e}）')
            continue
        for m in {x['月份'] for x in rows}:
            if m not in latest:
                latest[m] = [x for x in rows if x['月份'] == m]
    return [x for m in sorted(latest) for x in latest[m]]


def current_positions(month, kind):
    """导入表没有流水号时，先用日期、金额、余额和户名回查流水或交付记录。"""
    path = d.output(d.TITLES[kind], month)
    positions = defaultdict(list)
    if not path.is_file():
        return positions
    try:
        table = read_table(path, ['入账日期', '对方户名', '收入金额', '支出金额', '余额'],
                           ['流水号'], amounts=['收入金额', '支出金额', '余额'])
        refs = defaultdict(set)
        source = d.bank_data(month) if kind == '中行' else []
        if not source:
            source = d.read(d.snapshot(month, kind))
        for r in source:
            day, ref, amount, balance = d.key(r)
            name = norm_name(r.get('cp_name') or r.get('对方户名'))
            refs[day, amount, name, balance].add(ref)
        for r in table.itertuples():
            key = d.date(r.入账日期), cents(r.收入金额) - cents(r.支出金额), norm_name(r.对方户名)
            matches = refs[(*key, cents(r.余额))]
            ref = d.key({'流水号': getattr(r, '流水号', '')})[1]
            if not ref and len(matches) == 1:
                ref = next(iter(matches))
            positions[key].append((ref, r.Index))
    except Exception as e:
        print(f'!! {path.name} 无法核实当前行号，请按原交易核对（{e}）')
        positions.clear()
    return positions


def original_refs(month, kind):
    """旧抽查表没留号，只有交付时的行号、日期、金额和户名都吻合才补号。"""
    refs = {}
    for row in d.read(d.snapshot(month, kind)):
        day, ref, amount, _ = d.key(row)
        refs[row['导入文件行号'], day, amount, norm_name(row['对方户名'])] = ref
    return refs


def collect(month):
    path = d.parsed('抽查结果.csv')
    history = d.read(path)
    latest = returned(month, all_months=True)
    received = {x['月份'] for x in latest}
    if latest:
        history = [x for x in history if x['月份'] not in received] + latest
        history.sort(key=lambda x: x['月份'])
        d.write(path, history, FIELDS)
    positions, original = {}, {}
    for x in history:
        m, kind = x['月份'], x['导入文件']
        if (m == month or m in received) and x['对不对'] == '不对':
            fix = '改成“' + x['应该是什么'] + '”' if x['应该是什么'] else '会计还没写应该是什么，请补问'
            if (m, kind) not in positions:
                positions[m, kind] = current_positions(m, kind)
            day, ref, amount, _ = d.key(x)
            name = x.get('对方户名', '')
            if day and not ref:
                if (m, kind) not in original:
                    original[m, kind] = original_refs(m, kind)
                ref = original[m, kind].get((x['导入文件行号'], day, amount, norm_name(name)), '')
            hits = [n for serial, n in positions[m, kind].get((day, amount, norm_name(name)), ())
                    if not ref or ref == serial]
            transaction = (f'{name or "户名空白"} {day} {amount/100:,.2f} 元 流水号{x.get("流水号") or ref or "未留"}'
                           if day else f'原抽查序号{x["哪一行"]}，旧记录未留交易明细')
            if len(hits) == 1:
                print(f'!! {m} {kind}导入表第 {hits[0]} 行，{fix}。{transaction}。导入表没有自动修改。')
            else:
                print(f'!! {m} {kind} {transaction}，无法唯一定位当前行，请核对原交易。会计意见为{fix}。导入表没有自动修改。')
    random_rows = [x for x in history if x['为什么抽到'].startswith('随机') and x['对不对'] in ('对', '不对')]
    n = len(random_rows)
    wrong = sum(x['对不对'] == '不对' for x in random_rows)
    upper = upper95(n, wrong)
    if not n:
        text = '随机抽的累计看了 0 行，暂时还不能估计错误率。'
    else:
        text = (f'随机抽的累计看了 {n} 行，错了 {wrong} 行。按 95% 的把握估计，'
                f'这部分错误率不超过 {math.ceil(upper*10000)/100:.2f}%。')
    print(text)
    return history, text


def run(month):
    history, text = collect(month)
    chosen = sample(month, candidates(month))
    add_evidence(month, chosen)
    book = Workbook()
    ws = book.active
    ws.title = '抽查表'
    note(ws, 1, f'{month} 约需 5 到 10 分钟。请核对摘要和对方，在黄色列选“对”或“不对”，选“不对”时在最后一列写正确内容，填好发回即可。', 13)
    rows = []
    for n, (r, why) in enumerate(chosen, 1):
        pos = ('支付宝账单（没有 PDF）' if r['渠道'] == '支付宝' else
               f'中行第 {r["页"]} 页第 {r["行"]} 行' if r['页'] else '中行，原表没留页码')
        rev = r['交易类型'] == '冲正'
        income = (r['分'] > 0) != rev
        rows.append([n, why, r['日期'], r['对方户名'], r['分']/100 if income else None,
                     None if income else -r['分']/100, r['银行用途'], r['我们写的摘要'], explain(r), pos,
                     int(r['导入文件行号']), None, None, r['流水号']])
    table(ws, HEAD, [8, 22, 15, 30, 15, 15, 25, 27, 38, 23, 16, 20, 32, 28],
          rows, start=2, money=(5, 6), inputs=(12, 13), freeze=2)
    ws.column_dimensions['N'].hidden = True
    valid = DataValidation(type='list', formula1='"对,不对"', allow_blank=True, showErrorMessage=True)
    valid.error = '请从下拉框选择“对”或“不对”。'
    ws.add_data_validation(valid)
    valid.add(f'L3:L{max(3, 2 + len(rows))}')
    cumulative = book.create_sheet('累计')
    note(cumulative, 1, text, 5, height=44)
    note(cumulative, 2, '只算随机抽中且已经填了的行。大额、新公司和特意挑的行都不算。', 5)
    stats = []
    for m in sorted({x['月份'] for x in history}):
        subset = [x for x in history if x['月份'] == m and x['为什么抽到'].startswith('随机')]
        stats.append([m, len(subset), sum(x['对不对'] == '不对' for x in subset),
                      sum(x['月份'] == m for x in history) - len(subset), '只统计已填的行'])
    table(cumulative, ['月份', '随机看了多少行', '随机错了多少行', '另挑的看了多少行', '说明'],
          [16, 20, 20, 22, 24], stats, start=4)
    path = d.output('抽查表', month)
    path.parent.mkdir(exist_ok=True)
    book.save(path)
    print('写入', path, len(rows), '行')


if __name__ == '__main__':
    run(sys.argv[1])
