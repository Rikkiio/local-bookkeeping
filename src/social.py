"""社保缴费汇总表（照片、截图或 Excel）→ 计提 + 缴纳凭证。

示例成本分组中，示例甲部、示例乙仓 → 管理费用-社会保险费；示例丙部 → 销售费用-社会保险费；
个人部分 → 其他应收款-社保个人承担；总计 = 当月银行扣的社保（可能分两三笔扣）。

图片用本地视觉模型认，Excel 直接读。下面几条全部对上才会用：
  每行 单位 + 个人 = 应缴；每列各部门相加 = 总计；所属期是本月；总计 = 银行扣款；
  单位 > 个人（防两列读反）；各部门和上次凭证差不到一倍（防部门名对错行）。
表里 12 个数字，每个都在两条等式里，认错任何一个都会被发现。对不上就不出凭证，写明原因给人看。

用法:
  python src/social.py 2026-11 [--no-vision]   → data/parsed/社保汇总_2026-11.csv
实在认不出时可以自己填这个 csv，"来源"写"手工"、"核对"写"通过"，程序就不会再覆盖。
"""
import os, re, sys
from collections import Counter
from pathlib import Path
import pandas as pd
from PIL import Image
import common
from common import PARSED, load_bank, load_vouchers, month_files, tax_kind_with_basis
from link import subset_sum
from vision_ocr import MODEL, ask_json, ensure_ollama, num, prepare, table_rows, csv_rows

DEPT = {'示例甲部': ('56029001', '管理费用-社会保险费'), '示例乙仓': ('56029001', '管理费用-社会保险费'),
        '示例丙部': ('56019001', '销售费用-社会保险费')}
PAYABLE = ('22119102', '应付职工薪酬-社会保险费')
PERSONAL = ('12219101', '其他应收款-社保个人承担')
BANK = ('10029101', '银行存款-中国银行')

PROMPT = """这是一张中文"社保缴费汇总表"。请把表格内容按下面的 JSON 格式原样抄出来，只输出 JSON：
{"纳税人名称": "", "费款所属期": "YYYY-MM至YYYY-MM",
 "明细": [{"部门": "", "单位部分合计": 0.00, "个人部分合计": 0.00, "应缴金额合计": 0.00}],
 "总计": {"单位部分合计": 0.00, "个人部分合计": 0.00, "应缴金额合计": 0.00}}
要求：明细每个部门一行，"总计"那一行只放在"总计"里；数字照着图上抄，不要自己计算；看不清的填空字符串。"""
COLS = ('单位部分合计', '个人部分合计', '应缴金额合计')
SAVED = ['部门', '单位部分', '个人部分', '来源', '核对']
MARK = '原件指纹'     # 认的是哪一份原件，之后换了照片才知道要重认


def fingerprint(path):
    import hashlib
    with open(path, 'rb') as f:
        return hashlib.md5(f.read()).hexdigest()


def voucher(month_no, rows):
    """rows: [(部门, 单位部分, 个人部分)] → [(摘要, 科目编码, 科目名, 借, 贷)]"""
    s = f'计提{month_no}月份社保'
    unit = round(sum(r[1] for r in rows), 2)
    pers = round(sum(r[2] for r in rows), 2)
    out = [(f'{s}-{d}', *DEPT.get(d, ('（科目待定）', f'社会保险费-{d}')), round(u, 2), 0.0) for d, u, _ in rows]
    out += [(s, *PAYABLE, 0.0, unit), (s, *PAYABLE, unit, 0.0), (s, *PERSONAL, pers, 0.0),
            (s, *BANK, 0.0, round(unit + pers, 2))]
    return out


# ---------- 读表：两种来源都整理成 {'period', 'rows': [(部门, 单位, 个人, 应缴)], 'total': (单位, 个人, 应缴)} ----------
def _legacy_rows(x, period):
    """旧式无表头小计单。只认三个已知部门且单位金额逐个等于上次的完整小计，不猜列序。"""
    if not period or len(x) != 5 or not any('所属期' in cell for cell in x[0]):
        return None
    records = []
    for row in x[1:]:
        names = [dept(s) for s in row if dept(s) in DEPT or dept(s) == '总计']
        values = sorted(n for s in row if (n := num(s)) is not None)
        if len(names) != 1 or len(values) != 3 or len(row) != 4:
            return None
        personal, unit, total = values
        records.append([names[0], unit, personal, total])
    if {r[0] for r in records} == {*DEPT, '总计'}:
        _, previous = _previous(period[:7])
        if all(round(previous.get(d, -1)*100) == round(u*100) for d, u, *_ in records if d in DEPT):
            return records
    if department_issues(records[:-1]):
        raise ValueError('，'.join(department_issues(records[:-1])) + '，请补齐表头')
    return None


def read_excel(path):
    x = pd.read_excel(path, header=None, keep_default_na=False, dtype=str).values.tolist()
    t = {'period': '', 'rows': [], 'total': (None, None, None)}
    for row in x[:10]:
        line = re.sub(r'\s+', '', ''.join(row))
        if '所属期' in line:
            t['period'] = line.split('所属期', 1)[1].lstrip('：:')
    cols = ['部门', '单位部分', '个人部分', '合计']
    aliases = dict(zip(COLS, cols[1:]), 应缴金额='合计')
    try:
        data = table_rows(x, cols, aliases=aliases)
    except ValueError:
        legacy = _legacy_rows(x, t['period'])
        if not legacy:
            raise
        print(f'!! {t["period"]} {os.path.basename(path)} 旧式社保小计没有表头，单位部分逐部门与上次一致，请复核原表并补齐表头')
        data = pd.DataFrame(legacy, columns=cols, index=range(2, 6))
    for n, r in data.iterrows():
        name = dept(r['部门'])
        if not name and not any(r[c] for c in cols[1:]):
            continue
        if not name:
            raise ValueError(f'第{n}行部门列为空')
        v = tuple(num(r[c]) for c in cols[1:])
        for c, value in zip(cols[1:], v):
            if value is None:
                raise ValueError(f'第{n}行 {name} {c}列金额读不出来')
        if '总计' in name or '合计' in name:
            t['total'] = v
        else:
            t['rows'].append((name, *v))
    return t


def read_image(path, rotate=None, max_side=1600):
    # 这个模型会先"思考"一千多字再输出表格（参数关不掉），上限给小了会被截断；给上限是防它停不下来
    d = ask_json(MODEL, PROMPT, prepare(path, max_side, rotate), num_predict=4000)
    tot = d.get('总计') or {}
    rows = [i for i in (d.get('明细') or []) if isinstance(i, dict)]
    # 模型有时把"总计"也放进明细，拿出来
    extra = [i for i in rows if '总计' in str(i.get('部门'))]
    if extra and num(tot.get(COLS[2])) is None:
        tot = extra[0]
    return {'period': str(d.get('费款所属期') or ''),
            'rows': [(dept(i.get('部门')), *(num(i.get(c)) for c in COLS)) for i in rows if i not in extra],
            'total': tuple(num(tot.get(c)) for c in COLS)}


def dept(s):
    return re.sub(r'\s|汇总|小计', '', str(s or ''))


# ---------- 核对 ----------
def department_issues(rows):
    names = Counter(r[0] for r in rows)
    duplicate = [d for d, n in names.items() if n > 1]
    new = [d or '（空白）' for d in names if d not in DEPT]
    out = []
    if duplicate:
        out.append(f'部门 {"、".join(duplicate)} 重复了，请对照原表核对部门名')
    if new:
        out.append(f'出现没见过的部门 {"、".join(new)}，要问会计记管理费用还是销售费用')
    return out


def check(t, month):
    """只看表本身对不对。返回问题列表。"""
    if not t['rows']:
        return ['没有读到各部门的数字']
    out = department_issues(t['rows'])
    lines = [(d, *v) for d, *v in t['rows']] + [('总计', *t['total'])]
    blank = [f'第{n}行 {d} {c}列' for n, (d, *v) in enumerate(lines, 1) for c, x in zip(COLS, v) if x is None]
    if blank:
        return out + [f'{"、".join(blank)} 这一行有数字没读到']
    for d, u, p, a in lines:
        if round(u * 100) + round(p * 100) != round(a * 100):
            out.append(f'{d}：单位 {u:,.2f} + 个人 {p:,.2f} ≠ 应缴 {a:,.2f}')
        if round(u * 100) < round(p * 100):   # 单位缴的比例一直比个人高；两列读反了加法查不出来
            out.append(f'{d}：单位 {u:,.2f} 比个人 {p:,.2f} 少，两列可能读反了')
    for k, name in enumerate(('单位部分', '个人部分', '应缴金额')):
        s = sum(round(r[k + 1] * 100) for r in t['rows'])
        if s != round(t['total'][k] * 100):
            out.append(f'{name}：各部门相加 {s/100:,.2f} ≠ 总计 {t["total"][k]:,.2f}')
    per = re.findall(r'(20\d\d)\D{1,2}(\d{1,2})', t['period'])
    if not per:
        out.append('没有读到所属期')
    elif {f'{y}-{int(m):02d}' for y, m in per} != {month}:
        out.append(f'表上写的所属期是 {t["period"]}，不是 {month}')
    return out


def _tax_kind(r):
    return tax_kind_with_basis(r.date, r.amount, str(getattr(r, 'purpose', '') or getattr(r, 'memo', '')), r.Index)[0]


def match_bank(total, pay):
    """当月哪几笔缴税加起来等于社保总计。已经认出是增值税、个税的不参与。返回 bid 列表。"""
    tax = pay[(pay['type'] == '实时缴税') & (pay['amount'] < 0)]
    kind = {r.Index: _tax_kind(r) for r in tax.itertuples()}
    for allow in (('social', 'injury'), ('social', 'injury', 'unknown')):
        c = [(i, round(-a * 100)) for i, a in zip(tax.index, tax['amount']) if kind[i] in allow]
        hit = subset_sum(c, round(total * 100))
        if hit:
            return hit
    return []


def check_bank(t, month):
    b = load_bank()
    b = b[b['date'].dt.strftime('%Y-%m') == month]
    if not match_bank(t['total'][2], b):
        tax = b[(b['type'] == '实时缴税') & (b['amount'] < 0)]
        paid = sum(round(-r.amount * 100) for r in tax.itertuples() if _tax_kind(r) in ('social', 'injury'))
        return [f'总计 {t["total"][2]:,.2f} 和银行扣的社保 {paid/100:,.2f} 对不上，差 {(round(t["total"][2]*100)-paid)/100:,.2f}']
    return []


def extra_payments(pay, hit):
    """汇总表已对上，另外的社保扣款只提醒，常规单扣的工伤保险除外。"""
    notes = []
    other = pay[(pay['type'] == '实时缴税') & (pay['amount'] < 0) & ~pay.index.isin(hit)]
    for r in other.itertuples():
        cents = round(-r.amount * 100)
        if 6500 <= cents <= 7000:
            continue
        kind = _tax_kind(r)
        text = str(getattr(r, 'purpose', '')) + str(getattr(r, 'memo', ''))
        if re.search('增值税|个人所得税|个税|企业所得税', text):
            continue
        if (kind in ('social', 'injury') or (kind == 'unknown' and r.date.day >= 18)
                or re.search('社保|社会保险|补缴', text) or (18 <= r.date.day < 20 and kind == 'vat' and re.search('缴税|扣税', text))):
            notes.append(f'{r.date.date()} {getattr(r, "cp_name", "")} 另外还扣了 {cents/100:.2f} 元，汇总表里没有，请核对是否补缴社保')
    return notes


def _previous(month):
    v = load_vouchers()
    v = v[(v['month'] < month) & v['summary'].str.strip().str.contains(r'^计提\d+月份社保-', na=False)]
    if not len(v):
        return '', {}
    v = v[v['month'] == v['month'].max()]
    return v['month'].iloc[0], dict(zip(v['summary'].str.split('-').str[-1].map(dept), v['dr']))


def check_last(t, month):
    """和最近一次凭证里各部门的数比。部门名对错行时加法也都对，只能靠这个发现。"""
    prev, last = _previous(month)
    if not last:
        return []
    names = {r[0] for r in t['rows']}
    out = []
    for label, diff in [('多了', names - last.keys()), ('少了', last.keys() - names)]:
        if diff:
            out.append(f'和上次（{prev}）社保凭证相比，{label}{"、".join(sorted(diff))}，请核对部门')
    now = {d: round(u * 100) for d, u, *_ in t['rows']}
    for a, b in [('示例乙仓', '示例丙部'), ('示例甲部', '示例丙部')]:
        if not all(d in now and last.get(d, 0) > 0 for d in (a, b)):
            continue
        x, y = round(last[a]*100), round(last[b]*100)
        before = abs(now[a]-x) + abs(now[b]-y)
        after = abs(now[a]-y) + abs(now[b]-x)
        # 两边都改善，总偏差至少减半，且改善超过两部门上期合计的 5%。
        if (abs(now[a]-y) < abs(now[a]-x) and abs(now[b]-x) < abs(now[b]-y)
                and 2*after <= before and (before-after)*20 > x+y):
            out.append(f'{a}和{b}可能认反了，请看原图（单位部分 {now[a]/100:,.2f}、{now[b]/100:,.2f} 元，'
                       f'{prev} 分别为 {x/100:,.2f}、{y/100:,.2f} 元）')
    for d, u, *_ in t['rows']:
        if last.get(d):
            previous = round(last[d] * 100)
            if not previous < 2 * round(u * 100) < 4 * previous:
                out.append(f'{d}：单位部分 {u:,.2f}，上次（{prev}）是 {last[d]:,.2f}，差太多，看看是不是对错行了')
    return out


def checked_rows(d, month):
    """手工表和以前认好的 CSV 也要核对部门，保留原文件供会计修改。"""
    if d is None or d.empty:
        return [], '还没识别，先跑 social.py'
    failed = d.loc[d['核对'] != '通过', '核对']
    if len(failed):
        return [], failed.iloc[0] or '社保表还没有核对'
    rows = []
    for n, r in d.iterrows():
        for c in SAVED[:4]:
            if c not in r or (num(r[c]) is None if c in SAVED[1:3] else not str(r[c]).strip()):
                return [], f'{month} 社保汇总_{month}.csv 第{n}行{c}列不完整，请看原表'
        rows.append((dept(r['部门']), num(r['单位部分']), num(r['个人部分'])))
    issues = department_issues(rows) or check_last({'rows': rows}, month)
    return ([], '；'.join(issues)) if issues else (rows, '')


def report_extra(month, total):
    b = load_bank()
    b = b[b['date'].dt.strftime('%Y-%m') == month]
    hit = match_bank(total, b)
    if hit:
        for note in extra_payments(b, hit):
            print('!! 社保', note)


# ---------- 找当月的表 ----------
def find_files(month):
    return month_files(month, '社保', ('.xlsx', '.xls')), month_files(month, '社保', ('.jpg', '.jpeg', '.png', '.bmp'))


def _received(files):
    """month_files 按文件名返回。先看批次登记顺序，同批或未登记才用文件时间。"""
    batches = {Path(common.RAW, d): i for i, d in enumerate(common.batch_table()['目录'])}
    order = {}
    for f in files:
        path = Path(f)
        batch = next((batches[p] for p in path.parents if p in batches), -1)
        try:
            order[f] = (batch, path.stat().st_mtime_ns)
        except OSError:
            order[f] = (batch, -1)  # 读表时点名报错
    return order


def _amounts(rows):
    return {d: (round(u*100), round(p*100)) for d, u, p, *_ in rows}


def _show_changes(month, before, old, after, new):
    changes = []
    for d in sorted(old.keys() | new.keys()):
        for i, col in enumerate(('单位部分', '个人部分')):
            a, b = old.get(d, (None, None))[i], new.get(d, (None, None))[i]
            if a != b:
                start = '无此部门' if a is None else f'{a/100:,.2f}'
                end = '无此部门' if b is None else f'{b/100:,.2f}'
                delta = f'（{(b-a)/100:+,.2f}）' if a is not None and b is not None else ''
                changes.append(f'{d}{col} {start} → {end} 元{delta}')
    if changes:
        print(f'!! {common.OWN_NAME} {month} 社保表 {before} 和 {after} 都通过核对，'
              f'{"，".join(changes)}。已用后收到的 {after}，请核对部门分摊')


def extract(month, vision=True):
    """返回 (表, 来源, 问题列表)。Excel 和图片都有时，用全部对得上的那一份。"""
    sheets, images = find_files(month)
    best = None
    valid, rejected = [], {}
    for f in sheets:
        try:
            t = read_excel(f)
        except Exception as exc:
            print(f'!! {month} {os.path.basename(f)} 社保表无法使用，请检查原件（{exc}）')
            continue
        issues = check(t, month) or check_bank(t, month) or check_last(t, month)
        if not issues:
            valid.append((t, f))
        else:
            rejected[f] = issues
            best = best or (t, os.path.basename(f), issues)
    for f in images if vision else []:
        try:
            with Image.open(f) as im:
                usual = 90 if im.height > im.width else 0
            ensure_ollama()
        except Exception as exc:
            print(f'!! {month} {os.path.basename(f)} 社保照片无法识别，请检查原图（{type(exc).__name__}）')
            continue
        # 先按平时的拍法转正；表内加总对不上就放大重认，再不行换个方向认
        failed, looked = None, False
        for rotate, side in [(usual, 1600), (usual, 1280), (usual, 2200)] + [(r, 1600) for r in (0, 90, 270, 180) if r != usual]:
            try:
                t = read_image(f, rotate, side)
                looked = True
            except Exception as exc:      # 模型服务偶尔报错，换个尺寸再来
                failed = exc
                continue
            issues, stop = check(t, month), False
            if not issues:
                issues = check_bank(t, month)
                stop = bool(issues)   # 数字认对了，只是和银行对不上，重认没用
                issues = issues or check_last(t, month)
                if not issues:
                    valid.append((t, f))
                    rejected.pop(f, None)  # 换个尺寸后通过，不再提醒前一次的错误
                    break
            if f not in rejected or stop or len(issues) < len(rejected[f]):
                rejected[f] = issues
            if best is None or stop or len(issues) < len(best[2]):
                best = (t, os.path.basename(f), issues)
            if stop:
                break
        if failed is not None and not looked:
            print(f'!! {month} {os.path.basename(f)} 社保照片读不出来，请检查原图（{type(failed).__name__}）')
    if valid:
        for p, issues in rejected.items():
            print(f'!! {month} 社保表 {os.path.basename(p)} 未采用，请核对原件（{"；".join(issues)}）')
        t, f = valid[0]
        # 只是换行序或重复交表时，沿用原来的来源和部门顺序。
        if any(_amounts(x['rows']) != _amounts(t['rows']) for x, _ in valid[1:]):
            order = _received([p for _, p in valid])
            t, f = max(valid, key=lambda pair: order[pair[1]])
            for other, p in valid:
                _show_changes(month, os.path.basename(p), _amounts(other['rows']), os.path.basename(f), _amounts(t['rows']))
        return t, os.path.basename(f), []
    return best or (None, '', ['没有找到当月的社保汇总表'])


def main():
    month, vision = sys.argv[1], '--no-vision' not in sys.argv
    path = os.path.join(PARSED, f'社保汇总_{month}.csv')
    cached = None
    if os.path.exists(path):
        try:
            old = csv_rows(path, SAVED, [MARK], allow_empty=True)
        except (OSError, ValueError) as exc:
            print(f'!! {month} 社保汇总表打不开，请检查 {path}（{exc}）')
            return
        manual = (old['来源'] == '手工').any()
        reuse = manual
        if not manual and not vision and len(old) and (old['核对'] == '通过').all():
            source = old['来源'].iloc[0]
            excel = source.lower().endswith(('.xlsx', '.xls'))
            mark = old[MARK].iloc[0] if MARK in old else ''
            sheets, images = find_files(month)
            order = _received(sheets + images)
            current = next((f for f in order if os.path.basename(f) == source), None)
            try:
                changed = not current or not mark or fingerprint(current) != mark
            except OSError:
                changed = True
            prior = order.get(current, (-1, -1))
            newer = any(order[f] > prior for f in sheets)
            reuse = not newer and not (excel and sheets and changed)
            if images:
                latest = max(images, key=order.get)
                if ((not excel and mark and (changed or order[latest] > prior))
                        or (excel and current and order[latest][0] > prior[0])):
                    print(f'!! {common.OWN_NAME} {month} 社保照片 {os.path.basename(latest)} 换过了，'
                          '这次加了 --no-vision 没有重新认，请去掉它再跑一次')
            if not reuse and (not excel or changed):
                rows, issue = checked_rows(old, month)
                if not issue:
                    cached = (source, rows, excel)
        if reuse:
            try:
                rows, issue = checked_rows(old, month)
            except KeyError:
                print(f'!! {month} 社保汇总表缺列，请检查 {path}')
                return
            if issue:
                print(f'!! {month} {os.path.basename(path)} 社保表要人看：{issue}')
                return
            print('用手工填的' if manual else '沿用已经认好的', path)
            report_extra(month, sum(round(x*100) + round(y*100) for _, x, y in rows) / 100)
            return
    t, src, issues = extract(month, vision)
    if cached:
        source, previous, excel = cached
        if not issues:
            _show_changes(month, source, _amounts(previous), src, _amounts(t['rows']))
        elif not excel:
            print(f'!! {month} 新社保表 {src} 没有通过核对，沿用 {source}，请核对（{"；".join(issues)}）')
            report_extra(month, sum(sum(v) for v in _amounts(previous).values()) / 100)
            return
    state = '通过' if not issues else '；'.join(issues)
    rows = [[d, u, p, src, state] for d, u, p, _ in (t['rows'] if t else [])] or [['', None, None, src, state]]
    kept = pd.DataFrame(rows, columns=SAVED)
    kept[MARK] = next((fingerprint(f) for f in sum(find_files(month), []) if os.path.basename(f) == src), '')
    kept.to_csv(path, index=False, encoding='utf-8-sig')
    if t and not issues:
        print(f'{src}：{len(rows)} 个部门，单位 {t["total"][0]:,.2f} + 个人 {t["total"][1]:,.2f} = {t["total"][2]:,.2f}，和银行扣款一致')
        report_extra(month, t['total'][2])
    elif not src and not extra_payments((b := load_bank())[b['date'].dt.strftime('%Y-%m') == month], []):
        print(f'{month} 没有社保汇总表，银行也没有社保扣款')   # 都没有就不用提醒
    else:
        print(f'!! {month} 社保表要人看：{src or "（无）"}  {state}')


if __name__ == '__main__':
    main()
