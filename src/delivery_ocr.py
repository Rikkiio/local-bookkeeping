"""用本地视觉模型识别供应商的送货单 / 销售合同 / 出库单（扫描 PDF 里的图片）。

自检：每行 数量×单价 = 金额；各行金额加总 = 合计；有大写的再核对大写。
再拿合计去中行流水里找付给这家供应商的款（金额相同或几张单凑起来）。

用法:
  python src/delivery_ocr.py 2026-12       认这个月收到的送货单，结果记进 data/parsed/货单.csv
  python src/delivery_ocr.py <PDF...>      认指定的几个
"""
import base64, hashlib, io, json, os, re, sys, time, urllib.request
from pathlib import Path
import numpy as np
import pandas as pd
from PIL import Image
from pypdf import PdfReader
import common
from common import ROOT, PARSED, month_files, norm_name
from vision_ocr import open_local, MODEL, OLLAMA, chinese_amount, ensure_ollama, num, csv_rows

TABLE, COLS = os.path.join(PARSED, '货单.csv'), ['文件', '页', '类型', '供应商', '日期', '合计', '自检']
MARK = '原件指纹'

PROMPT = """这是一张中文的供应商单据（送货单、销售合同或出库单）的扫描图。请把内容按下面的 JSON 格式原样抄出来，只输出 JSON：
{"单据类型": "", "供应商": "", "客户": "", "日期": "YYYY-MM-DD", "单号": "",
 "明细": [{"名称": "", "规格": "", "单位": "", "数量": 0, "单价": 0.00, "金额": 0.00}],
 "合计大写": "", "合计": 0.00}
要求：供应商是开单的公司（表头大字或印章上的公司名），客户是收货单位；明细按表格从上到下逐行列出，空行不要；
金额是数字，不要¥和逗号；没有金额列的单据（如出库单）金额填 0；看不清的字段填空字符串。"""


def page_images(path, min_bytes=50_000, unreadable=None):
    """保留旧参数名，门槛改为像素总数。高度压缩的整页也要读。"""
    def failed(page, why):
        if unreadable is None:
            print(f'!! {os.path.basename(path)} 第{page}页 {why}')
        else:
            unreadable.append((page, why))

    try:
        for page, p in enumerate(PdfReader(path).pages, 1):
            try:
                largest, pixels = None, 0
                for im in p.images:
                    try:
                        with Image.open(io.BytesIO(im.data)) as image:
                            size = image.width * image.height
                    except OSError:
                        # 个别 PDF 的内嵌编码无法预读尺寸，保留原数据交识别步骤报出具体页。
                        if largest is None:
                            largest = im.data
                        continue
                    if size >= min_bytes and size > pixels:
                        largest, pixels = im.data, size
            except Exception as exc:
                failed(page, f'图片读不出来，请看原件（{type(exc).__name__}）')
                continue
            if largest is not None:
                yield page, largest
            elif unreadable is not None:
                failed(page, '没有可识别的整页图片，请核对原页')
    except Exception as exc:
        print(f'!! {os.path.basename(path)} 送货单打不开，请看原件（{type(exc).__name__}）')


def pdf_images(path, min_bytes=50_000):
    """扫描 PDF 每页里最大的那张图（小的是水印/页眉）。"""
    return [data for _, data in page_images(path, min_bytes)]


def _split_at(im):
    """横版扫描常常是左右两张单（左边合同、右边出库单）。返回分界线的位置，只有一张单返回 None。
    分界线不一定在正中：例如两联的分界可能偏右，按正中切会切掉左边那张的金额列。"""
    if im.width <= im.height * 1.2:
        return None
    thumb = im.convert('L')
    thumb.thumbnail((900, 900))
    ink = np.asarray(thumb) < 160
    h, w = ink.shape
    if min(h, w) < 30 or not all(part.mean() > .005 for part in (ink[:, :w*2//5], ink[:, w*3//5:])):
        return None
    # 横贯整张单的表格线会穿过中间，不能把两列之间的空隙当作中缝。
    blank = ink.sum(axis=0) <= h * .002
    edges = np.diff(np.r_[0, blank, 0])
    def head(part):
        rows = np.flatnonzero(part.mean(axis=1) > .01)
        return rows[0] if len(rows) else h
    gaps = []
    for a, b in zip(np.flatnonzero(edges == 1), np.flatnonzero(edges == -1)):
        # 偏离正中的，要两边的抬头差不多高才算两张单。单独一张没画线的单，抬头只在一边。
        if b-a >= .025*w and (.42*w <= (a+b)/2 <= .58*w
                              or .3*w <= (a+b)/2 <= .7*w and abs(head(ink[:, :a]) - head(ink[:, b:])) <= .06*h):
            gaps.append((b-a, (a+b)/2))
    if gaps:
        return round(max(gaps)[1] * im.width / w)
    top = ink[:h//4]
    headings = ((top[:, w//8:w*3//8].mean(axis=1) > .08)
                & (top[:, w*5//8:w*7//8].mean(axis=1) > .08)
                & ~top[:, w*2//5:w*3//5].any(axis=1))
    if headings.sum() >= max(3, .012*h) and top[:, w*2//5:w*3//5].mean() < .005:
        # 印章或污点压着分界线，没有全空的一列：切在两个抬头之间最空的地方，一样空就靠中间。
        n = max(3, round(.025*w))
        load = np.convolve(ink.sum(axis=0), np.ones(n), 'valid')
        spots = range(round(.3*w), round(.7*w) - n)
        return round((min(spots, key=lambda x: (load[x], abs(x + n/2 - w/2))) + n/2) * im.width / w)
    return None


def encode(data, max_side=1800, whole=False):
    im = Image.open(io.BytesIO(data)).convert('RGB')
    split = None if whole else _split_at(im)
    if split:
        im = im.crop((0, 0, split, im.height))
    im.thumbnail((max_side, max_side))
    buf = io.BytesIO()
    im.save(buf, 'JPEG', quality=90)
    return base64.b64encode(buf.getvalue()).decode()


def ask(model, data, max_side=1800, whole=False):
    body = json.dumps({'model': model, 'prompt': PROMPT, 'images': [encode(data, max_side, whole)], 'format': 'json',
                       'stream': False, 'options': {'temperature': 0, 'num_ctx': 12288, 'num_predict': 3000}}).encode()
    req = urllib.request.Request(OLLAMA + '/api/generate', data=body, headers={'Content-Type': 'application/json'})
    t = time.time()
    with open_local(req, timeout=1200) as r:
        resp = json.loads(r.read())
    try:
        d = json.loads(resp['response'])
    except json.JSONDecodeError:
        d = {'_raw': resp['response']}
    d['_秒'] = round(time.time() - t, 1)
    d['明细'] = [i for i in (d.get('明细') or []) if (i.get('名称') or '').strip() or num(i.get('金额')) or (num(i.get('数量')) and num(i.get('单价')))]
    return d


def check(d):
    issues = []
    items = d.get('明细') or []
    priced = [i for i in items if num(i.get('金额'))]
    for j, i in enumerate(items, 1):
        q, p, a = num(i.get('数量')), num(i.get('单价')), num(i.get('金额'))
        if a and (not q or not p):
            cols = '、'.join(k for k, x in [('数量', q), ('单价', p)] if not x)
            issues.append(f'第{j}行 {i.get("名称", "")} {cols}列没有读出来，这一行没法核对乘法，请看原单')
        elif q and p and not a:
            issues.append(f'第{j}行 {i.get("名称", "")} 数量 {q:g}，单价 {p:.2f}，金额没有读出来，请看原单')
        elif q and p and abs(round(q * p * 100) - round(a * 100)) > 1:
            issues.append(f'第{j}行 {i.get("名称")}{i.get("规格", "")} 数量{q}×单价{p}≠金额{a}')
    total = num(d.get('合计'))
    s = sum(round(num(i.get('金额')) * 100) for i in priced)
    if priced and (total is None or s != round(total * 100)):
        issues.append(f'明细加总 {s/100} ≠ 合计 {total}')
    if d.get('合计大写'):
        big = chinese_amount(re.sub(r'[^零壹贰叁肆伍陆柒捌玖拾佰仟万亿元圆角分整正]', '', d['合计大写']))
        if big is None or (total is not None and round(big * 100) != round(total * 100)):
            issues.append(f'大写 {d["合计大写"]}={big} ≠ 合计 {total}')
    if not priced and not ('出库单' in str(d.get('单据类型')) and items and not total
                           and all(num(i.get('数量')) and not num(i.get('单价')) for i in items)):
        issues.append('没有金额，请核对原单')
    return issues


def _recognize(model, data):
    try:
        with Image.open(io.BytesIO(data)) as im:
            split = _split_at(im)
    except OSError:
        split = None
    best = None
    whole = False
    for size in (1800, 1400, 2600):
        try:
            d = ask(model, data, max_side=size, whole=True) if whole else ask(model, data, max_side=size)
            for c in ('供应商', '日期', '单据类型', '合计大写'):
                d[c] = str(d.get(c) or '').strip()
            d['明细'] = d.get('明细') or []
            issues = check(d)
            priced = any(num(i.get('金额')) for i in d['明细'])
            rank = (priced, bool(num(d.get('合计'))), not issues, bool(d['明细']), -len(issues))
            if best is None or rank > best[0]:
                best = rank, d, issues
            if split and not whole and not (priced and num(d.get('合计'))):
                whole = True
                continue
            if not issues or (not priced and d['明细'] and not num(d.get('合计'))):
                break
        except Exception as exc:
            if not best and not whole and split:
                whole = True
                continue
            if not best:
                return {'明细': []}, [f'识别失败，请看原单（{type(exc).__name__}）']
            break
    return best[1], best[2]


def bank_match(supplier, total, used, date=None, number=''):
    """中行流水里付给这家供应商、金额等于合计的款。"""
    from common import load_bank
    b = load_bank()
    key = norm_name(supplier)[:4]
    c = b[(b['amount'] < 0) & b['cp_name'].map(lambda x: key in norm_name(x)) & ((b['amount'] * 100).round() == -round(total * 100))
          & ~b.index.isin(used)]
    if len(c):
        when = pd.to_datetime(date, errors='coerce')
        def rank(r):
            text = str(getattr(r, 'purpose', '')) + str(getattr(r, 'memo', ''))
            lag = abs((r.date - when).days) if pd.notna(when) else 0
            return (norm_name(r.cp_name) == norm_name(supplier), bool(number and str(number) in text), -lag)
        ranks = {r.Index: rank(r) for r in c.itertuples()}
        best = max(ranks.values())
        tied = [i for i in ranks if ranks[i] == best]
        used.add(tied[0])
        r = c.loc[tied[0]]
        why = '，同额付款请看一眼，另有' + '、'.join(f'流水{i} {c.at[i,"cp_name"]}' for i in tied[1:]) if len(tied) > 1 else ''
        return f'{r["date"].date()} 付 {r["cp_name"]} {-r["amount"]:,.2f}' + why
    return '中行里没有同额付款'


def _fingerprint(path):
    # 和整理记录中每页的 slip_key 用同一种指纹。
    try:
        with open(path, 'rb') as f:
            return hashlib.file_digest(f, 'md5').hexdigest()
    except OSError as exc:
        print(f'!! 送货单 {path} 无法读取原件指纹，请检查文件（{exc}）')
        return ''


def slip_source(row, month):
    """返回货单的原件绝对路径。找不到或旧记录分不清时返回空串，不能拿同名新件代替。"""
    if hasattr(row, '_asdict'):
        row = row._asdict()
    name = str(row['文件']).strip()
    mark = row.get(MARK, '')
    mark = '' if pd.isna(mark) else str(mark).strip().lower()
    day = str(row.get('日期', '')).strip()
    batches = {Path(common.RAW, folder): m for folder, m in common.batch_table()[['目录', '月份']].values}
    files = []
    for folder, _, names in os.walk(common.RAW):
        for f in names:
            if f == name or (mark and f.lower().endswith('.pdf')):
                p = Path(folder, f)
                received = next((batches[d] for d in p.parents if d in batches), '')
                files.append((p, received))
    # 改名重发的副本也可以用。先看本月同名和本月货单，最后才查其他 PDF。
    def priority(pair):
        p, received = pair
        return (p.name != name and not re.search('货单|送货', str(p)), received != month, p.name != name)

    files.sort(key=priority)
    if mark:
        for p, _ in files:
            if _fingerprint(p) == mark:
                return str(p.absolute())
    elif files:
        # 老表只有文件名。同名不同内容时，单据日期能唯一指向一批才补指纹。
        if len(files) > 1:
            date = re.match(r'(20\d\d)[年./-](\d{1,2})', day)
            if date:
                period = f'{date[1]}-{int(date[2]):02d}'
                files = [pair for pair in files if pair[1] == period] or files
        if len(files) == 1 or len({_fingerprint(p) for p, _ in files}) == 1:
            return str(files[0][0].absolute())
    reason = '有多份同名原件' if files and not mark else '找不到对应原件'
    print(f'!! {row.get("供应商", "")} {day or month} {row.get("合计", "")} 元 {name} 第{row.get("页", "")}页'
          f' {reason}，请核对货单.csv 和原件')
    return ''


def main():
    """参数是月份：认这个月收到的、还没认过的送货单；参数是 PDF：认这几个。"""
    month = sys.argv[1] if re.fullmatch(r'20\d\d-\d\d', sys.argv[1]) else ''
    try:
        old = csv_rows(TABLE, COLS, [MARK], allow_empty=True) if os.path.exists(TABLE) else pd.DataFrame(columns=COLS)
        old = old.reindex(columns=COLS + [MARK], fill_value='')
        for n, value in old['页'].items():
            page = num(value)
            if page is None or not page.is_integer() or page < 1:
                raise ValueError(f'第{n}行 页列不是有效页码')
            old.at[n, '页'] = int(page)
    except (OSError, ValueError) as exc:
        print(f'!! {month} 货单.csv 无法使用，请核对原表（{exc}）')
        return
    pdfs = month_files(month, '货单|送货', ('.pdf',), folder=True) if month else sys.argv[1:]
    migrated = False
    for n, row in old[old[MARK] == ''].iterrows():
        source = slip_source(row, month)
        if source and (mark := _fingerprint(source)):
            old.at[n, MARK] = mark
            migrated = True
    if migrated:
        old.to_csv(TABLE, index=False, encoding='utf-8-sig')
    done = set(zip(old[MARK], old['页'])) if month else set()
    model, started = MODEL, False
    results, lines, used = [], [], set()
    for f in pdfs:
        mark = _fingerprint(f)
        if not mark:
            continue
        unreadable = []
        def pages():
            nonlocal started
            for k, data in page_images(f, unreadable=unreadable):
                if (mark, k) in done:
                    continue
                if not started:
                    ensure_ollama()
                    started = True
                yield k, *_recognize(model, data)
            for k, why in unreadable:
                if (mark, k) not in done:
                    yield k, {'明细': []}, [why]

        for k, d, issues in pages():
            total = num(d.get('合计'))
            if total and not d.get('供应商'):
                issues.append('供应商列没有读出来，请核对原单')
            pay = bank_match(d['供应商'], total, used, d.get('日期'), d.get('单号')) if total and d.get('供应商') else ''
            if '看一眼' in pay:
                issues.append(pay)
            name = f'{os.path.basename(f)} 第{k}页'
            results.append({'单据': name, '自检': issues or '通过', '对银行': pay, '识别': d, '供应商': d.get('供应商', ''), '合计': total})
            page = [os.path.basename(f), k, d.get('单据类型', ''), d.get('供应商', ''), d.get('日期', ''), total or 0, '通过' if not issues else '；'.join(issues)]
            done.add((mark, k))
            old = old[~((old[MARK] == mark) & (old['页'] == k))]
            row = pd.DataFrame([page + [mark]], columns=COLS + [MARK])
            old = pd.concat([old, row], ignore_index=True) if len(old) else row
            old.to_csv(TABLE, index=False, encoding='utf-8-sig')   # 整理凭证资料时用
            lines.append(f'{name}  {d.get("_秒")}s  {d.get("单据类型")}  {d.get("供应商")}  {d.get("日期")}  '
                         f'{len(d["明细"])} 行  合计 {total}  自检: {"通过" if not issues else "；".join(issues)}  {pay}')
            print(('!! ' if issues else '') + lines[-1], flush=True)
    if not results:
        print('没有新的送货单')
        return
    # 同一家的几张单常常一起付：没对上的，按供应商凑金额找中行付款
    from common import load_bank
    from link import subset_sum
    b = load_bank()
    for sup in {r['供应商'] for r in results if '没有同额' in r['对银行']}:
        todo = [(i, round(r['合计'] * 100)) for i, r in enumerate(results) if r['供应商'] == sup and '没有同额' in r['对银行']]
        key = norm_name(sup)[:4]
        for _, p in b[(b['amount'] < 0) & b['cp_name'].map(lambda x: key in norm_name(x)) & ~b.index.isin(used)].iterrows():
            hit = subset_sum([t for t in todo if '没有同额' in results[t[0]]['对银行']], round(-p['amount'] * 100), max_n=10)
            if hit and len(hit) > 1:
                used.add(p.name)
                for i in hit:
                    results[i]['对银行'] = f'{p["date"].date()} 付 {p["cp_name"]} {-p["amount"]:,.2f}（{len(hit)} 张单合付）'
    lines = [f'{r["单据"]}  {r["识别"].get("_秒")}s  {r["识别"].get("单据类型")}  {r["供应商"]}  {r["识别"].get("日期")}  '
             f'{len(r["识别"]["明细"])} 行  合计 {r["合计"]}  自检: {"通过" if r["自检"] == "通过" else "；".join(r["自检"])}  {r["对银行"]}'
             for r in results]
    out = os.path.join(ROOT, 'out', '货单识别_本地模型')
    json.dump(results, open(out + '.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    open(out + '.txt', 'w', encoding='utf-8').write(chr(10).join(lines))


if __name__ == '__main__':
    main()
