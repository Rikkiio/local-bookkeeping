"""用本地视觉模型（Ollama + Qwen-VL）识别报销单（支付证明单）照片。

流程：照片转正、缩小 → 发给本地模型，要求按固定 JSON 格式输出 → 自动核对：
  明细加总 = 合计小写 = 合计大写（中文大写金额换算） → 不一致就标"需人工"。

用法:
  python src/vision_ocr.py <模型名> <照片...>          识别并打印
  python src/vision_ocr.py test <模型名>               用本地照片识别，和会计给的 Excel 逐项比对
"""
import atexit, base64, csv, glob, io, json, math, os, re, shutil, subprocess, sys, time, unicodedata, urllib.request
from PIL import Image
from common import ROOT

OLLAMA = 'http://127.0.0.1:11434'
MODEL = 'qwen3-vl:4b'
FORM_COLS = '照片 付款对象 单据日期 部门 费用类别 用途说明 金额 自检 附件张数'.split()
PROMPT = """这是一张中文"支付证明单"（报销单）的照片。请把表格内容按下面的 JSON 格式原样抄出来，只输出 JSON：
{"日期": "YYYY-MM-DD", "经办人": "", "所属部门": "", "报销附件张数": 0, "收款单位名称": "",
 "明细": [{"费用类别": "", "用途说明": "", "报销金额": 0.00}],
 "合计大写": "", "合计小写": 0.00}
要求：明细按表格从上到下逐行列出，空行不要；金额是数字，不要¥和逗号；看不清的字段填空字符串。"""

DIGIT = {'零': 0, '壹': 1, '贰': 2, '叁': 3, '肆': 4, '伍': 5, '陆': 6, '柒': 7, '捌': 8, '玖': 9}
UNIT = {'拾': 10, '佰': 100, '仟': 1000}


def chinese_amount(s):
    """'壹佰贰拾叁元肆角伍分' -> 123.45；认不出返回 None。"""
    if not s:
        return None
    s = s.replace('圆', '元').replace('整', '').replace('正', '')
    total, section, num = 0, 0, 0
    yuan, jiao, fen = s, '', ''
    if '元' in s:
        yuan, rest = s.split('元', 1)
        m = re.search(r'([零壹贰叁肆伍陆柒捌玖])角', rest)
        jiao = m.group(1) if m else ''
        m = re.search(r'([零壹贰叁肆伍陆柒捌玖])分', rest)
        fen = m.group(1) if m else ''
    for ch in yuan:
        if ch in DIGIT:
            num = DIGIT[ch]
        elif ch in UNIT:
            section += (num or 1) * UNIT[ch]
            num = 0
        elif ch == '万':
            total += (section + num) * 10000
            section, num = 0, 0
        elif ch == '亿':
            total += (section + num) * 100000000
            section, num = 0, 0
        else:
            return None
    total += section + num
    return round(total + DIGIT.get(jiao, 0) / 10 + DIGIT.get(fen, 0) / 100, 2)


# 视觉请求固定发往本机，禁用环境代理与 HTTP 跳转。
class _NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


def open_local(request, timeout):
    url = request if isinstance(request, str) else request.full_url
    if not url.startswith(OLLAMA + '/api/'):
        raise ValueError('仅支持本地模型接口')
    return urllib.request.build_opener(urllib.request.ProxyHandler({}), _NoRedirect()).open(request, timeout=timeout)


def ensure_ollama(wait=60):
    """本地模型服务没开就自己开，程序结束时关掉；本来就开着的不动它。"""
    def up():
        try:
            with open_local(OLLAMA + '/api/version', timeout=2) as response:
                response.read()
            return True
        except OSError:
            return False
    if up():
        return
    exe = shutil.which('ollama')
    if not exe:
        raise RuntimeError('未找到 Ollama，请先在本机启动本地服务，或选择 --no-vision。')
    import tempfile
    env = {**os.environ, 'OLLAMA_HOST': '127.0.0.1:11434',
           'TMP': tempfile.gettempdir(), 'TEMP': tempfile.gettempdir()}
    with open(os.path.join(ROOT, 'scratch', 'ollama.log'), 'a') as log:
        p = subprocess.Popen([exe, 'serve'], env=env, stdout=log, stderr=subprocess.STDOUT,
                             creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))

    def stop_owned_server():
        if p.poll() is None:
            p.terminate()
            try:
                p.wait(timeout=5)
            except subprocess.TimeoutExpired:
                p.kill()
                p.wait()

    atexit.register(stop_owned_server)
    for _ in range(wait):
        if up():
            return
        time.sleep(1)
    raise RuntimeError('本地模型服务没启动起来，看 scratch/ollama.log')


def prepare(path, max_side=1600, rotate=None):
    """按示例单据方向旋转后缩小，减轻显存压力。rotate 可以指定逆时针转几度。"""
    im = Image.open(path).convert('RGB')
    if rotate is None:
        rotate = 90 if im.height > im.width else 0
    if rotate:
        im = im.rotate(rotate, expand=True)
    im.thumbnail((max_side, max_side))
    buf = io.BytesIO()
    im.save(buf, 'JPEG', quality=90)
    return base64.b64encode(buf.getvalue()).decode()


def ask_json(model, prompt, image, **options):
    """发一张图和一段要求给本地模型，返回它输出的 JSON。"""
    body = json.dumps({'model': model, 'prompt': prompt, 'images': [image], 'format': 'json',
                       'stream': False, 'options': {'temperature': 0, 'num_ctx': 8192, **options}}).encode()
    req = urllib.request.Request(OLLAMA + '/api/generate', data=body, headers={'Content-Type': 'application/json'})
    t = time.time()
    with open_local(req, timeout=900) as r:
        resp = json.loads(r.read())
    try:
        data = json.loads(resp['response'])
    except json.JSONDecodeError:
        data = {'_raw': resp['response']}
    if not isinstance(data, dict):
        data = {'_raw': data}
    data['_秒'] = round(time.time() - t, 1)
    return data


def ask(model, path, max_side=1600):
    # 给输出设上限：模型偶尔停不下来，会空写五分钟，最后什么都没有
    return clean(ask_json(model, PROMPT, prepare(path, max_side), num_predict=4000))


def read_twice(model, path):
    """先按平时的尺寸认；没读出来、或自检没过，就换小一点的尺寸再认一次，哪次过了自检用哪次。
    更换尺寸重试。两次均未通过则交给人工复核。返回 (结果, 问题列表)。"""
    first = None
    for side in (1600, 1280):
        try:
            d = ask(model, path, side)
            issues = check(d)
        except Exception as exc:
            d, issues = {}, [f'照片没读出来（{type(exc).__name__}）']
        if not issues:
            return d, []
        if first is None or (not first[0].get('明细') and d.get('明细')):
            first = (d, issues)
    return first


def num(x):
    try:
        v = float(unicodedata.normalize('NFKC', str(x)).replace(',', '').replace('¥', '').strip())
        return round(v, 2) if math.isfinite(v) else None
    except ValueError:
        return None


def table_rows(rows, required, optional=(), aliases=None):
    """Excel 和 CSV 共用。保留原行号，重名在 pandas 自动改名之前检查。"""
    import pandas as pd
    names = set(required) | set(optional)
    headers = [[(aliases or {}).get(s, s) for s in (re.sub(r'\s+', '', str(v)) for v in r)]
               for r in rows[:10]]
    if not headers:
        raise ValueError('空表，缺少' + '、'.join(required) + '列')
    k = max(range(len(headers)), key=lambda i: len(set(required).intersection(headers[i])))
    h = headers[k]
    issues = [f'缺少{c}列' for c in required if c not in h]
    issues += [f'{c}列重名' for c in sorted(names) if h.count(c) > 1]
    if issues:
        raise ValueError(f'前10行中第{k+1}行表头' + '、'.join(issues))
    cols = {s: j for j, s in enumerate(h) if s in names}
    data = {n: [str(r[j]).strip() if j < len(r) and r[j] is not None else '' for j in cols.values()]
            for n, r in enumerate(rows[k+1:], k+2) if any(str(v).strip() for v in r)}
    return pd.DataFrame(list(data.values()), index=list(data), columns=list(cols))


def csv_rows(path, required, optional=(), allow_empty=False):
    with open(path, encoding='utf-8-sig', newline='') as fh:
        reader = csv.reader(fh, strict=True)
        try:
            rows = list(reader)
        except csv.Error as exc:
            raise ValueError(f'第{reader.line_num}行列格式错误（{exc}）') from exc
    if allow_empty and not any(rows):
        rows = [required]
    return table_rows(rows, required, optional)


def photo_table(path):
    import pandas as pd
    try:
        # 最早几个月认的表没有"附件张数"这一列
        f = csv_rows(path, [c for c in FORM_COLS if c != '附件张数'], ['附件张数', '按经办人'], allow_empty=True)
        if '附件张数' not in f:
            f['附件张数'] = ''
        f = f[FORM_COLS + [c for c in f if c not in FORM_COLS]]
    except (OSError, csv.Error, ValueError) as exc:
        print(f'!! {os.path.basename(path)} 报销单识别表无法使用，请核对（{exc}）')
        return pd.DataFrame(columns=FORM_COLS)
    for n, r in f.iterrows():
        if not r['照片'] or num(r['金额']) is None and r['自检'] == '通过':
            col = '照片' if not r['照片'] else '金额'
            f.at[n, '自检'] = f'{os.path.basename(path)} 第{n}行{col}列没有读出来'
    f['金额'] = f['金额'].map(num)
    f['附件张数'] = f['附件张数'].map(pages)
    return f.reset_index(drop=True)


def form_files(month):
    from common import batch_dirs, month_files
    pattern, exts = '报销|支付证明', ('.jpg', '.jpeg', '.png', '.bmp')
    paths = month_files(month, pattern, exts, folder=True)
    # month_files 的目录匹配从批次目录下面开始。整批就叫“支付证明”时也要找里面的照片。
    tops = [d + os.sep for d in batch_dirs(month) if re.search(pattern, os.path.basename(d))]
    if tops:
        paths = sorted(set(paths) | {p for p in month_files(month, '.', exts) if p.startswith(tuple(tops))})
    return paths


def pages(x):
    """'14（张）' → 14；没写或认不出 → 空。"""
    m = re.search(r'\d+', str(x if x is not None else ''))
    return int(m.group()) if m else ''


def clean(d):
    """去掉只有费用类别、没有金额的空行（表格里预印了类别的空白行）。"""
    d['明细'] = [i for i in (d.get('明细') or []) if num(i.get('报销金额')) or str(i.get('用途说明') or '').strip()
               or str(i.get('报销金额') or '').strip() not in ('', '-', '0', '0.00')]
    return d


def check(d):
    """返回问题列表；空列表 = 三个数对得上，可以放行。"""
    items = d.get('明细') or []
    s = sum(round((num(i.get('报销金额')) or 0) * 100) for i in items)
    small = num(d.get('合计小写'))
    big = chinese_amount(d.get('合计大写', ''))
    issues = []
    if not items:
        issues.append('没有读到报销明细')
    for j, i in enumerate(items, 1):
        if num(i.get('报销金额')) is None:
            issues.append(f'第{j}行报销金额列没有读出来')
    if small is None:
        issues.append(f'明细加总 {s/100:.2f}，没有读到合计')
    elif s != round(small * 100):
        issues.append(f'明细加总 {s/100:.2f}，合计 {small:.2f}')
    if big is None:
        issues.append(f'大写金额认不出：{d.get("合计大写")}')
    elif small is not None and round(big * 100) != round(small * 100):
        issues.append(f'大写 {big} ≠ 小写 {small}')
    return issues


def ground_truth():
    """作为比对基准的 Excel 版报销单：{月份: [(用途, 金额)]}"""
    from expense import read_form
    out = {}
    for f in glob.glob(os.path.join(ROOT, 'data', 'raw', 'batch2', '报销单', '*.xls')):
        m = re.search(r'(\d+)月', os.path.basename(f)).group(1)
        out[m] = read_form(f)
    return out


def test(model):
    gt = ground_truth()
    photos = sorted(glob.glob(os.path.join(ROOT, 'data', 'raw', 'batch2', '报销单', '*.jpg')))
    lines, results = [], []
    for p in photos:
        d = ask(model, p)
        issues = check(d)
        m = re.search(r'(\d+)月', os.path.basename(p)).group(1)
        items = [(i.get('用途说明', ''), num(i.get('报销金额'))) for i in d.get('明细') or []]
        res = {'照片': os.path.basename(p), '秒': d.get('_秒'), '自检': '通过' if not issues else '；'.join(issues),
               '识别': d}
        # 和 Excel 比：同一张单子（合计相同）才比
        truth = gt.get(m)
        if truth and sum(round(a * 100) for *_, a in truth) == round((num(d.get('合计小写')) or -1) * 100):
            amt_ok = sorted(round(a * 100) for *_, a in truth) == sorted(round(a * 100) for _, a in items)
            txt_ok = sum(1 for (_, desc, a) in truth for (dd, aa) in items if round(aa * 100) == round(a * 100) and desc[-4:] in (dd or ''))
            res['对Excel'] = f'金额全对={amt_ok}，用途对上 {txt_ok}/{len(truth)}'
        else:
            res['对Excel'] = '（这张没有对应的 Excel）'
        results.append(res)
        lines.append(f"{res['照片']}  {res['秒']}s  自检:{res['自检']}  {res['对Excel']}")
        print(lines[-1], flush=True)
    out = os.path.join(ROOT, 'out', f'vision_test_{model.replace(":", "_").replace("/", "_")}.json')
    json.dump(results, open(out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    open(out.replace('.json', '.txt'), 'w', encoding='utf-8').write('\n'.join(lines))


def extract(model, month, start_model=False):
    """把某月的报销单照片识别成明细表，给 expense.py 用；并和中行流水核对每个收款人的付款金额。"""
    import pandas as pd
    rows, forms = [], []
    photos = form_files(month)
    if photos and start_model:
        ensure_ollama()
    for p in photos:
        d, issues = read_twice(model, p)
        forms.append((os.path.basename(p), d.get('合计小写'), '通过' if not issues else '；'.join(issues)))
        for i in d.get('明细') or [{}]:  # 整张读不出来也保留文件名，交给会计核对
            payee = str(d.get('收款单位名称') or '').strip()
            fallback = payee in ('', '-', '无', '未知', '未识别', '看不清') or '银行' in payee
            who = d.get('经办人', '') if fallback else payee
            rows.append({'照片': os.path.basename(p), '付款对象': who, '单据日期': d.get('日期', ''),
                         '部门': d.get('所属部门', ''), '费用类别': i.get('费用类别', ''), '用途说明': i.get('用途说明', ''),
                         '金额': num(i.get('报销金额')), '自检': forms[-1][2], '附件张数': pages(d.get('报销附件张数'))})
            if fallback and who:
                rows[-1]['按经办人'] = '是'
    df = pd.DataFrame(rows or [], columns=FORM_COLS + (['按经办人'] if any('按经办人' in r for r in rows) else []))
    for col in df.columns.difference(['金额', '附件张数']):
        df[col] = df[col].fillna('').astype(str).str.strip()
    out = os.path.join(ROOT, 'data', 'parsed', f'报销单_{month}_本地模型识别.csv')
    df.to_csv(out, index=False, encoding='utf-8-sig')
    # 照片核对清单也按出凭证的规则找付款，避免单凭金额把别人付的款写在这里。
    matched = {}
    if forms:
        from expense_vouchers import match_payments, net_payments
        mon = net_payments(month)
        for g in match_payments(df, mon):
            if g['bids']:
                desc = '、'.join(f'{r.date.date()} 付 {r.cp_name} {-r.amount:,.2f}' for r in mon.loc[g['bids']].itertuples())
                matched.update(dict.fromkeys(g['photos'], desc))
    lines = [f'{f}  合计 {t}  自检 {c}  对上银行: {matched.get(f, "没找到")}' for f, t, c in forms]
    open(out.replace('.csv', '.txt'), 'w', encoding='utf-8').write(chr(10).join(lines))
    print(chr(10).join(lines))


if __name__ == '__main__':
    if sys.argv[1] != 'extract':
        ensure_ollama()
    if sys.argv[1] == 'test':
        test(sys.argv[2])
    elif sys.argv[1] == 'extract':
        extract(sys.argv[2], sys.argv[3], start_model=True)
    else:
        for p in sys.argv[2:]:
            d = ask(sys.argv[1], p)
            print(json.dumps(d, ensure_ascii=False, indent=1), check(d))
