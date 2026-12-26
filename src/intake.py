"""收资料：会计发来的 zip 或文件夹 → 认出每个文件是什么、放到程序要的位置，并列出这个月还缺哪几样。

主要看文件内容，不靠文件名（她每次起的名字不一样）。原来那份会完整留在 data/raw/收到的/ 里。

用法: python src/intake.py 2026-12 <zip 或文件夹> [更多 zip...]
      python src/intake.py 2026-12            只看这个月资料齐不齐
"""
import csv, hashlib, json, os, re, shutil, sys, tempfile, unicodedata, zipfile
from collections import Counter
from contextlib import redirect_stdout
from datetime import datetime
from io import StringIO
from pathlib import Path
import pandas as pd
from pypdf import PdfReader
from common import RAW, batch_dirs, batch_table, month_files, unlock

BATCH = os.path.join(RAW, '批次月份.csv')
IMG = ('.jpg', '.jpeg', '.png', '.bmp')


# ---------- 解压、登记 ----------
def digest(path):
    with open(path, 'rb') as f:
        return hashlib.file_digest(f, 'sha256').digest()


def contents(folder):
    return {p.relative_to(folder): None if p.is_dir() else digest(p) for p in folder.rglob('*')}


def available(path, folder=False):
    stem, ext = (path.name, '') if folder else os.path.splitext(path.name)
    n, dest = 1, path
    while dest.exists():
        n += 1
        dest = path.with_name(f'{stem}_{n}{ext}')
    return dest


def fingerprint(files):
    # 重新打包、改包名或更换外层文件夹不影响逐件内容；保留重复文件的份数。
    return hashlib.sha256(''.join(sorted(files.values())).encode()).hexdigest()


def file_hashes(folder):
    return {p.as_posix(): h.hex() for p, h in contents(folder).items() if h is not None}


def receipt_book(path, batches):
    book = json.loads(path.read_text(encoding='utf8')) if path.exists() else {}
    known = {x['目录'] for x in book.values()}
    for rel in batches['目录']:
        folder = Path(RAW, rel)
        if rel not in known and folder.is_dir():
            # 升级前的收件目录也参加比较。
            files = file_hashes(folder)
            day = datetime.fromtimestamp(folder.stat().st_ctime).date().isoformat()
            book.setdefault(fingerprint(files), dict(日期=day, 目录=rel, 文件=files))
    return book


def old_files(book, files, month):
    # 同名表由 month_files 取最后一份。重复出现的旧内容不能变成最新版。
    versions, latest = {}, {}
    for item in book.values():
        if not Path(item['目录']).name.startswith(month + '_'):
            continue
        for f, h in item['文件'].items():
            if f in item.get('旧版', []):
                continue
            name = Path(f).name
            versions.setdefault(h, set()).add(name)
            latest[name] = h
    return [f for f, h in files.items() if h in versions and
            all(latest[name] != h for name in versions[h])]


def unpack(src, month, *, distribute=False):
    """解压（或复制）到 data/raw/收到的/<月份>_<名字>/，登记它是哪个月的。返回文件夹。"""
    src = Path(src)
    name = re.sub(r'[\\/:*?"<>|]', ' ', src.name if src.is_dir() else src.stem).strip()
    base = Path(RAW, '收到的', f'{month}_{name}')
    base.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=RAW) as temp:
        stage = Path(temp, '解包')
        stage.mkdir()
        if src.is_dir():
            shutil.copytree(src, stage, dirs_exist_ok=True)
            nested(stage)
        elif src.suffix.lower() == '.zip':
            unzip(src, stage)
        elif src.suffix.lower() in ('.rar', '.7z'):
            raise ValueError(f'{src} 不是 zip，请先解压成文件夹再给我')
        else:
            shutil.copy2(src, stage)
        unlock(stage)
        d = batch_table()
        history = Path(RAW, '收件指纹.json')
        book = receipt_book(history, d)
        files = file_hashes(stage)
        key = fingerprint(files)
        if key in book:
            old = book[key]
            date = datetime.fromisoformat(old['日期'])
            print(f'!! {month} {src.name} 这个包 {date.month}月{date.day}日收过，这次没有再用，仍用现在的版本')
            return str(Path(RAW, old['目录']))
        stale = old_files(book, files, month)
        for f in stale:
            # 旧版原件还在原收件目录。另存这次收到的副本，避免被遍历批次的程序选中。
            saved = Path(RAW, '收到的', '换下来的旧文件', base.name, f)
            saved.parent.mkdir(parents=True, exist_ok=True)
            (stage / f).rename(available(saved))
            print(f'!! {month} {src.name} 里的 {f} 是收过的旧版，这次没有再用，请核对新版')
        to, n = base, 1
        while to.exists():
            n += 1
            to = base.with_name(f'{base.name}_{n}')
        stage.rename(to)
        if distribute:
            distribute_files(to, month)
        rel = to.relative_to(RAW).as_posix()
        new = Path(temp, '登记.csv')
        pd.concat([d, pd.DataFrame([dict(目录=rel, 月份=month)])]).to_csv(new, index=False)
        os.replace(new, BATCH)
        book[key] = dict(日期=datetime.now().date().isoformat(), 目录=rel, 文件=files, 旧版=stale)
        saved = Path(temp, history.name)
        saved.write_text(json.dumps(book, ensure_ascii=False), encoding='utf8')
        os.replace(saved, history)
    return str(to)


def nested(folder):
    # 只展开本层原来就有的包，里面的包交给下一层处理。
    for p in sorted(folder.rglob('*')):
        if p.is_file() and p.suffix.lower() == '.zip':
            unzip(p, available(p.with_suffix(''), folder=True))


def unzip(src, to):
    to = Path(to)
    to.mkdir(parents=True, exist_ok=True)
    dirs = {(): to}
    with zipfile.ZipFile(src) as z:
        for entry in z.infolist():
            name = entry.orig_filename
            if not entry.flag_bits & 0x800:   # 老压缩工具不标编码，逐个还原字节
                raw = name.encode('cp437')
                try:
                    name = raw.decode('utf-8')
                except UnicodeDecodeError:
                    name = raw.decode('gbk')
            name = name.replace('\\', '/')
            parts = tuple(p for p in name.split('/') if p not in ('', '.'))
            if not parts:
                continue
            if '..' in parts or name.startswith('/') or re.match(r'^[A-Za-z]:', name):
                print(f'!! {Path(src).name} 里的 {name!r} 路径不正常，单独放在包内的“请核对路径”里')
                parts = ('请核对路径', parts[-1])
            for p in parts:
                if (re.search(r'[<>:"|?*\x00-\x1f]|[. ]$', p)
                        or re.match(r'^(con|prn|aux|nul|com\d|lpt\d)(\.|$)', p, re.I)):
                    raise ValueError(f'压缩包里的文件名不能用，请改名后再收：{name!r}')
            d = to
            for i, p in enumerate(parts if name.endswith('/') else parts[:-1], 1):
                key = parts[:i]
                if key not in dirs:
                    dirs[key] = available(d / p, folder=True)
                    dirs[key].mkdir()
                d = dirs[key]
            if not name.endswith('/'):
                dest = available(d / parts[-1])
                with z.open(entry) as source, dest.open('xb') as target:
                    shutil.copyfileobj(source, target)
    nested(to)


# ---------- 认文件 ----------
def what(path):
    """返回 (是什么, 月份或 '')。"""
    name, ext = os.path.basename(path), os.path.splitext(path)[1].lower()
    try:
        if ext == '.pdf':
            return pdf(path, name)
        if ext in IMG:
            for k, v in (('公积金', '公积金明细'), ('社保', '社保汇总表'), ('报销|支付证明', '报销单'), ('货单|送货', '送货单'), ('工资', '工资表')):
                if re.search(k, name):
                    return v, ''
            return ('报销单', '') if re.search('报销|支付证明', os.path.basename(os.path.dirname(path))) else ('不认识的图片', '')
        if ext in ('.xls', '.xlsx'):
            return sheet(path, name, ext)
    except Exception as e:
        return f'打不开（{str(e).splitlines()[0] if str(e) else type(e).__name__}）', ''
    return ('来往说明', '') if ext in ('.txt', '.docx', '.doc') else ('不认识的文件', '')


def pdf(path, name):
    t = PdfReader(path).pages[0].extract_text() or ''
    flat = re.sub(r'\s', '', t)
    m = re.search(r'起始日期(20\d\d)(\d\d)\d\d', flat)
    if m and '机构/柜员/流水' in flat:
        return '中行流水', f'{m.group(1)}-{m.group(2)}'
    if '发票号码' in flat:
        from invoices import parse_invoice
        p = parse_invoice(path)
        return ('雪糕发票' if re.search('冰甲|冰乙', p['seller']) else '发票'), (p['date'] or '')[:7]
    if '支付宝' in flat:
        return '支付宝流水证明（PDF，用 xls 的就行）', ''
    if re.search('货单|送货|合同', name):
        return '送货单', ''
    return '不认识的 PDF', ''


def header(value):
    return re.sub(r'\s+', '', str(value).replace('（', '(').replace('）', ')'))


def column_row(rows, required, aliases=None):
    aliases = aliases or {}
    heads = [[aliases.get(header(c), header(c)) for c in row] for row in rows[:10]]
    if not heads:
        raise ValueError('前10行找不到表头 ' + '、'.join(required))
    i = max(range(len(heads)), key=lambda i: len(set(heads[i]).intersection(required)))
    for col in required:
        if heads[i].count(col) != 1:
            raise ValueError(f'第{i+1}行 {col}列' + ('重名' if col in heads[i] else '缺失') + '，请检查前10行表头')
    return i, heads[i]


def number(value):
    s = unicodedata.normalize('NFKC', str(value)).strip().replace(',', '').replace('−', '-')
    return None if s in ('', '-') else s


def read_table(path, required, numeric=(), aliases=None, optional=()):
    """先看原始表头（避免重名被自动改成 .1），只取本次需要的列。"""
    if isinstance(path, (str, Path)) and str(path).lower().endswith('.csv'):
        with open(path, encoding='utf-8-sig', newline='') as f:
            rows = csv.reader(f)
            i, head = column_row([r for _, r in zip(range(10), rows)], required, aliases)
        raw = pd.read_csv(path, header=None, skiprows=i, dtype=str, keep_default_na=False)
        raw.index += i
    else:
        raw = pd.read_excel(path, header=None, dtype=object, keep_default_na=False)
        i, head = column_row(raw.iloc[:10].values.tolist(), required, aliases)
    cols = [*required, *(c for c in optional if c in head)]
    for c in optional:
        if head.count(c) > 1:
            raise ValueError(f'第{i+1}行 {c}列重名')
    t = raw.loc[i+1:, [head.index(c) for c in cols]].copy()
    t.columns = cols
    changed = False
    for c in cols:
        clean = t[c].map(lambda x: x.strip() if isinstance(x, str) else x)
        changed |= not clean.equals(t[c])
        t[c] = clean
        if c in numeric:
            s = t[c].map(number)
            t[c] = pd.to_numeric(s, errors='coerce')
            bad = s.notna() & t[c].isna()
            if bad.any():
                j = bad.idxmax()
                raise ValueError(f'第{j+1}行 {c}列的数字看不清（{s[j]}）')
    t.attrs['header'] = i, head
    t.attrs['trimmed'] = changed
    return t


def accounts(path):
    cols = ['科目编码', '科目名称']
    t = read_table(path, cols, aliases={'编码': cols[0], '名称': cols[1]})
    t = t.loc[t['科目编码'] != ''].copy()
    codes = t['科目编码'].map(lambda x: unicodedata.normalize('NFKC', str(x)))
    if not codes.str.fullmatch(r'\d{4,}(?:-\d+)*').any():
        raise ValueError('前10行表头下的科目编码列没有有效编码')
    t.attrs['rewrite'] = (t.attrs['header'] != (0, cols) or not codes.equals(t['科目编码'].astype(str))
                          or t.attrs['trimmed'])
    t['科目编码'] = codes
    return t


def sheet(path, name, ext):
    with open(path, 'rb') as stream:
        head = stream.read(4000)
    if head.lstrip(b'\xef\xbb\xbf').startswith(b'<?xml'):
        from parse import parse_xml_sheet
        book = parse_xml_sheet(path)
        rows = [r for s in book.values() for r in s]
        text = header(' '.join(filter(None, book)) + ' '.join(' '.join(r) for r in rows[:10]))
        if '入账时间' in text and '支付宝' in text:
            m = re.search(r'(20\d\d-\d\d)-\d\d \d\d:\d\d', ' '.join(' '.join(r) for r in rows[:40]))
            return '支付宝流水', m.group(1) if m else ''
        return ('往来单位名单' if '门店公司名称' in text or '供应商名称' in text else '其他表格'), ''
    with pd.ExcelFile(path) as x:
        return excel_kind(x, name)


def journal_period(rows):
    """只在表头以上找会计期间，不能把摘要、文件名里的月份当作期间。"""
    periods, labelled = {}, {}
    for i, row in enumerate(rows[:10], 1):
        if '凭证号' in row or '凭证字号' in row:
            break
        title = unicodedata.normalize('NFKC', ''.join(row))
        # 同一行里另写的打印日期不是会计期间
        title = re.sub(r'(?:打印|导出|制表)(?:日期|时间)[:：]?\s*20\d\d(?:年|[-/.])?\d{1,2}(?:(?:月|[-/.])?\d{1,2}日?)?', '', title)
        if re.search('打印日期|导出日期|制表日期', title) and not re.search('会计期间|所属期', title):
            continue
        target = labelled if re.search('会计期间|所属期', title) else periods
        # 2026年11月、2026-11、2026/11、2026.11；写明"会计期间"的还认 202611
        compact = '|(?<=20\\d\\d)(?=(?:0[1-9]|1[0-2])(?!\\d))' if target is labelled else ''
        for y, m in re.findall(r'(?<!\d)(20\d\d)(?:年|[-/.]' + compact + r')(\d{1,2})(?!\d)', title):
            if not 1 <= int(m) <= 12:
                raise ValueError(f'第{i}行 会计期间列月份 {m} 无效')
            target[f'{y}-{int(m):02d}'] = i
    periods = labelled or periods
    if len(periods) > 1:
        raise ValueError('会计期间列有多个不同月份 ' + '、'.join(f'第{i}行 {m}' for m, i in periods.items()))
    return next(iter(periods), '')


def journal_info(path):
    from parse import parse_vouchers
    with pd.ExcelFile(path) as book:
        head = book.parse(0, header=None, nrows=10, dtype=str).fillna('')
        period = journal_period([list(map(header, row)) for row in head.values])
    # parse_vouchers 还会按文件名提示月份，收件时以表内期间和逐行日期为准。
    with redirect_stdout(StringIO()):
        rows = parse_vouchers(path)
    if rows.empty:
        raise ValueError('记账日期列下没有有效分录')
    month = period or rows['month'].iloc[0]
    different = rows[rows['month'] != month]
    if not different.empty:
        r = different.iloc[0]
        raise ValueError(f'第{r.name}行 记账日期列 {r.date:%Y-%m-%d} 与会计期间 {month} 不符，未替换序时簿')
    plain = lambda t: re.sub(r'\s+', '', unicodedata.normalize('NFKC', str(t)))      # 另存时空格常会变，不算改了内容
    lines = sorted((r.date.strftime('%Y-%m-%d'), re.sub(r'^记-0+(?=\d)', '记-', r.vno),
                    plain(r.summary), plain(r.acct), round(r.dr*100), round(r.cr*100)) for r in rows.itertuples())
    return month, hashlib.sha256(json.dumps(lines, ensure_ascii=False).encode()).hexdigest()


def excel_kind(x, name):
    if any('发票基础信息' in s for s in x.sheet_names):
        m = re.search(r'(20\d\d)(\d\d)\d\d-20\d{6}', name)
        return '销项发票', f'{m.group(1)}-{m.group(2)}' if m else ''
    d = x.parse(x.sheet_names[0], header=None, nrows=12, dtype=str).fillna('')
    heads = [list(map(header, r)) for r in d.iloc[:10].values]
    text = ' '.join(x.sheet_names) + ' ' + ' '.join(c for row in heads for c in row)
    has = lambda *k: all(w in text for w in k)
    if has('为什么抽到', '对不对', '应该是', '导入文件'):
        m = re.search(r'20\d\d-(?:0[1-9]|1[0-2])', text)
        return '抽查表', m[0] if m else ''
    if has('卖家公司名', '订单付款时间') or has('订单编号', '实付款(元)'):
        return '1688 订单', month_of(x, '订单付款时间')
    if has('订单实付', '店铺'):
        return '美团订单', month_of(x, '付款时间')
    if any('科目编码' in r or '科目名称' in r or ('编码' in r and '名称' in r) for r in heads) and not has('借方', '贷方'):
        accounts(x)
        return '会计科目表', ''
    if has('店铺', '公司名称') and not has('订单编号'):
        return '美团店铺对照表', ''
    if (re.search('序时', name + text) and has('凭证', '科目')) or has('会计期间', '凭证', '摘要', '科目', '借方', '贷方'):
        return '凭证序时簿', journal_period(heads)
    if has('价税合计', '公司名称', '类型') and re.search('供应商', text):
        return '供应商发票汇总', ''
    if has('有效税额', '发票号码'):
        return '进项发票清单', ''
    if has('部门', '单位部分'):
        return '社保汇总表', ''
    if re.search('公积金', name + text):
        return '公积金明细', ''
    if has('支付证明单'):
        return '报销单（Excel）', ''
    if re.search('工资', name + text) and has('姓名'):
        return '工资表', ''
    if has('入账日期', '支付摘要'):
        return '日记账导入表', ''
    if re.search('反馈|待确认|问题', name + text):
        return '来往说明', ''
    return '其他表格', ''


def month_of(x, col):
    party, price = ('卖家公司名', '实付款(元)') if col == '订单付款时间' else ('店铺', '订单实付')
    d = read_table(x, ['订单编号', col, party], optional=[price])
    t = pd.to_datetime(d[col], format='mixed', errors='coerce').dropna().dt.strftime('%Y-%m')
    return t.mode().iloc[0] if len(t) else ''


# ---------- 放到位 ----------
def statements(base):
    pattern = re.escape(base.stem) + r'(?:-\d+)?' + re.escape(base.suffix)
    if not base.parent.exists():
        return []
    return sorted((p for p in base.parent.iterdir() if p.is_file() and re.fullmatch(pattern, p.name)), key=lambda p: (p != base, p.name))


TEXTS = {}      # 账单文件 -> {一笔流水: 户名和用途}，换账单前看新的有没有少写


def statement_rows(kind, path):
    """和正式解析共用读法，逐笔比较，同一文件内相同行的份数也要对。"""
    import ali
    from parse import parse_boc_pdf
    log = StringIO()
    try:
        with redirect_stdout(log):
            if kind == '中行流水':
                frame = parse_boc_pdf(path)
                rows = [(r.ref.strip(), r.date, round(100*r.amount), round(100*r.balance),
                         round(100*r.debit), round(100*r.credit)) for r in frame.itertuples()]
                texts = [f'{r.cp_name}{r.purpose}' for r in frame.itertuples()]
            else:
                lines = ali._statement(path)
                rows = [((r.get('支付宝流水号') or r['支付宝交易号']).strip(), r['time'], r['delta'], r['end']) for r in lines]
                texts = [ali.wording(r) for r in lines]
            TEXTS[str(path)] = dict(zip(rows, texts))
    finally:
        issues = [s for s in log.getvalue().splitlines() if s.startswith('!! ')]
        for issue in issues:
            print(issue)
    if not rows or any('没有读到承前页余额' not in s for s in issues):
        raise ValueError('流水有缺漏或核对未通过')
    return rows


def date_range(kind, path):
    try:
        dates = [r[1] for r in statement_rows(kind, path)]
        return min(dates), max(dates)
    except Exception:
        return None


def balance_gap(parts):
    """先去掉跨文件重复的笔，再按时间和同日（同秒）余额衔接。"""
    from ali import _chronological
    seen, rows = Counter(), []
    for part in parts:
        here = Counter()
        for key in part:
            here[key] += 1
            if here[key] > seen[key]:
                rows.append(dict(ref=key[0], time=key[1], delta=key[2], end=key[3]))
        seen |= here
    rows.sort(key=lambda r: r['time'])
    rows = _chronological(rows, ordered=True)
    for prev, row in zip(rows, rows[1:]):
        if prev['end'] + row['delta'] != row['end']:
            return row


def statement_target(kind, when, path, base, renumber=None):
    old = statements(base)
    if not old:
        return base, []
    def read(file):
        try:
            return statement_rows(kind, file)
        except Exception as e:
            print(f'!! {when} {kind} {Path(file).name} 不能逐笔核对，两份都留着，请检查原件（{e}）')
            return []

    new = read(path)
    counts = Counter(new)
    covered, retained = [], []
    for p in old:
        rows = read(p)
        less = [k for k, t in TEXTS.get(str(p), {}).items() if len(TEXTS.get(str(path), {}).get(k, t)) < len(t)]
        if rows and Counter(rows) <= counts and less:
            print(f'!! {when} {kind} {Path(path).name} 有 {len(less)} 笔的户名或用途比 {p.name} 写得少（如 {less[0][1]:%Y-%m-%d} {less[0][2]/100:,.2f} 元），两份都留着，用写得全的')
            retained.append((p, rows))
        elif rows and Counter(rows) <= counts:
            covered.append(p)
        elif rows:
            retained.append((p, rows))
    if new and retained:
        gap = balance_gap([r for _, r in retained] + [new])
        if gap:
            names = '、'.join([p.name for p, _ in retained] + [Path(path).name])
            print(f'!! {when} {kind} {names} 已保留，{gap["time"]} 流水号 {gap["ref"]} '
                  f'{gap["delta"]/100:,.2f} 元，余额接不上，请核对有无漏笔或更正')
    # 合并导出后，和新主表日期重叠却不能逐笔覆盖的旧分段另编号，仍参加正式解析。
    # 旧式 XML 可能只有时间清单，日期只用于排文件名，绝不据此删掉旧账单。
    if renumber is not None and len(old) > 1:
        overlap = []
        if base in covered:
            dates = {r[1] for r in new}
            overlap = [p for p, rows in retained if all(r[1] in dates for r in rows)]
        elif not new and not retained and kind == '支付宝流水':
            from parse import parse_xml_sheet
            def times(file):
                rows = next(iter(parse_xml_sheet(file).values()))
                i, head = column_row(rows, ['序号', '入账时间'])
                return Counter(row[head.index('入账时间')].strip() for row in rows[i+1:])
            try:
                clock = times(path)
                if clock and all(times(p) < clock for p in old):
                    overlap = old
            except (ValueError, IndexError, StopIteration, OSError, SyntaxError):
                pass
        n = len(old) + 1
        for p in overlap:
            dest = base.with_name(f'{base.stem}-{n}{base.suffix}')
            while dest.exists() or dest in renumber.values():
                n += 1
                dest = base.with_name(f'{base.stem}-{n}{base.suffix}')
            renumber[p] = dest
            n += 1
        if base in renumber:
            return base, []
    if covered:
        return covered[0], covered[1:]
    n, dest = 1, base
    while dest.exists():
        n += 1
        dest = base.with_name(f'{base.stem}-{n}{base.suffix}')
    return dest, []


def save_old(path):
    old = Path(RAW, '收到的', '换下来的旧文件')
    old.mkdir(parents=True, exist_ok=True)
    shutil.copy2(path, available(old / f'{pd.Timestamp.now():%Y%m%d%H%M%S}_{path.name}'))


def order_target(path, base):
    def ids(f):
        col = read_table(f, ['订单编号'])['订单编号']
        return set(col.astype(str)) - {'', '-', '总计', '合计'}
    existing = statements(base)
    if not existing:
        return base, []
    new, covered = ids(path), []
    for p in existing:
        try:
            old = ids(p)
        except Exception as e:
            print(f'!! {p.name} 订单编号读不出来，保留原件，请核对（{e}）')
            continue
        if old and old <= new:
            covered.append(p)
    if covered:
        return covered[0], covered[1:]
    n, dest = 1, base
    while dest.exists():
        n += 1
        dest = base.with_name(f'{base.stem}-{n}{base.suffix}')
    return dest, []


def place(kind, when, path, month):
    """要放到固定位置的几种，复制过去并返回放在哪；其余的留在原处，程序自己会找到。"""
    if kind == '凭证序时簿':
        try:
            when, version = journal_info(path)
        except Exception as e:
            raise ValueError(f'{Path(path).name} 未替换序时簿，请检查原表（{e}）') from e
    when = when or month
    y, m = when.split('-')
    to = {'中行流水': f'银行流水/示例公户-{y}{m}.pdf', '支付宝流水': f'batch2/银行流水/示例支付宝-{y}{m}.xls',
          '1688 订单': f'batch2/阿里平台/{when} 阿里平台订单明细.xlsx', '美团订单': f'batch2/美团平台/{when} 美团平台订单明细.xlsx',
          '美团店铺对照表': 'batch2/美团平台/美团平台对应公司名称表.xlsx', '凭证序时簿': f'凭证序时账/凭证序时簿_{y}年{m}月.xlsx',
          '往来单位名单': '往来单位名单.xls', '会计科目表': '会计科目表.xlsx'}.get(kind)
    if not to:
        return ''
    to = Path(RAW, to)
    to.parent.mkdir(parents=True, exist_ok=True)
    flow = kind in ('中行流水', '支付宝流水')
    orders = kind in ('1688 订单', '美团订单')
    h = digest(path)
    chart = accounts(path) if kind == '会计科目表' else None
    for p in statements(to) if flow or orders else [to]:
        if p.exists() and digest(p) == h:
            if chart is None or not chart.attrs['rewrite']:
                return os.path.relpath(p, RAW)
    if chart is not None and to.exists():
        try:
            prior = accounts(to)
            if not prior.attrs['rewrite'] and prior.reset_index(drop=True).equals(chart.reset_index(drop=True)):
                return os.path.relpath(to, RAW)
        except Exception as e:
            print(f'!! {month} {to.name} 旧科目表无法读取，请核对新表（{e}）')
    # 同一种资料换了文件名再发，仍可凭换下来的固定文件认出旧版。
    old_dir = Path(RAW, '收到的', '换下来的旧文件')
    if kind == '凭证序时簿' and to.exists():
        # 每次换下来的原表都留着，升级前的旧版本也能按分录识别。
        for prior in [to, *old_dir.glob('*_' + to.stem + '*.xlsx')]:
            try:
                same = journal_info(prior) == (when, version)
            except Exception as e:
                print(f'!! {when} {prior.name} 序时簿无法比对，请核对原件（{e}）')
                continue
            if same:
                if prior == to:
                    return os.path.relpath(to, RAW)
                print(f'!! {when} {Path(path).name} 分录和旧版 {prior.name} 一样，未替换 {to.name}，请核对凭证号')
                return ''
    if to.exists() and any(digest(p) == h for p in old_dir.glob('*_' + to.stem + '*' + to.suffix)
                           if re.fullmatch(r'\d+_' + re.escape(to.stem) + r'(?:-\d+)?(?:_\d+)?' + re.escape(to.suffix), p.name)):
        print(f'!! {when} {Path(path).name} 是换下来的{kind}旧版，这次没有再用，请核对 {to.name}')
        return ''
    others, renumber = [], {}
    if flow:
        to, others = statement_target(kind, when, path, to, renumber)
    elif orders:
        to, others = order_target(path, to)
    with tempfile.TemporaryDirectory(dir=RAW) as tmp:
        copy = shutil.copy2(path, tmp)
        unlock(copy)
        if chart is not None and chart.attrs['rewrite']:
            # 旧解析器只收首行两列，原表保留在收件包内。
            chart.to_excel(copy, index=False)
        if to.exists():
            save_old(to)
            unlock(to)
        for source, target in renumber.items():
            print(f'!! {when} {kind} {source.name} 与新表重叠但不能确认覆盖，保留为 {target.name}，请核对')
            source.rename(target)
        os.replace(copy, to)
    for p in others:
        save_old(p)
        unlock(p)
        p.unlink()
    return os.path.relpath(to, RAW)


def checklist(month):
    """这个月每样资料有没有。返回 [(资料, 有没有, 说明)]"""
    y, m = month.split('-')
    at = lambda *p: os.path.exists(os.path.join(RAW, *p))
    seen = {}
    for b in batch_dirs(month):
        for d, _, fs in os.walk(b):
            for f in fs:
                seen.setdefault(what(os.path.join(d, f))[0], []).append(f)
    n = lambda k: len(set(seen.get(k, [])))

    def covers(folder, col):                   # 订单看实际数据里有没有这个月付款的
        top = os.path.join(RAW, 'batch2', folder)
        paid = set()
        for f in os.listdir(top) if os.path.isdir(top) else []:
            if '订单明细' in f:
                try:
                    d = read_table(os.path.join(top, f), ['订单编号', col])
                except Exception as e:
                    print(f'!! {month} {f} 未用于检查订单，请核对（{e}）')
                    continue
                in_month = pd.to_datetime(d[col], format='mixed', errors='coerce').dt.strftime('%Y-%m') == month
                paid.update(d.loc[in_month, '订单编号'].astype(str))
                if len(paid) >= 3:
                    return True
        return False
    social = {open(f, 'rb').read() for f in month_files(month, '社保', IMG)}
    fund = [f for f in month_files(month, '公积金', IMG + ('.xlsx', '.xls', '.pdf'))]
    forms = month_files(month, '报销', IMG, folder=True)
    return [('中行流水', bool(statements(Path(RAW, '银行流水', f'示例公户-{y}{m}.pdf'))), ''), ('支付宝流水', bool(statements(Path(RAW, 'batch2', '银行流水', f'示例支付宝-{y}{m}.xls'))), ''),
            ('1688 订单', covers('阿里平台', '订单付款时间'), ''), ('美团订单', covers('美团平台', '付款时间'), ''),
            ('报销单', bool(forms), f'{len(forms)} 张'), ('费用发票', n('发票') > 0, f'{n("发票")} 张'),
            ('供应商发票汇总', bool(month_files(month, '发票汇总', ('.xlsx', '.xls'))), ''), ('雪糕发票', n('雪糕发票') > 0, f'{n("雪糕发票")} 张'),
            ('销项发票', n('销项发票') > 0, ''), ('社保汇总表', bool(month_files(month, '社保', IMG + ('.xlsx', '.xls'))), ''),
            ('公积金明细', any(open(f, 'rb').read() not in social for f in fund), '收到的和社保是同一张图' if fund else ''), ('工资表', n('工资表') > 0, ''),
            ('凭证序时簿', at('凭证序时账', f'凭证序时簿_{y}年{m}月.xlsx'), '会计做完账才有，有了才能换成正式凭证号')]


def distribute_files(to, month):
    n = {}
    for d, _, fs in os.walk(to):
        for f in sorted(fs):
            p = os.path.join(d, f)
            kind, when = what(p)
            try:
                where = place(kind, when, p, month)
            except (ValueError, KeyError, zipfile.BadZipFile) as e:
                print(f'!! {month} {f} 没能放到位，请检查原件（{e}）')
                continue
            n[kind] = n.get(kind, 0) + 1
            if where or re.search('不认识|打不开', kind):
                print(('!! ' if kind.startswith('打不开') else '  ') + f'{f}  →  {kind}{"（" + when + "）" if when else ""}  {"放到 " + where if where else "留在原处，请看一眼是什么"}')
    print(f'{to.name}：', '，'.join(f'{k} {v}' for k, v in sorted(n.items(), key=lambda x: -x[1])))


def main():
    month, srcs = sys.argv[1], sys.argv[2:]
    check_base = '--check-base' in srcs
    if check_base:
        srcs.remove('--check-base')
    if not re.fullmatch(r'20\d\d-\d\d', month):
        sys.exit('第一个参数是月份，如 2026-12')
    for s in srcs:
        try:
            unpack(s, month, distribute=True)
        except Exception as e:
            print(f'!! {month} 收不到 {s}，以前的原件还在。请检查压缩包或文件名（{e}）')
            raise
    print(f'\n{month} 资料清单')
    for k, ok, note in checklist(month):
        print(f'  {"√" if ok else "缺"} {k}' + (f'（{note}）' if note and (ok or k in ('公积金明细', '凭证序时簿')) else ''))
    missing = [f for f in ('会计科目表.xlsx', '往来单位名单.xls') if not Path(RAW, f).is_file()]
    if check_base and missing:
        print(f'!! {month} 缺少基础资料 {"、".join(missing)}，请补齐再运行，尚未解析')
        sys.exit(1)


if __name__ == '__main__':
    main()
