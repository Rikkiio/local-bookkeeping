"""把原始资料解析成结构化表格，输出到 data/parsed/*.csv。

用法: python src/parse.py
"""
import os, re, glob, math, unicodedata
from datetime import datetime
import xml.etree.ElementTree as ET
import pandas as pd
from pypdf import PdfReader

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RAW = os.path.join(ROOT, 'data', 'raw')
OUT = os.path.join(ROOT, 'data', 'parsed')


def _text(x):
    return '' if x is None or pd.isna(x) else str(x).strip()


def _num(s):
    text = unicodedata.normalize('NFKC', _text(s)).replace('−', '-')
    if text in ('', '-'):
        return 0.0
    if ',' in text and not re.fullmatch(r'[+-]?\d{1,3}(,\d{3})+(\.\d+)?', text):
        raise ValueError('千分位不正确')
    n = float(text.replace(',', ''))
    if not math.isfinite(n):
        raise ValueError('金额不是有效数字')
    return n


def _header(rows, required, optional=(), aliases=None):
    """先在原始行中定位表头，防止读表工具给同名列自动加后缀。"""
    aliases = aliases or {}
    def clean(x):
        key = re.sub(r'\s+', '', _text(x))
        return aliases.get(key, key)
    candidates = [[clean(v) for v in row] for row in rows[:10]]
    if not candidates:
        raise ValueError('前10行缺少表头 ' + '、'.join(required))
    i = max(range(len(candidates)), key=lambda j: len(set(required).intersection(candidates[j])))
    head = candidates[i]
    missing = [c for c in required if c not in head]
    duplicate = [c for c in [*required, *optional] if head.count(c) > 1]
    if missing or duplicate:
        why = ('缺少列 ' + '、'.join(missing) if missing else '')
        if duplicate:
            why += ' 重名列 ' + '、'.join(duplicate)
        raise ValueError(f'前10行中第{i+1}行表头{why}')
    return i, {c: head.index(c) for c in [*required, *optional] if c in head}


def read_table(path, required, optional=(), aliases=None, sheet_name=0, amounts=()):
    """按清理过的表头取列，保留原表行号（从 1 开始）供报错。"""
    if str(path).lower().endswith('.csv'):
        import csv
        with open(path, encoding='utf-8-sig', newline='') as f:
            raw = pd.DataFrame(csv.reader(f)).fillna('')
    else:
        raw = pd.read_excel(path, sheet_name=sheet_name, header=None, dtype=object, keep_default_na=False)
    i, cols = _header(raw.head(10).values.tolist(), required, optional, aliases)
    data = raw.iloc[i+1:, list(cols.values())].copy()
    data.columns = list(cols)
    data.index += 1
    for c in data:
        if c in amounts:
            data[c] = _numbers(data[c], c)
        else:
            data[c] = data[c].map(_text)
    return data


def _numbers(series, col):
    out = []
    for row, value in series.items():
        try:
            if pd.isna(value):  # keep_default_na=False 时空格是空串，Excel 错误值才是 NaN。
                raise ValueError
            out.append(_num(value))
        except (ValueError, OverflowError):
            raise ValueError(f'第{row}行「{col}」列金额读不出（{value!r}）') from None
    return out


def _cents(amount):
    return round(amount * 100)


def _file_month(path):
    m = re.search(r'-(20\d\d)(\d\d)', os.path.basename(path))
    return f'{m[1]}-{m[2]}' if m else ''


def _location(r, src):
    return (f'{src} 第{r.page}页第{r.seq}行 {r.date:%Y-%m-%d} '
            f'{r.cp_name or "户名空白"} {r.amount:,.2f} 元')


def _balance_breaks(df, opening=None):
    bal = _cents(opening) if opening is not None else None
    prev = None
    for r in df.itertuples():
        start = _cents(r.balance) - _cents(r.credit) + _cents(r.debit)
        if bal is not None and bal != start:
            yield r, prev, f'余额不连续，上一笔余额 {bal/100:,.2f} 元，这笔之前应有 {start/100:,.2f} 元'
        bal, prev = _cents(r.balance), r


def check_merged(bank):
    """文件之间也要接得上。跨月只提醒，不拦本月。"""
    for r, prev, msg in _balance_breaks(bank):
        month = r.date.strftime('%Y-%m')
        cross = prev.date.strftime('%Y-%m') != month
        yield month, cross, _location(r, r.src) + (' 上月末和本月初' if cross else ' ') + msg


def _bars(line, wide):
    pos, bars = 0, {}
    for i, x in enumerate(line):
        if x == '|':
            bars[pos] = i
        pos += 2 if wide and unicodedata.east_asian_width(x) in ('W', 'F') else 1
    return bars


def _recut(line, header):
    """原文里也有竖线时，仅按能核实的边界切。兼容中文占两格的定宽表。"""
    if header:
        for wide in (False, True):
            bars = _bars(line, wide)
            edges = list(_bars(header, wide))
            if len(edges) == 12 and all(p in bars for p in edges) and edges[-1] == max(bars):
                return [line[bars[a]+1:bars[b]].strip() for a, b in zip(edges, edges[1:])]
    elif line.startswith('|') and line.endswith('|'):
        # 无表头的导出有时用两侧带空格的竖线分列，字段里的裸竖线原样保留。
        cells = line[1:-1].split(' | ')
        if len(cells) == 11:
            return [x.strip() for x in cells]
    return None


def parse_boc_pdf(path, issues=None):
    """中国银行对公账户对账单 PDF（定宽表格文字版）。"""
    rows, cur = [], None
    src = os.path.basename(path)
    opening = None
    footers = []
    header = None

    def report(month, msg):
        print('!! ' + msg)
        if issues is not None:
            issues.append((month, msg))

    for page, pg in enumerate(PdfReader(path).pages, 1):
        txt = pg.extract_text() or ''
        if page == 1:
            m = re.search(r'承前页余额[\s|:：]*(-?[\d,]+(?:\.\d+)?)', txt)
            if m:
                opening = _num(m[1])
        for lineno, ln in enumerate(txt.splitlines(), 1):
            s = ln.strip()
            if not s.startswith('|') and not re.match(r'^\d+\s*\|', s):
                continue
            c = [x.strip() for x in s.removeprefix('|').removesuffix('|').split('|')]
            if len(c) == 11 and ('序号' in re.sub(r'\s+', '', c[0]) or
                                 ('余额' in c[8] and '流水' in c[9])):
                header = s
                continue
            continuation = cur is not None and c[:2] == ['', '']
            if len(c) != 11 and (continuation or c[0].isdigit()):
                fixed = _recut(s, header)
                if fixed:
                    c = fixed
                elif continuation:
                    month = cur['day'][:4] + '-' + cur['day'][4:6]
                    report(month, f'{src} 第{page}页第{lineno}行 流水{cur["seq"]}续行分列不清，请核对原文：{s}')
                    cur = None
                    continue
            if re.fullmatch(r'\d+', c[0]):
                cur = None
                seq = int(c[0])
                where = f'{src} 第{page}页第{seq}行'
                month = _file_month(path)
                field = '记账日'
                try:
                    if not re.fullmatch(r'\d{6}', c[1]):
                        raise ValueError
                    date = datetime.strptime('20' + c[1], '%Y%m%d')
                    month = date.strftime('%Y-%m')
                    where += f' {date:%Y-%m-%d}'
                    field = '表格分列'
                    if len(c) != 11:
                        raise ValueError
                    numbers = []
                    for field, raw in zip(('借方', '贷方', '余额'), c[6:9]):
                        if field == '余额' and raw in ('', '-', '－'):
                            raise ValueError
                        numbers.append(_num(raw))
                        _cents(numbers[-1])
                    field = '借方或贷方'
                    if not (c[6] or c[7]):
                        raise ValueError
                    cur = dict(day='20' + c[1], value_day='20' + c[2], type=c[3], memo=c[5],
                               debit=numbers[0], credit=numbers[1], balance=numbers[2],
                               ref=c[9], note=c[10], page=page, seq=seq, page_end=page)
                except (ValueError, IndexError, OverflowError):
                    cur = None
                    report(month, f'{where}「{field}」无法解析，请对照原件核实：{s}')
                    continue
                # 有的对账单逐页从 1 编号，有的跨页连续编号。
                expected = rows[-1]['seq'] + 1 if rows else 1
                if seq != expected and not (seq == 1 and rows and rows[-1]['page'] != page):
                    report(month, f'{where} {c[10].split("/")[0]} {c[6] or c[7]} 元，序号不连续，应为 {expected}，请核对是否漏行')
                rows.append(cur)
            elif len(c) == 11 and continuation:
                cur['memo'] += c[5]
                cur['ref'] += c[9]
                cur['note'] += c[10]
                if c[5] or c[9] or c[10]:
                    cur['page_end'] = page
        footer = re.search(r'本页余额[\s|:：]*(-?[\d,]+(?:\.\d+)?)', txt)
        if footer and rows:
            footers.append((len(rows) - 1, _num(footer[1])))
    df = pd.DataFrame(rows, columns='day value_day type memo debit credit balance ref note page seq page_end'.split())
    df['date'] = pd.to_datetime(df['day'], format='%Y%m%d')
    # 备注 = "对方户名/对方开户行"
    df['cp_name'] = df['note'].str.split('/').str[0].str.strip()
    df['cp_bank'] = df['note'].str.split('/', n=1).str[1].fillna('').str.strip()
    # 用途 = 凭证号码/业务编号 之后的文字
    df['purpose'] = df['memo'].str.split('/', n=1).str[1].fillna('').str.strip()
    # 对于含系统参考号的摘要，只保留斜杠前的中文用途。
    head = df['memo'].str.split('/', n=1).str[0].str.strip()
    flip = df['purpose'].str.match('OBSS') & head.str.contains('[一-鿿]')
    df.loc[flip, 'purpose'] = head[flip]
    plain = ~df['memo'].str.contains('/')
    df.loc[plain, 'purpose'] = head[plain].str.findall(r'(?:\d{1,2}月)?[一-鿿]+').str.join('')
    # 税款所属期也可能用数字写，保留原文里的年月。
    special = df['type'].eq('实时缴税') & head.str.contains(r'所属|滞纳金|补缴|\d+月|20\d\d[-.]\d+|(?<!\d)20\d{4}(?:\d\d)?(?!\d)')
    special |= plain & head.str.contains(r'\d+号?分?店')
    df.loc[special, 'purpose'] = df.loc[special, 'memo']
    df['amount'] = (df['credit'].map(_cents) - df['debit'].map(_cents)) / 100
    if df.empty:
        report(_file_month(path), f'{src} 没读到流水，请检查文件是否完整')
        return df
    if opening is None:
        report(df.iloc[0].date.strftime('%Y-%m'), f'{src} 第一页没有读到承前页余额，无法核对第一笔流水')
    breaks = list(_balance_breaks(df, opening))
    for r, prev, msg in breaks:
        if prev is None or prev.date.strftime('%Y-%m') == r.date.strftime('%Y-%m'):
            report(r.date.strftime('%Y-%m'), _location(r, src) + ' ' + msg)
    for i, footer in footers:
        r = df.iloc[i]
        if _cents(footer) != _cents(r.balance):
            report(r.date.strftime('%Y-%m'), f'{_location(r, src)} 余额 {r.balance:,.2f} 元，和本页余额 {footer:,.2f} 元不一致')
    print(src, 'rows', len(df), 'balance breaks', len(breaks))
    return df


def check_balance(df, opening):
    return sum(1 for _ in _balance_breaks(df, opening))


def _book_date(value, epoch):
    from openpyxl.utils.datetime import from_excel
    text = unicodedata.normalize('NFKC', _text(value))
    if re.fullmatch(r'\d{8}', text):
        return datetime.strptime(text, '%Y%m%d')
    if re.fullmatch(r'\d+(\.\d+)?', text):
        value = from_excel(float(text), epoch)
        if not isinstance(value, datetime):
            raise ValueError
        return value
    if '-' not in text:
        text = text.replace('年', '-').replace('月', '-').replace('日', '').replace('/', '-').replace('.', '-', 2)
    if not re.fullmatch(r'\d{4}-\d{1,2}-\d{1,2}(?:[ T]\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?)?', text):
        raise ValueError
    try:
        return datetime.fromisoformat(text)
    except ValueError:
        return pd.Timestamp(text).to_pydatetime()


def _book_month(text):
    m = re.search(r'(?<!\d)(20\d\d)[年./_-]?(0?[1-9]|1[0-2])(?:月|(?!\d))', text)
    return f'{m[1]}-{int(m[2]):02d}' if m else ''


def parse_vouchers(path):
    required = '日期 凭证号 摘要 科目 借方 贷方'.split()
    with pd.ExcelFile(path) as book:
        raw = book.parse(0, header=None, dtype=object, keep_default_na=False)
        epoch = book.book.epoch
    i, cols = _header(raw.head(10).values.tolist(), required, ['制单人'],
                      {'记账日期':'日期', '凭证日期':'日期', '制单日期':'日期', '凭证字号':'凭证号',   # 亿企导出的写"记账日期"
                       '会计科目':'科目', '借方金额':'借方', '贷方金额':'贷方'})
    df = raw.iloc[i+1:, list(cols.values())].copy()
    df.columns = list(cols)
    df.index += 1
    if '制单人' not in df:
        df['制单人'] = ''
    for col in ('日期', '凭证号', '摘要', '科目', '制单人'):
        errors = df[col].isna()
        if errors.any():
            raise ValueError(f'第{df.index[errors][0]}行「{col}」列有 Excel 错误值')
        df[col] = df[col].map(_text)
    df = df[~df['科目'].str.fullmatch(r'(?:本[月期页]|总)?(?:合计|小计|累计)')].copy()
    for col in ('日期', '凭证号'):
        df[col] = df[col].replace('', pd.NA).ffill()
    for col in ('借方', '贷方'):
        df[col] = _numbers(df[col], col)
    missing = df['科目'].eq('') & (df['借方'].ne(0) | df['贷方'].ne(0))
    if missing.any():
        raise ValueError(f'第{df.index[missing][0]}行「科目」列为空')
    df = df[df['科目'].ne('')].copy()
    dates, seen_dates = [], {}
    for n, value in df['日期'].items():
        try:
            key = _text(value)
            if key not in seen_dates:
                seen_dates[key] = pd.Timestamp(_book_date(key, epoch)).as_unit('ns')
            dates.append(seen_dates[key])
        except (ValueError, TypeError, OverflowError):
            raise ValueError(f'第{n}行「日期」列读不出（{value!r}）') from None
        if not _text(df.at[n, '凭证号']):
            raise ValueError(f'第{n}行「凭证号」列为空')
        if not re.match(r'^\d+(?:[-\s]|$)', df.at[n, '科目']):
            raise ValueError(f'第{n}行「科目」列没有科目编码（{df.at[n, "科目"]!r}）')
    df['日期'] = pd.to_datetime(dates)
    df.columns = ['date', 'vno', 'summary', 'acct', 'dr', 'cr', 'maker']
    sp = df['acct'].str.split(r'\s+', n=1, expand=True)
    df['acct_code'] = sp.get(0, '')
    df['acct_name'] = sp[1].fillna('') if 1 in sp else ''
    # 从科目文字中提取辅助核算编码和名称。
    m = df['acct_name'].str.extract(r'^(?P<acct_title>[^-]+(?:-[^-\d][^-]*)*)-(?P<aux_code>\d{5})-(?P<aux_name>.+)$')
    df['aux_code'] = m['aux_code']
    df['aux_name'] = m['aux_name'].str.strip()
    df['acct_title'] = m['acct_title'].fillna(df['acct_name'])
    df['month'] = df['date'].dt.strftime('%Y-%m')
    df['vid'] = df['month'] + '/' + df['vno'].astype(str)
    df['line'] = df.groupby('vid').cumcount()
    expected = _book_month(os.path.basename(path))
    if not expected:
        for row in raw.iloc[:i].values:
            title = ''.join(map(_text, row))
            if '会计期间' in title or '所属期' in title:
                expected = _book_month(title)
                if expected:
                    break
    if expected and not df['month'].eq(expected).any():
        print(f'!! {os.path.basename(path)} 没有 {expected} 的凭证，请核对序时簿的会计期间和日期列')
    return df


def parse_xml_sheet(path):
    ns = '{urn:schemas-microsoft-com:office:spreadsheet}'
    out = {}
    for ws in ET.parse(path).getroot().iter(ns + 'Worksheet'):
        sheet = _text(ws.get(ns + 'Name'))
        rows = []
        for n, row in enumerate(ws.iter(ns + 'Row'), 1):
            cells = []
            entries = row.findall(ns + 'Cell')
            if not entries:
                # 旧式简表把 Data 直接放在 Row 下，没有 Cell 包装。
                rows.append([''.join(d.itertext()).strip() for d in row.findall(ns + 'Data')])
                continue
            for c in entries:
                pos = c.get(ns + 'Index', str(len(cells) + 1))
                if not pos.isdecimal() or not len(cells) < int(pos) <= 16384:
                    raise ValueError(f'{sheet} 第{n}行第{pos}列的单元格位置不对')
                cells.extend([''] * (int(pos) - len(cells) - 1))
                data = c.find(ns + 'Data')
                cells.append('' if data is None else ''.join(data.itertext()).strip())
                across = c.get(ns + 'MergeAcross', '0')
                if not across.isdecimal() or int(across) + len(cells) > 16384:
                    raise ValueError(f'{sheet} 第{n}行第{pos}列的合并范围不对')
                cells.extend([''] * int(across))
            rows.append(cells)
        out[sheet] = rows
    return out


_PARTNER_KINDS = {'supplier': '供应商', 'customer': '门店客户', 'other': '其他往来'}
_PARTNER_COLUMNS = ['kind', 'code', 'name', 'tax_id', 'remark']


def _partner_kind(text):
    kinds = [kind for kind, pattern in [('supplier', '供应商|供货商|供应单位|预付账款'),
                                       ('customer', '门店|客户|应收账款'), ('other', '其他|其它')]
             if re.search(pattern, re.sub(r'\s+', '', text))]
    return kinds[0] if len(kinds) == 1 else None


def _legacy_partner_columns(sheet, rows):
    # 旧简表只有空白首行和每行两项的记录，按内容识别五位编码和名称。
    if sheet not in ('供应商名称', '门店公司名称', '其他名称') or not rows or any(rows[0]):
        return None
    cols = {}
    for row in rows:
        if not any(row):
            continue
        values = [(i, x) for i, x in enumerate(row) if x]
        codes = [i for i, x in values if re.fullmatch(r'\d{5}', x)]
        names = [i for i, x in values if not x.isdecimal()]
        if len(values) != 2 or len(codes) != 1 or len(names) != 1:
            return None
        found = {'编码': codes[0], '名称': names[0]}
        if cols and found != cols:
            return None
        cols = found
    return cols


def parse_partners(path):
    sh = parse_xml_sheet(path)
    aliases = {'编号':'编码', '纳税人识别号':'税号', '统一社会信用代码':'税号', '公司名称':'名称', '单位名称':'名称'}
    for prefix in ('往来单位', '往来', '辅助核算', '供应商', '客户', '门店', '门店公司', '其他', '单位'):
        aliases[prefix + '编号'] = '编码'
        for col in ('编码', '名称'):
            aliases[prefix + col] = col
    grouped = {k: [] for k in _PARTNER_KINDS}
    src = os.path.basename(path)
    for sheet, rows in sh.items():
        try:
            i, cols = _header(rows, ['编码', '名称'], ['税号', '备注'], aliases)
        except ValueError as e:
            cols = _legacy_partner_columns(sheet, rows)
            if cols is None:
                print(f'!! {src} 工作表「{sheet}」{e}，未使用，请核对名单')
                continue
            i = -1
        title = ' '.join(' '.join(r) for r in rows[:i+1])
        kind = _partner_kind(title) or _partner_kind(sheet)
        if not kind:
            remarks = [r[cols['备注']] for r in rows[i+1:] if '备注' in cols and len(r) > cols['备注']]
            kind = _partner_kind(' '.join(remarks))
        if not kind:
            print(f'!! {src} 工作表「{sheet}」看不出是哪种往来，未使用，请注明名单类型')
            continue
        items = []
        for n, row in enumerate(rows[i+1:], i+2):
            if not any(row):
                continue
            fields = {k: row[j] if j < len(row) else '' for k, j in cols.items()}
            missing = [k for k in ('编码', '名称') if not fields[k]]
            if missing:
                print(f'!! {src} 工作表「{sheet}」第{n}行「{"、".join(missing)}」列为空，未用此行，请补全')
                continue
            items.append([kind, fields['编码'], fields['名称'], fields.get('税号', ''), fields.get('备注', '')])
        grouped[kind].append(items)
    recs = []
    for kind, label in _PARTNER_KINDS.items():
        if not grouped[kind]:
            print(f'!! {src} 缺少可识别的{label}名单，请核对表名和表头')
        for items in grouped[kind]:
            recs.extend(items)
    data = pd.DataFrame(recs, columns=_PARTNER_COLUMNS)
    # 有效的空工作表和根本没读到的工作表不能都当成“名单上没人”。
    data.attrs['read_kinds'] = {kind for kind, sheets in grouped.items() if sheets}
    return data


def parse_accounts(path):
    df = read_table(path, ['编码', '名称'], aliases={'科目编码':'编码', '科目名称':'名称'})
    return df[df['编码'].ne('')].rename(columns={'编码':'code', '名称':'name'})


def main():
    os.makedirs(OUT, exist_ok=True)
    banks, issues = [], []
    files = glob.glob(os.path.join(RAW, '银行流水', '示例公户-*.pdf'))
    for f in sorted(files, key=lambda x: (len(x), x)):
        try:
            b = parse_boc_pdf(f, issues)
        except Exception as e:
            msg = f'{os.path.basename(f)} 中行流水读不出来，请重新提供这份文件：{str(e).splitlines()[0] if str(e) else type(e).__name__}'
            print('!! ' + msg)
            issues.append((_file_month(f), msg))
            continue
        if b.empty:
            continue
        b['src'] = os.path.basename(f)
        banks.append(b)
    banks.sort(key=lambda b: b.iloc[0].date)
    seen, parts = {}, []
    text = ['type', 'memo', 'cp_name', 'cp_bank', 'purpose']
    for b in banks:
        keep, repeated = [], []
        for r in b.itertuples():
            key = (r.day, r.ref, _cents(r.debit), _cents(r.credit), _cents(r.balance))
            first, part, row = seen.setdefault(key, (r.src, len(parts), r.Index))
            if first != r.src:
                repeated.append((r, first))
                kept = parts[part].loc[row]
                if len(f'{r.cp_name}{r.purpose}') > len(f'{kept.cp_name}{kept.purpose}'):      # 两份写得不一样，用写得全的
                    parts[part].loc[row, text] = b.loc[r.Index, text].tolist()
            else:
                keep.append(r.Index)
        if repeated:
            r, first = repeated[0]
            print(f'!! {_location(r, r.src)} 流水号 {r.ref} 与 {first} 重复，这份文件共 {len(repeated)} 笔重复，已只保留一份')
        parts.append(b.loc[keep].copy())
    bank = pd.concat(parts, ignore_index=True) if parts else pd.DataFrame(
        columns='day value_day type memo debit credit balance ref note page seq date cp_name cp_bank purpose amount src'.split())
    for month, cross, msg in check_merged(bank):
        if (month, msg) not in issues:
            print('!! ' + msg)
            if not cross:
                issues.append((month, msg))
    pd.DataFrame(issues, columns=['月份', '问题']).to_csv(os.path.join(OUT, '中行流水核对.csv'), index=False, encoding='utf-8-sig')
    bank.insert(0, 'bid', range(len(bank)))
    bank['page_end'] = bank.pop('page_end') if 'page_end' in bank else bank['page']
    bank.to_csv(os.path.join(OUT, 'bank_boc.csv'), index=False, encoding='utf-8-sig')

    books = []
    for f in sorted(glob.glob(os.path.join(RAW, '凭证序时账', '*.xlsx'))):
        try:
            books.append(parse_vouchers(f))
        except Exception as e:
            print(f'!! {os.path.basename(f)} 凭证序时簿读不出来，本次未使用，请核对文件（{" ".join(str(e).splitlines()) or type(e).__name__}）')
    vs = pd.concat(books, ignore_index=True) if books else pd.DataFrame(
        columns='date vno summary acct dr cr maker acct_code acct_name aux_code aux_name acct_title month vid line'.split())
    vs.to_csv(os.path.join(OUT, 'vouchers.csv'), index=False, encoding='utf-8-sig')
    print('voucher lines', len(vs), 'vouchers', vs['vid'].nunique())

    for filename, reader, columns, target in [
            ('往来单位名单.xls', parse_partners, _PARTNER_COLUMNS, 'partners.csv'),
            ('会计科目表.xlsx', parse_accounts, ['code', 'name'], 'accounts.csv')]:
        try:
            data = reader(os.path.join(RAW, filename))
        except Exception as e:
            print(f'!! {filename} 本次未使用，请检查原件（{" ".join(str(e).splitlines()) or type(e).__name__}）')
            data = pd.DataFrame(columns=columns)
        data.to_csv(os.path.join(OUT, target), index=False, encoding='utf-8-sig')


if __name__ == '__main__':
    main()
