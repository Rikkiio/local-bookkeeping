"""解析数电票 PDF（文字版），输出 data/parsed/invoices.csv。

用法: python src/invoices.py
"""
import os, re, glob, unicodedata
from decimal import Decimal
import pandas as pd
from pypdf import PdfReader
from common import ROOT

TAXID = r'[0-9A-Z]{18}'


def clean_header(x):
    return re.sub(r'\s+', '', unicodedata.normalize('NFKC', str(x))) if pd.notna(x) else ''


def find_header(rows, required, optional=(), aliases=None):
    """在原始表头上检查重名，避免 Excel 读取器先把第二个同名列改成 .1。"""
    names = {clean_header(k): k for k in [*required, *optional]}
    names.update({clean_header(k): v for k, v in (aliases or {}).items()})
    choices = []
    for i, row in enumerate(rows):
        if i == 10:
            break
        header = [names.get(clean_header(x), clean_header(x)) for x in row]
        choices.append((i, header))
    i, header = max(choices, key=lambda t: len(set(t[1]).intersection(required)), default=(0, []))
    missing = [k for k in required if k not in header]
    repeated = [k for k in [*required, *optional] if header.count(k) > 1]
    if missing or repeated:
        why = ('缺列 ' + '、'.join(missing) if missing else '')
        if repeated:
            why += ' 重名列 ' + '、'.join(repeated)
        raise ValueError(f'前 10 行中第 {i+1} 行表头{why}')
    # 不参与判断的同名列仍保留，保证多份表可以拼接。
    seen = set()
    for j, name in enumerate(header):
        if not name or name in seen:
            header[j] = f'{name}（第{j+1}列）'
        seen.add(header[j])
    return i, header


def read_table(path, required, optional=(), aliases=None, sheet_name=0):
    """发票和平台订单共用。索引保留原表行号，票号按文本读取。"""
    data = pd.read_excel(path, sheet_name=sheet_name, header=None, dtype=object, keep_default_na=False)
    i, header = find_header(data.head(10).values, required, optional, aliases)
    data = data.iloc[i+1:].copy()
    data.columns = header
    data.index += 1
    def trim(x):
        if isinstance(x, str):
            x = x.strip()
            if x in ('', '-', '－'):
                return None
        return x
    for col in data:
        data[col] = data[col].map(trim)
    return data.dropna(how='all')


def money_cents(value):
    """空白和无法辨认的金额都返回 None，由调用方区分是否允许留空。"""
    s = unicodedata.normalize('NFKC', str(value)).strip().replace('−', '-')
    if not re.fullmatch(r'[+-]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)', s):
        return None
    n = Decimal(s.replace(',', ''))
    return round(n * 100) if abs(n) < 10**16 else None


def table_dates(values):
    text = values.astype(str).str.strip().str.replace(r'[年月]', '-', regex=True).str.replace('日', '')
    serial = text.str.fullmatch(r'\d{5}(?:\.\d+)?')
    dates = pd.to_datetime(text.mask(serial), format='mixed', errors='coerce')
    if serial.any():
        dates.loc[serial] = pd.to_datetime(text[serial].astype(float), unit='D', origin='1899-12-30').dt.round('s')
    return dates


def parse_invoice(path):
    txt = '\n'.join((p.extract_text() or '') for p in PdfReader(path).pages)
    lines = [l.strip() for l in txt.splitlines() if l.strip()]
    d = {'file': os.path.basename(path)}
    flat = re.sub(r'\s', '', txt)   # 有的发票抽出来字之间带空格
    d['kind'] = ('火车票' if '铁路电子客票' in flat else '专票' if '专用发票' in flat else '普票' if '普通发票' in flat else '')
    m = re.search(r'\b(\d{20})\b', txt)
    d['number'] = m.group(1) if m else ''
    m = re.search(r'(\d{4})年(\d{2})月(\d{2})日', txt)
    d['date'] = f'{m.group(1)}-{m.group(2)}-{m.group(3)}' if m else ''
    # 名称和税号成对出现：先购买方、后销售方
    ids = [(i, l) for i, l in enumerate(lines) if re.fullmatch(TAXID, l)]
    names = [lines[i - 1] for i, _ in ids]
    d['buyer'], d['buyer_tax_id'] = (names[0], ids[0][1]) if len(ids) > 0 else ('', '')
    d['seller'], d['seller_tax_id'] = (names[1], ids[1][1]) if len(ids) > 1 else ('', '')
    money = unicodedata.normalize('NFKC', txt).replace('−', '-')
    money = re.sub(r'-\s*¥\s*', '¥-', money)
    num = r'(-?\s*(?:\d{1,3}(?:,\d{3})+|\d+)\.\d{2})(?!\d)'
    value = lambda x: float(re.sub(r'[\s,]', '', x))
    m = re.search(r'¥\s*' + num + r'\s+¥\s*' + num + r'\s*(?:\n|$)', money)
    if not m:   # 有的红票只印了负号，没有人民币符号
        m = re.search(r'(?m)^[ \t]*(?:合\s*计\s*)?¥?\s*(?=-)' + num + r'\s+¥?\s*' + num + r'\s*$', money)
    d['amount'] = value(m.group(1)) if m else None
    d['tax'] = value(m.group(2)) if m else None
    m = re.search(r'(?:[圆元角分整]|小写[）)]?|价税合计)\s*[:：]?\s*(?:¥\s*|(?=-))' + num, money)
    d['total'] = value(m.group(1)) if m else None
    d['items'] = '；'.join(re.findall(r'\*([一-鿿]+)\*', txt)[:5])
    if d['kind'] == '火车票':   # 没有购销双方和税额，只有票价（退票的是退票费）
        m = re.search(r'(票价|退票费)[:：]¥?' + num.replace(r'(?!\d)', ''), re.sub(r'\s', '', money))   # 票价后面紧跟着身份证号
        d['total'] = value(m.group(2)) if m else None
        d['amount'], d['tax'] = d['total'], 0.0
        d['seller'] = re.sub(r'^dzfp_\d+_|_\d+\.pdf$', '', d['file'])
        d['items'] = '铁路客运' + ('退票' if m and m.group(1) == '退票费' else '')
    elif d['amount'] is None and d['total'] is not None and '***' in txt:   # 免税
        d['amount'], d['tax'] = d['total'], 0.0
    rates = sorted(set(re.findall(r'(\d{1,2})%', txt)))
    d['rates'] = ','.join(rates)
    d['ok'] = (d['amount'] is not None and d['total'] is not None
               and round(d['amount'] * 100) + round(d['tax'] * 100) == round(d['total'] * 100))
    d['text'] = flat   # 备注、起止地点等，配报销单时用
    return d


def main():
    files = sorted(glob.glob(os.path.join(ROOT, 'data', 'raw', '发票', '**', '*.pdf'), recursive=True))
    rows = []
    for path in files:
        try:
            rows.append(parse_invoice(path))
        except Exception as exc:
            print(f'!! 发票 {os.path.basename(path)} 读不出来（{exc}），这份未导入，请核对原件')
    columns = 'file kind number date buyer buyer_tax_id seller seller_tax_id amount tax total items rates ok'.split()
    df = pd.DataFrame(rows, columns=columns)
    df.to_csv(os.path.join(ROOT, 'data', 'parsed', 'invoices.csv'), index=False, encoding='utf-8-sig')
    with open(os.path.join(ROOT, 'scratch', 'invoices.txt'), 'w', encoding='utf-8') as f:
        f.write(df.drop(columns=['file']).to_string())
        f.write(f"\n\n{len(df)} 张，金额+税额=价税合计 校验通过 {df['ok'].sum()} 张\n")


if __name__ == '__main__':
    main()
