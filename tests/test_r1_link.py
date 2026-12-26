"""流水对凭证。小样本逐行比对第一轮程序，大样本单独计时。"""
import contextlib
import io
from pathlib import Path
import re
import sys
import tempfile
import time

import pandas as pd

sys.dont_write_bytecode = True
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'src'))
from link import BANK_ACCT, WIN_BEFORE, WIN_AFTER, link, norm_name, subset_sum


# 第一轮原算法，保留原来的扫描、排序、选行和赋值方式。
def _words(text):
    # 银行常把店名、用途连在一起写，比较连续两个字，去掉各家公司都有的字样。
    text = re.sub(r'股份有限公司|有限公司|有限责任公司|公司|个体工商户|支付|收到', ' ', norm_name(text))
    return {s[i:i+2] for s in re.findall(r'[一-鿿A-Za-z]{2,}', text) for i in range(len(s) - 1)}


def _choose_amount(exact, summary, main):
    # exact 已按日期距离、流水顺序排好。美团的收款方是平台，不要求与供应商同名。
    if exact['cp_norm'].nunique() <= 1:
        return exact.index[0], 'amount'
    words = _words(summary) | _words(main['summary']) | _words(main['aux_name'])
    scores = {}
    for r in exact.itertuples():
        name = '美团' if r.type == 'B2B支付' and '三快' in r.cp_norm else r.cp_norm
        scores[r.Index] = (len(words & (_words(name) | _words(r.purpose))), -r.dist.value)
    best = max(scores.values())
    tied = [i for i, score in scores.items() if score == best]
    ambiguous = exact.loc[tied, 'cp_norm'].nunique() > 1
    return tied[0], 'amount-ambiguous' if ambiguous else 'amount'


def old_link(bank, vs):
    bank = bank.copy()
    for c in ['vid', 'acct_code', 'acct_name', 'aux_name', 'summary', 'link_method']:
        bank[c] = ''
    cents = (bank['amount'].abs() * 100).round().astype(int)
    bank['cents'] = cents
    taken = set()

    vb = vs[vs['vid'].isin(vs.loc[vs['acct_code'] == BANK_ACCT, 'vid'])]
    jobs = []  # (vid, line) 需要匹配的对方行
    for vid, g in vb.groupby('vid', sort=False):
        bl = g[g['acct_code'] == BANK_ACCT]
        direction = 1 if bl['dr'].sum() > 0 else -1
        others = g[g['acct_code'] != BANK_ACCT]
        jobs.append((vid, g, bl, others, direction))

    def assign(bids, vid, line, method, summary):
        for b in bids:
            taken.add(b)
            bank.loc[b, ['vid', 'acct_code', 'acct_name', 'aux_name', 'summary', 'link_method']] = [
                vid, line['acct_code'], line['acct_name'], line['aux_name'] if isinstance(line['aux_name'], str) else '', summary, method]

    def window(g, direction):
        d = g['date'].iloc[0]
        m = (bank['date'] >= d - pd.Timedelta(days=WIN_BEFORE)) & (bank['date'] <= d + pd.Timedelta(days=WIN_AFTER))
        m &= (bank['amount'] > 0) if direction > 0 else (bank['amount'] < 0)
        return bank[m & ~bank.index.isin(taken)]

    # 第 1 轮：有往来单位名称的行，按名称 + 金额凑
    for vid, g, bl, others, direction in jobs:
        summary = g['summary'].iloc[0]
        for _, line in others.iterrows():
            if not isinstance(line['aux_name'], str):
                continue
            amt = abs(round(line['dr'] * 100) - round(line['cr'] * 100))
            w = window(g, direction)
            w = w[w['cp_norm'] == norm_name(line['aux_name'])]
            if not len(w):
                continue
            # 离凭证日期近的优先
            w = w.assign(dist=(w['date'] - g['date'].iloc[0]).abs()).sort_values(['dist', 'bid'])
            hit = subset_sum(list(zip(w.index, w['cents'])), amt)
            if hit:
                assign(hit, vid, line, 'name+amount', summary)

    # 第 2 轮：其余行（费用、税、互转等），找能凑出"凭证银行金额减去已匹配部分"的流水
    for vid, g, bl, others, direction in jobs:
        summary = g['summary'].iloc[0]
        done = bank.index[bank['vid'] == vid]
        remain = abs(round(bl['dr'].sum() * 100) - round(bl['cr'].sum() * 100)) - int(bank.loc[done, 'cents'].sum())
        if remain <= 0:
            continue
        unmatched = [l for _, l in others.iterrows()
                     if not (isinstance(l['aux_name'], str) and ((bank['vid'] == vid) & (bank['aux_name'] == l['aux_name'])).any())]
        if not unmatched:
            continue
        # 标签用金额最大的那一行对方科目（费用+进项税 时取费用行）
        main = max(unmatched, key=lambda l: abs(round(l['dr'] * 100) - round(l['cr'] * 100)))
        w = window(g, direction)
        w = w.assign(dist=(w['date'] - g['date'].iloc[0]).abs()).sort_values(['dist', 'bid'])
        exact = w[w['cents'] == remain]
        if len(exact):
            bid, method = _choose_amount(exact, summary, main)
            assign([bid], vid, main, method, summary)
            continue
        # 同一对方的多笔凑（如电信费 3 笔）
        for cp, wc in w.groupby('cp_norm', sort=False):
            hit = subset_sum(list(zip(wc.index, wc['cents'])), remain, max_n=15)
            if hit:
                assign(hit, vid, main, 'amount-multi', summary)
                break

    return bank.drop(columns=['cents'])


def frames(payments, jobs):
    bank = pd.DataFrame(payments, columns=['date', 'cp_norm', 'purpose', 'amount'])
    bank['bid'] = bank.index
    bank['type'] = '转账'
    bank['date'] = pd.to_datetime(bank['date'])
    postings = []
    for v, (date, summary, lines) in enumerate(jobs):
        total = sum(n for _, _, n in lines)
        for code, cp, value in [(BANK_ACCT, None, total)] + [(a, b, -x) for a, b, x in lines]:
            postings.append((date, str(v), summary, code, code + (cp or ''), cp,
                             max(value, 0) / 100, max(-value, 0) / 100))
    vs = pd.DataFrame(postings, columns='date vid summary acct_code acct_name aux_name dr cr'.split())
    vs['date'] = pd.to_datetime(vs['date'])
    return bank, vs


def choices():
    cp = '模拟青石商行'
    d, later = '2026-12-04', '2026-12-05'
    b, v = frames([(d, cp, '周转借款', -20), (later, cp, '采购货款', -20),
                   (d, cp, '东分店货款', 100), (d, cp, '西分店货款', 100),
                   (d, cp, '甲用途', -50), (d, cp, '乙用途', -50),
                   (d, cp, '东西', -60), (d, cp, '南北', -60),
                   (d, cp+'乙', '借款', -80), (d, cp+'乙', '货款', -80), (d, cp+'乙', '其他', -10)],
                  [(d, '往来', [('1123', cp, -2000)]), (d, '借款', [('2241', None, -2000)]),
                   (d, '收到货款', [('1122', cp+'西分店', 10000)]),
                   (d, '收到东分店货款', [('1122', cp+'东分店', 10000)]),
                   (d, '未注明', [('1123', cp, -5000)]), (d, '费用', [('5602', None, -6000)]),
                   (d, '采购', [('1123', cp+'乙', -9000)])])
    log = io.StringIO()
    with contextlib.redirect_stdout(log):
        result = link(b, v)
    assert result.vid.tolist() == ['1','0','3','2','4','','5','','','6','6'], result
    assert result.index[result.link_method.eq('amount-ambiguous')].tolist() == [4, 6]
    assert log.getvalue().count('同额流水请看一眼') == 2 and all(s in log.getvalue() for s in ('甲用途','乙用途','东西','南北'))
    b, v = frames([(d,cp,'1号店货款',95),(d,cp,'2号店货款',95)],
                  [(d,'收到货款',[('1122',cp+'2号店',9500)])])
    assert link(b,v).vid.tolist() == ['', '0']


def normal():
    d = '2026-12-04'
    a, b = '模拟青石商行', '模拟木叶商行'
    bank, vs = frames([(d,a,'货款',12.34),(d,a,'货款',12.34),(d,a,'货款',-6.11),(d,b,'货款',-7),
                       (d,b,'货款',-8),(d,b,'房租',-100),(d,a,'配送费',-100),(d,a,'其他',0),
                       ('2026-11-09',a,'货款',10),('2026-12-09',b,'货款',20),('2026-12-10',a,'货款',10)],
                      [(d,'收款',[('1122',a,1234)]),(d,'合付',[('1123',a,-611),('5602',None,-1500)]),
                       (d,'配送费',[('5601',None,-10000)]),(d,'房租',[('5602',None,-10000)]),
                       (d,'收款',[('1122',a,2234)]),(d,'收款',[('1122',b,2000)])])
    bank = bank.iloc[::-1]
    log = io.StringIO()
    with contextlib.redirect_stdout(log):
        result = link(bank, vs)
    pd.testing.assert_frame_equal(result, old_link(bank, vs))
    assert not log.getvalue() and result.at[0,'vid'] == '0'


def compare_months():
    payments, jobs = [], []
    for month in range(1,13):
        for day in (1, 10, 20):
            d = f'2026-{month:02}-{day:02}'
            a, b = f'模拟青石{day}店', f'模拟木叶{day}店'
            payments.extend([(d,a,'货款',11.11),(d,b,'货款',24.56),(d,a,'货款',9.22),
                             (d,a,'房租',-800),(d,b,'水电费',-800),(d,b,'配送费',-8.01),(d,b,'配送费',-6)])
            jobs.extend([(d,'收到货款',[('1122',a,2033),('1122',b,2456)]),
                         (d,'水电费',[('5602',None,-80000)]),(d,'房租',[('5602',None,-80000)]),
                         (d,'配送费',[('5601',None,-1401)])])
    bank, vs = frames(payments, jobs)
    log = io.StringIO()
    with contextlib.redirect_stdout(log):
        result = link(bank, vs)
    pd.testing.assert_frame_equal(old_link(bank, vs), result)
    assert not log.getvalue() and result.vid.ne('').all()


def scale(months):
    payments, jobs = [], []
    for month in range(1, months+1):
        for j in range(100):
            date = f'2026-{month:02}-{1+j//4:02}'
            lines = []
            for k in range(30):
                cp = f'模拟门店{(j*30+k)%400:03}'
                n = 10000 + j*30 + k
                payments.append((date,cp,'货款',n/100))
                lines.append(('1122',cp,n))
            jobs.append((date,'收到货款',lines))
    bank, vs = frames(payments, jobs)
    t = time.perf_counter()
    result = link(bank, vs)
    elapsed = time.perf_counter() - t
    assert elapsed < 40, elapsed
    assert result.vid.tolist() == [str(i//30) for i in range(len(bank))]
    assert result.link_method.eq('name+amount').all()
    print(f'{months} 个月，{len(bank)} 笔流水，{len(jobs)} 张凭证，{elapsed:.3f} 秒')


if __name__ == '__main__':
    with tempfile.TemporaryDirectory(dir=ROOT) as tmp:
        tempfile.tempdir = tmp
        normal()
        compare_months()
        choices()
        scale(4)
        scale(12)
    print('OK')
