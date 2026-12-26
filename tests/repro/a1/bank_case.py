"""给中行复现脚本共用。直接运行本文件会检查正常的跨页续行、收支和余额。"""
import sys
sys.dont_write_bytecode = True
import contextlib
import io
import shutil
import tempfile
from pathlib import Path
from xml.sax.saxutils import escape

HERE = Path(__file__).resolve()
# 测试也会把本文件复制到临时目录的 repro/ 下运行。
BASE = HERE.parents[3] if HERE.parts[-4:-1] == ("tests", "repro", "a1") else HERE.parents[1]
DATA = BASE / "test_data"
DATA.mkdir(exist_ok=True)
tempfile.tempdir = str(DATA)
import pandas as pd
import pymupdf


def tx(day, cp, amount, purpose, kind="小额普通", **options):
    return dict(day=str(day), cp=cp, amount=amount, purpose=purpose, kind=kind, **options)


def table(cells):
    # 依次是序号、两个日期、业务、凭证、摘要、借贷余额、流水号、备注
    widths = [4, 6, 6, 6, 4, 27, 12, 12, 13, 20, 32]
    return "|" + "|".join(str(x).ljust(w) for x, w in zip(cells, widths)) + "|"


def statement(path, rows, opening=500000, start=None):
    """写出文字 PDF。金额以公司账户为准，收入为正，支出为负。"""
    bal = opening
    start = start or rows[0]["day"][:4] + "01"
    pages = [[f"起始日期 20{start}  机构/柜员/流水  承前页余额 {opening:,.2f}"]]
    for i, r in enumerate(rows, 1):
        a, day, cp = r["amount"], r["day"], r["cp"]
        bal = round(bal + a, 2)
        ref = r.get("ref", f"20001/1700001/{day}{i:03}")
        memo = r.get("memo", f"NO{i:06}/" + r["purpose"])
        note = cp + "/模拟银行东城支行" if cp else ""
        cells = [i, day, day, r["kind"], "", memo, f"{-a:,.2f}" if a < 0 else "",
                 f"{a:,.2f}" if a > 0 else "", f"{bal:,.2f}", ref, note]
        if r.get("wrap"):
            cells[5], cells[10] = memo[:10], note[:6]
        line = table(cells)
        if r.get("empty_end"):
            assert not note
            line = line[:-33] + "|"
        pages[-1].append(line)
        if r.get("wrap"):
            extra = [""] * 11
            extra[5], extra[10] = memo[10:], note[6:]
            pages.append([table(extra)])
    with pymupdf.open() as doc:
        for text in pages:
            page = doc.new_page(width=2300, height=800)
            page.insert_text((20, 25), "\n".join(text), fontname="china-s", fontsize=9)
        doc.save(str(path))
    return bal


def entries(day, number, summary, *postings):
    """每个分录传 (科目, 借方金额, 贷方金额)。"""
    return [[day, number, summary, account, dr, cr, "虚构制单人"] for account, dr, cr in postings]


BOC = "10029101 银行存款-中国银行"
MT = "三快示例平台有限公司"


class Case:
    def __init__(self, root):
        self.root = root
        self.raw, self.parsed, self.out = root/"data"/"raw", root/"data"/"parsed", root/"out"
        self.mt = self.raw/"batch2"/"美团平台"
        self.files = self.raw/"收到的"/"样本"
        for p in (self.raw/"银行流水", self.raw/"凭证序时账", self.raw/"yiqi_template",
                  self.mt, self.parsed, self.out, self.files):
            p.mkdir(parents=True)
        pd.DataFrame([["收到的/样本", "2026-12"]], columns=["目录", "月份"]).to_csv(
            self.raw/"批次月份.csv", index=False)
        pd.DataFrame([["10029101", "银行存款-中国银行"]], columns=["编码","名称"]).to_excel(
            self.raw/"会计科目表.xlsx", index=False)
        self.vouchers(entries("2026-08-31", "记-001", "结转", ("5001 收入", 100, 0),
                              ("3103 本年利润", 0, 100)), "202608")
        self.partners()
        self.orders([("2026-08-10 08:00:00", "模拟店", "模拟日用品有限公司", 65)])

    def bank(self, yyyymm, rows, **kwargs):
        return statement(self.raw/"银行流水"/f"示例公户-{yyyymm}.pdf", rows, **kwargs)

    def partners(self, customers=(), suppliers=()):
        xml = ['<?xml version="1.0" encoding="utf-8"?>',
               '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" '
               'xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">']
        for title, values in [("门店公司名称", customers), ("供应商名称", suppliers), ("其他名称", ["晴桥示例单位"])]:
            xml.append(f'<Worksheet ss:Name="{title}"><Table><Row/><Row/>')
            for i, name in enumerate(values, 1):
                xml.append("<Row>" + "".join(f'<Cell><Data ss:Type="String">{escape(x)}</Data></Cell>'
                           for x in [f"{9000+i:05}", name, "", ""]) + "</Row>")
            xml.append("</Table></Worksheet>")
        xml.append("</Workbook>")
        (self.raw/"往来单位名单.xls").write_text("".join(xml), encoding="utf-8")

    def vouchers(self, rows, yyyymm):
        pd.DataFrame(rows, columns="日期 凭证号 摘要 科目 借方 贷方 制单人".split()).to_excel(
            self.raw/"凭证序时账"/f"凭证序时簿_{yyyymm[:4]}年{yyyymm[4:]}月.xlsx", startrow=3, index=False)

    def template(self, rows):
        from yiqi_export import COLS
        pd.DataFrame(rows, columns=COLS).to_excel(self.raw/"yiqi_template"/"导入模版-示例.xlsx", index=False)

    def orders(self, orders):
        data = [[str(1000+i), date, shop, co, "企业网银", str(900+i), 1, amount, str(500+i)]
                for i, (date, shop, co, amount) in enumerate(orders)]
        pd.DataFrame(data, columns="订单编号 付款时间 店铺 公司名称 支付方式 商品ID 规格ID 订单实付 交易单号".split()).to_excel(
            self.mt/"美团平台订单明细.xlsx", index=False)
        pd.DataFrame([(s, c) for _, s, c, _ in orders], columns=["店铺", "公司名称"]).to_excel(
            self.mt/"美团平台对应公司名称表.xlsx", index=False)

    def run(self, month="2026-12", names=False):
        # 逐步运行月流程中关系到中行结果的原有入口。社保只读表，报销用预填的识别结果。
        import common, parse, link, new_partners, social, expense_vouchers, yiqi_export, new_names
        common._tax.clear()
        logs = io.StringIO()
        old = sys.argv
        try:
            with contextlib.redirect_stdout(logs):
                parse.main()
                new_partners.main()
                link.main()
                sys.argv = ["social.py", month, "--no-vision"]
                social.main()
                sys.argv = ["expense_vouchers.py", month]
                expense_vouchers.main()
                sys.argv = ["yiqi_export.py", "make", month]
                yiqi_export.main()
                if names:
                    import stockin, sales
                    sys.argv = ["stockin.py", month]
                    stockin.main()
                    sys.argv = ["sales.py", month]
                    sales.main()
                    sys.argv = ["new_names.py", month]
                    new_names.main()
        finally:
            self.log = logs.getvalue()
            sys.argv = old
        self.book = pd.read_excel(self.out/f"亿企导入_{month}.xlsx", keep_default_na=False)
        self.ask = pd.read_excel(self.out/f"亿企导入_待确认_{month}.xlsx", keep_default_na=False)
        self.labels = pd.read_csv(self.parsed/"bank_labeled.csv", keep_default_na=False)
        return self

    def show(self):
        print("实际 / 亿企导入")
        print(self.book.iloc[:, :6].to_string(index=False))
        print("待确认行号", self.ask["导入文件行号"].tolist())
        for line in self.log.splitlines():
            if "balance breaks" in line:
                print(line.replace(" rows ", " 读取行数 ").replace(" balance breaks ", " 余额不连续处数 "))


@contextlib.contextmanager
def example():
    # 所有输入、输出、临时文件和副本都在 test_data 下。原目录里的代码不写入缓存。
    with tempfile.TemporaryDirectory(dir=DATA) as path:
        root = Path(path)
        # 只有这两个模块用自身文件的位置决定读写目录，其余模块直接调用原文件。
        (root/"src").mkdir()
        for name in ("common.py", "parse.py"):
            shutil.copyfile(BASE/"src"/name, root/"src"/name)
        sys.path[:0] = [str(root/"src"), str(BASE/"src")]
        try:
            yield Case(root)
        finally:
            del sys.path[:2]
            tempfile.tempdir = str(DATA)


if __name__ == "__main__":
    with example() as c:
        company = "虚构向晴日用百货有限公司"
        c.bank("202612", [tx(261202, company, 1234.56, "门店货款", wrap=True),
                          tx(261203, "", -2.5, "手续费", "收费")])
        c.run()
        print("预期 / 实际　跨页续行后户名完整，收入 1234.56、手续费 2.50，余额 501232.06")
        c.show()
        assert c.labels.purpose.tolist() == ["门店货款", "手续费"]
        assert c.book["对方户名"].tolist() == [company, ""]
        assert c.book["余额"].tolist() == [501234.56, 501232.06]
