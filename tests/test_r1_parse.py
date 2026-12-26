"""原表的列顺序、稀疏单元格、折行和坏文件隔离。"""
import contextlib
import io
import sys
from unittest.mock import Mock, patch
from openpyxl import Workbook
from openpyxl.utils.datetime import to_excel
from datetime import datetime
sys.dont_write_bytecode = True
from test_f1_bank import example, run, pd, table, SHOP, VENDOR


def xlsx(path, rows):
    book = Workbook()
    for row in rows:
        book.active.append(row)
    stream = io.BytesIO()
    book.save(stream)
    path.write_bytes(stream.getvalue())


def test_book():
    with example() as c:
        import parse
        folder = c.raw/'凭证序时账'
        path = folder/'样本_2026年12月.xlsx'
        head = [' 贷　方','凭证\n号',' 摘要 ','审核人','科目','借 方','日期','制单人']
        first = ['－',' 记-018　','　货款 ','审核',' 10029101 银行存款 ','１，２３４．５６',to_excel(datetime(2026,12,5)),' 样甲 ']
        second = ['1,234.56',None,'　货款',None,'1122 应收账款-09017-'+SHOP,'-']
        xlsx(path,[['标题']]*9+[head,first,second])
        log = io.StringIO()
        with contextlib.redirect_stdout(log):
            d = parse.parse_vouchers(path)
        assert d.date.dt.strftime('%Y-%m-%d').tolist() == ['2026-12-05']*2
        assert d.vid.tolist() == ['2026-12/记-018']*2 and d.iloc[1].aux_name == SHOP
        assert d.summary.tolist() == ['货款']*2 and d.iloc[0].maker == '样甲'
        assert d[['dr','cr']].values.tolist() == [[1234.56,0],[0,1234.56]]
        assert '!! ' not in log.getvalue()
        for col, value in [('借方','1,23,4'),('日期','坏日期'),('贷方','坏数字')]:
            bad = first.copy()
            bad[{'借方':5,'日期':6,'贷方':0}[col]] = value
            xlsx(folder/f'{col}错.xlsx', [['标题'],head,first,bad])
        xlsx(folder/'缺列.xlsx',[head[:5],first[:5]])
        xlsx(folder/'重名.xlsx',[head+['借方'],first+[45]])
        xlsx(folder/'错月_202610.xlsx',[head,first])
        with contextlib.redirect_stdout(log):
            parse.main()
        msgs = log.getvalue().splitlines()
        for col in ('日期','借方','贷方'):
            assert any(s.startswith('!! ') and f'{col}错.xlsx' in s and '第4行' in s and f'「{col}」列' in s for s in msgs), msgs
        for filename, why in [('缺列','缺少列'),('重名','重名列'),('错月','2026-10')]:
            assert any(s.startswith('!! ') and filename in s and why in s for s in msgs), msgs
        book = pd.read_csv(c.parsed/'vouchers.csv')
        assert len(book) == 5 and '2026-08' in book.month.values


def test_lists():
    with example() as c:
        import parse
        path = c.raw/'往来单位名单.xls'
        ns = 'urn:schemas-microsoft-com:office:spreadsheet'
        def xml(sheets):
            text = f'<Workbook xmlns="{ns}" xmlns:ss="{ns}">'
            for title, data in sheets.items():
                text += f'<Worksheet ss:Name="{title}"><Table>'
                for row in data:
                    text += '<Row>'
                    for x in row:
                        if x is None:
                            text += '<Cell/>'
                        elif isinstance(x,tuple):
                            text += f'<Cell ss:Index="{x[0]}"><Data>{x[1]}</Data></Cell>'
                        else:
                            text += f'<Cell><Data>{x}</Data></Cell>'
                    text += '</Row>'
                text += '</Table></Worksheet>'
            path.write_text(text+'</Workbook>',encoding='utf-8')
        xml({'流水':[['序号',None, (5,' 对方名称　'), None, '备注'],['1', (4, ' 账号 '), SHOP,None,' 款 ']]})
        assert parse.parse_xml_sheet(path)['流水'] == [['序号','','','','对方名称','','备注'],['1','','','账号',SHOP,'','款']]
        sheets = {
            '名单甲':[['　供应商 '],['名\n称','纳税人识别号','编 码','备注'],[' '+VENDOR,(3,'09042'),None]],
            '门店名单':[[' 序号 ','备注','税号','名　称','编 码'],[1,'　东门店 ',None,SHOP,'09017']],
            '其 他 名 称':[['编码','名称','备注'],['09099','模拟单位','']],
        }
        xml(sheets)
        log = io.StringIO()
        with contextlib.redirect_stdout(log):
            d = parse.parse_partners(path)
        assert d.values.tolist() == [['supplier','09042',VENDOR,'',''],['customer','09017',SHOP,'','东门店'],
                                     ['other','09099','模拟单位','','']]
        assert not log.getvalue()
        sheets['门店名单'][0][1] = '名称'
        xml(sheets)
        with contextlib.redirect_stdout(log):
            d = parse.parse_partners(path)
        assert d.kind.tolist() == ['supplier','other']
        assert '重名列 名称' in log.getvalue() and '缺少可识别的门店客户名单' in log.getvalue()
        xlsx(c.raw/'会计科目表.xlsx',[['标题'],['科目 名称','科目\n编码','方向'],[' 模拟科目　','09012','借']])
        assert parse.parse_accounts(c.raw/'会计科目表.xlsx').values.tolist() == [['09012','模拟科目']]
        path.write_bytes(b'broken')
        with contextlib.redirect_stdout(log):
            parse.main()
        assert '!! 往来单位名单.xls' in log.getvalue()
        assert pd.read_csv(c.parsed/'partners.csv').empty
        assert pd.read_csv(c.parsed/'accounts.csv',dtype=str).values.tolist() == [['09012','模拟科目']]


def test_pipe():
    with example():
        import parse
        def page(*lines):
            pg = Mock()
            pg.extract_text.return_value = '\n'.join(lines)
            return pg
        head = table('序号 记账日 起息日 业务类型 凭证 用途摘要 借方 贷方 余额 流水号 备注'.split())
        first = table([1,'261203','261203','普通','','编号/','','100','500100','123','模拟'])
        second = table(['']*5+['北岸|到款']+['']*3+['456','门店/样本支行'])
        p1 = page('承前页余额 500000',head,first)
        for extra in (second,'||||||北岸|到款||||456|门店/样本支行|'):
            log = io.StringIO()
            issues = []
            with patch.object(parse,'PdfReader',return_value=Mock(pages=[p1,page(extra)])), contextlib.redirect_stdout(log):
                r = parse.parse_boc_pdf('样本流水.pdf',issues).iloc[0]
            if extra == second:
                assert r.purpose == '北岸|到款' and r.cp_name == '模拟门店' and r.ref == '123456'
                assert (r.page,r.page_end) == (1,2)
                assert '!! ' not in log.getvalue() and not issues
            else:
                assert r.cp_name == '模拟' and r.ref == '123' and len(issues) == 1
                assert all(x in log.getvalue() for x in ['!! 样本流水.pdf','第2页',extra])


if __name__ == '__main__':
    run(globals())
