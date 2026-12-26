"""两份核对表的公共排版。把原始摘要和会计的回答当文字写入。"""
from math import ceil
from unicodedata import east_asian_width

from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


def fill(color):
    return PatternFill('solid', fgColor=color)


def note(ws, n, text, cols, height=32):
    ws.merge_cells(start_row=n, end_row=n, start_column=1, end_column=cols)
    cell = ws.cell(n, 1, text)
    cell.font = Font(name='微软雅黑', bold=True, color='154D50', size=11)
    cell.fill = fill('DDF3EE')
    cell.alignment = Alignment(vertical='center', wrap_text=True, indent=1)
    ws.row_dimensions[n].height = height


def table(ws, headers, widths, rows, *, start=1, money=(), inputs=(), freeze=1):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = ws.cell(start + 1, freeze + 1)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = f'{start}:{start}'
    for i, row in enumerate([headers, *rows], start):
        height = 2 if i == start else 1
        for j, (value, w) in enumerate(zip(row, widths), 1):
            cell = ws.cell(i, j, value)
            head = i == start
            if isinstance(value, str):
                cell.data_type = 's'
                length = sum(2 if east_asian_width(c) in 'FW' else 1 for c in value)
                height = max(height, ceil(length / max(4, w - 3)) + value.count('\n'))
            cell.font = Font(name='微软雅黑', size=10, bold=head, color='FFFFFF' if head else '203447')
            cell.alignment = Alignment(vertical='center', wrap_text=True, horizontal='center' if head else None)
            cell.fill = fill(('B06512' if head else 'FFF1C9') if j in inputs else
                             '185962' if head else 'EFF6F7' if i % 2 else 'FFFFFF')
            if not head and j in money:
                cell.number_format = '#,##0.00;[Red]-#,##0.00;0.00'
        ws.row_dimensions[i].height = min(400, height * 17 + 8)
    if rows:
        ws.auto_filter.ref = f'A{start}:{get_column_letter(len(headers))}{start+len(rows)}'
