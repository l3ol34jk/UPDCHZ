"""Excel outline with summary rows above their detail, grouped by root status."""
from collections import defaultdict
from functools import lru_cache
import textwrap
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def tone(status):
    if status in ('INTRODUCED','IN_CIRCULATION','FORMED'):
        return 'ok'
    if status in ('RETIRED','WRITTEN_OFF','WITHDRAWN','CANCELLED','DISAGGREGATION','DISAGGREGATED','BLOCKED','NOT_FOUND'):
        return 'bad'
    return 'warn'


def add_outline(book, report, text_cell, inn, sheet_name='Статусы', caption=''):
    ws = book.create_sheet(sheet_name)
    book.active = 0
    ws.sheet_properties.outlinePr.summaryBelow = False
    ws.sheet_properties.outlinePr.showOutlineSymbols = True
    ws.sheet_view.showOutlineSymbols = True
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    ws.freeze_panes = 'B2'
    ws.sheet_properties.tabColor = '006235'
    for i, width in enumerate((34, 54, 22, 61, 43), 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = 'B3'
    ws.merge_cells('A1:E1')
    ws['A1'] = 'Проверка КМ   •   ' + (caption + '   •   ' if caption else '') + str(getattr(report,'checked_at','ГИС МТ'))
    ws['A1'].data_type = 's'
    ws.row_dimensions[1].height = 23
    ws['A1'].font = Font(name='Calibri',size=13,bold=True,color='10492C')
    ws.append(['Статус','CIS','Артикул КМ','Наименование товара','Наименование владельца'])
    ws.row_dimensions[2].height = 30
    for cell in ws[2]:
        cell.font = Font(name='Calibri',size=11,bold=True,color='FFFFFF')
        cell.fill = PatternFill('solid',fgColor='00572B')
        cell.alignment = Alignment(vertical='center',indent=1)

    packages = {p['sscc']:p for p in report.packages}
    children = defaultdict(list)
    groups = defaultdict(list)
    for code, item in packages.items():
        path = item['path']
        parent = path[-2] if len(path)>1 else None
        if parent in packages and len(packages[parent]['path']) < len(path):
            children[parent].append(item)
        else:
            groups[item['status_ru']].append(item)
    for item in report.marks:
        parent = item['parent_sscc']
        if item['path'] and parent in packages:
            children[parent].append(item)
        else:
            groups[item['status_ru']].append(item)

    line = Border(bottom=Side(style='thin',color='CFDCE8'))
    row = 2
    max_level = 0
    @lru_cache(maxsize=128)
    def style(bg,fg,bold,depth,col):
        return (PatternFill('solid',fgColor=bg),
                Font(name='Calibri',size=11,bold=bold,color=fg),
                Alignment(vertical='center',indent=depth if col==1 else 0,
                          wrap_text=col in (1,4,5),shrink_to_fit=col==2))
    def emit(values, level, kind, status=None, owner_mismatch=False):
        nonlocal row, max_level
        row += 1
        depth = min(7, level)
        max_level = max(max_level, depth)
        dim = ws.row_dimensions[row]
        dim.outlineLevel = depth
        dim.height = (23,20,17)[kind]
        fill = ('CFEACB','E3F3DF','F5FAF3' if row%2 else 'FFFFFF')[kind]
        disposition=tone(status)
        for col, value in enumerate(values,1):
            cell = ws.cell(row,col)
            text_cell(cell,value)
            bg = fill
            fg = '10492C' if kind!=2 else '21364B'
            if disposition != 'ok':
                if disposition == 'bad':
                    bg,fg = 'FCE0DD','912B24'
                else:
                    bg,fg = 'FFEDBE','744808'
            if col == 4 and value == 'Не найдено':
                bg,fg = 'FFEDBE','744808'
            if col == 5 and kind and inn and owner_mismatch:
                bg,fg = 'FCE0DD','912B24'
            cell.fill,cell.font,cell.alignment=style(bg,fg,kind!=2 or col==3,min(level,7) if col==1 else 0,col)
            cell.border = line
            if value and col in (1,4,5):
                lines = textwrap.wrap(str(value),width={1:max(10,26-level*3),4:48,5:33}[col])
                dim.height = min(405,max(dim.height,17*len(lines)+4))

    def visit(item, level, parent=None):
        package = 'sscc' in item
        code = item['sscc'] if package else item['km']
        owner = str(item['owner_inn'] or '')
        mismatch = owner.isascii() and owner.isdigit() and len(owner) in (10,12) and inn != owner
        gtin = code[2:16]
        article = gtin[1:] if gtin.startswith('0') else gtin
        emit([item['status_ru'],code,None if package else article,
              None if package else item.get('product') or 'Не найдено',item['owner_name']],
             level,1 if package else 2,item['status'],mismatch)
        if package:
            for child in children[code]:
                visit(child,level+1,code)

    for name, items in groups.items():
        emit([name,'','','',''],0,0,items[0]['status'])
        ws.merge_cells(start_row=row,end_row=row,start_column=1,end_column=5)
        for item in items:
            visit(item,1)
    ws.sheet_format.outlineLevelRow = max_level
    ws.print_title_rows = '1:2'
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
