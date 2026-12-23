"""Excel outline with summary rows above their detail, grouped by root status."""
from collections import defaultdict
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def add_outline(book, report, text_cell, inn):
    ws = book.create_sheet('Статусы', 0)
    book.active = 0
    ws.sheet_properties.outlinePr.summaryBelow = False
    ws.sheet_properties.outlinePr.showOutlineSymbols = True
    ws.sheet_view.showOutlineSymbols = True
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    ws.freeze_panes = 'B2'
    ws.sheet_properties.tabColor = '28567D'
    for i, width in enumerate((38, 55, 39, 19, 16, 33, 24), 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.append(['Статус', 'CIS', 'Наименование владельца', 'ИНН владельца',
               'Тип', 'Родительская упаковка', 'Совпадает с ИНН'])
    ws.row_dimensions[1].height = 30
    for cell in ws[1]:
        cell.font = Font(name='Calibri',size=11,bold=True,color='FFFFFF')
        cell.fill = PatternFill('solid',fgColor='386A96')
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
    row = 1
    max_level = 0
    def emit(values, level, kind, status=None):
        nonlocal row, max_level
        row += 1
        depth = min(7, level)
        max_level = max(max_level, depth)
        dim = ws.row_dimensions[row]
        dim.outlineLevel = depth
        dim.height = (23,20,17)[kind]
        fill = ('BFD9F3','E0EFFC','FFFFFF')[kind]
        for col, value in enumerate(values,1):
            cell = ws.cell(row,col)
            text_cell(cell,value)
            bg = fill
            fg = '163E63' if kind!=2 else '21364B'
            if col == 1 and status not in ('INTRODUCED','IN_CIRCULATION','FORMED'):
                if status in ('RETIRED','WRITTEN_OFF','WITHDRAWN','CANCELLED','DISAGGREGATION'):
                    bg,fg = 'FCE0DD','912B24'
                else:
                    bg,fg = 'FFEDBE','744808'
            if col == 7 and value == 'Нет':
                bg,fg = 'FCE0DD','912B24'
            cell.font = Font(name='Calibri',size=11,bold=kind!=2,color=fg)
            cell.fill = PatternFill('solid',fgColor=bg)
            cell.border = line
            cell.alignment = Alignment(vertical='center', indent=level if col==1 else 0)

    def visit(item, level, parent=None):
        package = 'sscc' in item
        code = item['sscc'] if package else item['km']
        owner = str(item['owner_inn'] or '')
        match = 'Неизвестно'
        if inn and owner.isascii() and owner.isdigit() and len(owner) in (10,12):
            match = 'Да' if inn == owner else 'Нет'
        emit([item['status_ru'],code,item['owner_name'],owner,'КИТУ' if package else 'КИЗ',
              parent if package else item['parent_sscc'],match],level,1 if package else 2,item['status'])
        if package:
            for child in children[code]:
                visit(child,level+1,code)

    for name, items in groups.items():
        emit([name,'','','','','',''],0,0,items[0]['status'])
        for item in items:
            visit(item,1)
    ws.sheet_format.outlineLevelRow = max_level
    ws.print_title_rows = '1:1'
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
