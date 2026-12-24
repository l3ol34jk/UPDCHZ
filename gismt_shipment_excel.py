"""One filterable row per KIZ and confirmed outgoing UPD."""
from datetime import date
import re
from textwrap import wrap

from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

from gismt_outline import tone

TITLE = 'UPDCHZ 2.1   /   Проверка КМ'
HEADERS = ('КИЗ', 'Артикул', 'Наименование товара', 'Статус КМ',
           'Текущий владелец', '№ УПД от нас', 'Дата УПД', 'Кому отгрузили')
WIDTHS = (43, 19, 40, 23, 31, 26, 17, 31)


def mismatch(owner, buyer):
    return bool(re.fullmatch(r'[0-9]{10}(?:[0-9]{2})?', owner)
                and re.fullmatch(r'[0-9]{10}(?:[0-9]{2})?', buyer)
                and owner != buyer)


def add_shipments(book, report, text_cell):
    sheet = book.create_sheet('Проверка КМ')
    sheet.sheet_view.showGridLines = False
    sheet.sheet_view.zoomScale = 80
    sheet.sheet_properties.tabColor = '006235'
    sheet.freeze_panes = 'B3'
    sheet.print_title_rows = '1:2'
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = 'landscape'
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    line = Side(style='thin', color='D6E1E9')
    amber = Side(style='medium', color='E89D00')
    for start, end, value, bg, fg in [(1, 5, TITLE, '092B53', 'FFFFFF'),
                                       (6, 8, 'Наша отгрузка по УПД', 'FFDC28', '211C0C')]:
        sheet.merge_cells(start_row=1, end_row=1, start_column=start, end_column=end)
        c = sheet.cell(1, start, value)
        c.font = Font(name='Calibri', bold=True, size=16, color=fg)
        c.fill = PatternFill('solid', fgColor=bg)
        c.alignment = Alignment(vertical='center', indent=1)
    sheet.row_dimensions[1].height = 32
    sheet.row_dimensions[2].height = 33
    for i, label in enumerate(HEADERS, 1):
        sheet.column_dimensions[get_column_letter(i)].width = WIDTHS[i-1]
        c = sheet.cell(2, i, label)
        c.font = Font(name='Calibri', bold=True, size=11, color='FFFFFF' if i < 6 else '3A2D04')
        c.fill = PatternFill('solid', fgColor='12395F' if i < 6 else 'FFF0AC')
        c.alignment = Alignment(vertical='center', indent=1, wrap_text=True)

    row = 2

    def write(values, *, different=False, warning=False, package=False, state=None):
        nonlocal row
        row += 1
        height = 22
        for i, value in enumerate(values, 1):
            cell = sheet.cell(row, i)
            if isinstance(value, date):
                cell.value = value
                cell.number_format = 'dd.mm.yyyy'
            else:
                text_cell(cell, value)
            bg = ('FFFFFF' if row % 2 else 'EAF4FD') if i < 6 else ('FFFBEA' if row % 2 else 'FFF6D6')
            fg = '192F43'
            cell.border = Border(bottom=line, right=line)
            if package:
                bg = 'CFDEEC'
            if i == 4:
                fg = {'ok':'087338', 'warn':'996000', 'bad':'B42223'}[tone(state)]
            if i == 6 and warning:
                fg, bg = '894100', 'FFE6A5'
            if different and i in (5, 8):
                cell.border = Border(left=amber, right=amber, top=amber, bottom=amber)
                bg = 'FFF2CF'
            cell.fill = PatternFill('solid', fgColor=bg)
            cell.font = Font(name='Calibri', size=11, bold=package or i in (4, 6), color=fg)
            cell.alignment = Alignment(vertical='center', wrap_text=True, indent=1)
            lines = sum(max(1, len(wrap(line_text, max(10, WIDTHS[i-1]-6))))
                        for line_text in str(value or '').splitlines())
            height = min(405, max(height, 16 * lines + 6))
        sheet.row_dimensions[row].height = height

    for mark in report.marks:
        code = mark['km']
        gtin = code[2:16]
        owner = str(mark.get('owner_inn') or '')
        status = mark.get('status_ru') or 'Не подтверждён'
        prefix = (code, gtin.removeprefix('0'), mark.get('product'), '● ' + status,
                  mark.get('owner_name') or owner or '—')
        notes = mark.get('shipment_notes', [])
        for shipment in mark.get('shipments') or [None]:
            if shipment:
                number = shipment.number
                if shipment.correction:
                    number += ' (испр. ' + shipment.correction + ')'
                if notes:
                    number += '\n' + ', '.join(notes)
                write((*prefix, number, date.fromisoformat(shipment.date),
                       shipment.buyer or shipment.inn),
                      different=mismatch(owner, shipment.inn), warning=bool(notes),
                      state=mark['status'])
            else:
                write((*prefix, ', '.join(notes) or 'Не найден', None, None),
                      warning=True, state=mark['status'])
    sheet.auto_filter.ref = f'A2:H{max(2, sheet.max_row)}'
    # Keep package counts, their current paths and re-import available, outside the filter.
    if report.packages:
        row += 1
        write(('Транспортные упаковки', '', 'Вложенность на момент проверки',
               'Статус', 'Текущий владелец', '', '', ''), package=True)
        for pack in report.packages:
            write((pack['sscc'], '', ' → '.join(pack['path']), pack['status_ru'],
                   pack.get('owner_name') or pack.get('owner_inn'), '', '', ''),
                  package=True, state=pack.get('status'))
