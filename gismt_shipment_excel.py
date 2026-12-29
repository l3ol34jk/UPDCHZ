"""One filterable row per KIZ and confirmed outgoing UPD."""
from datetime import date
import re
from textwrap import wrap
from functools import lru_cache

from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter, quote_sheetname
from openpyxl.worksheet.hyperlink import Hyperlink
from report_names import shipment_groups, shipment_key

from gismt_outline import tone

TITLE = 'UPDCHZ 2.8   /   Проверка КМ'
HEADERS = ('КИЗ', 'Артикул', 'Наименование товара', 'Статус КМ',
           'Текущий владелец', '№ УПД от нас', 'Дата УПД', 'Кому отгрузили')
WIDTHS = (43, 19, 40, 23, 31, 26, 17, 31)


def mismatch(owner, buyer):
    return bool(re.fullmatch(r'[0-9]{10}(?:[0-9]{2})?', owner)
                and re.fullmatch(r'[0-9]{10}(?:[0-9]{2})?', buyer)
                and owner != buyer)


SUMMARY = 'Проверка КМ'
MISSING = 'Без УПД'


def tab_name(number, used):
    name = re.sub(r'[\[\]:*?/\\\x00-\x1f]', '_', number).strip(" '") or 'УПД'
    n = 1
    while True:
        suffix = '' if n == 1 else f' ({n})'
        base = name.encode('utf-16le')[:2*(31-len(suffix))].decode('utf-16le',errors='ignore')
        title = base.rstrip(" '") + suffix
        if title.casefold() not in used:
            used.add(title.casefold())
            return title
        n += 1


def link(cell, title):
    cell.hyperlink = Hyperlink(ref=cell.coordinate, location=quote_sheetname(title) + '!A1')


def add_shipments(book, report, text_cell):
    groups = shipment_groups(report)
    used = {SUMMARY.casefold(), MISSING.casefold(), 'history', 'статусы', 'киту'}
    titles = {key:tab_name(ship.number,used) for key,ship in groups.items()}
    titles[None] = MISSING if groups else 'Статусы'
    detail = {key:[] for key in titles}
    for mark in report.marks:
        for ship in mark.get('shipments') or [None]:
            key = shipment_key(ship) if ship else None
            detail[key].append((mark,ship,titles[key]))
    nonempty=[key for key,records in detail.items() if records]
    if not nonempty:
        nonempty=[None]
    # No summary duplicating every mark. Package data still exists exactly once.
    for key in nonempty:
        packages=report.packages if len(nonempty)==1 else ()
        render(book.create_sheet(titles[key]),detail[key],text_cell,packages)
    if len(nonempty)>1 and report.packages:
        render(book.create_sheet('КИТУ'),[],text_cell,report.packages)


def render(sheet, records, text_cell, packages, caption=None, show_paths=False):
    heading = TITLE
    caption = caption or f'{sheet.title}   ·   КИЗ: {len(records)}'
    sheet.sheet_view.showGridLines = False
    sheet.sheet_view.zoomScale = 80
    sheet.sheet_properties.tabColor = 'E89D00' if sheet.title == MISSING else '235883'
    sheet.freeze_panes = 'B3'
    sheet.print_title_rows = '1:2'
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = 'landscape'
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    line = Side(style='thin', color='D6E1E9')
    amber = Side(style='medium', color='E89D00')
    for start, end, value, bg, fg in [(1, 5, heading, '092B53', 'FFFFFF'),
                                       (6, 8, caption, 'FFDC28', '211C0C')]:
        sheet.merge_cells(start_row=1, end_row=1, start_column=start, end_column=end)
        c = sheet.cell(1, start, value)
        c.font = Font(name='Calibri', bold=True, size=16, color=fg)
        c.fill = PatternFill('solid', fgColor=bg)
        c.alignment = Alignment(vertical='center', indent=1)
    sheet.row_dimensions[1].height = 32
    sheet.row_dimensions[2].height = 33
    widths=WIDTHS+((38,) if show_paths else ())
    headers=HEADERS+(('Вложенность КИТУ',) if show_paths else ())
    for i, label in enumerate(headers, 1):
        sheet.column_dimensions[get_column_letter(i)].width = widths[i-1]
        c = sheet.cell(2, i, label)
        c.font = Font(name='Calibri', bold=True, size=11, color='FFFFFF' if i < 6 else '3A2D04')
        c.fill = PatternFill('solid', fgColor='12395F' if i < 6 else 'FFF0AC')
        c.alignment = Alignment(vertical='center', indent=1, wrap_text=True)

    row = 2
    normal_border=Border(bottom=line,right=line)
    mismatch_border=Border(left=amber,right=amber,top=amber,bottom=amber)
    alignment=Alignment(vertical='center',wrap_text=True,indent=1)
    @lru_cache(maxsize=64)
    def styles(bg,fg,bold):
        return PatternFill('solid',fgColor=bg),Font(name='Calibri',size=11,bold=bold,color=fg)

    def write(values, *, different=False, warning=False, package=False, state=None, missing=False):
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
            cell.border = normal_border
            if package:
                bg = 'CFDEEC'
            if i == 4:
                fg = {'ok':'087338', 'warn':'996000', 'bad':'B42223'}[tone(state)]
            if i == 6 and missing and not warning:
                fg, bg = '536779', 'F3F4F6'
            if i == 6 and warning:
                fg, bg = '894100', 'FFE6A5'
            if different and i in (5, 8):
                cell.border = mismatch_border
                bg = 'FFF2CF'
            cell.fill,cell.font=styles(bg,fg,package or i in (4,6))
            cell.alignment=alignment
            lines = sum(max(1, len(wrap(line_text, max(10, widths[i-1]-6))))
                        for line_text in str(value or '').splitlines())
            height = min(405, max(height, 16 * lines + 6))
        sheet.row_dimensions[row].height = height

    for mark, shipment, target in records:
        code = mark['km']
        gtin = code[2:16]
        owner = str(mark.get('owner_inn') or '')
        status = mark.get('status_ru') or 'Не подтверждён'
        prefix = (code, gtin.removeprefix('0'), mark.get('product'), '● ' + status,
                  mark.get('owner_name') or owner or '—')
        notes = mark.get('shipment_notes', [])
        if shipment:
            number = shipment.number
            if shipment.correction:
                number += ' (испр. ' + shipment.correction + ')'
            if notes:
                number += '\nТребуется уточнение'
            write((*prefix, number, date.fromisoformat(shipment.date),
                   shipment.buyer or shipment.inn, *([' → '.join(mark['path'])] if show_paths else [])),
                  different=mismatch(owner, shipment.inn), warning=bool(notes),
                  state=mark['status'])
        else:
            write((*prefix, 'Требуется уточнение' if notes else 'Сведения об отгрузках отсутствуют', None, None, *([' → '.join(mark['path'])] if show_paths else [])),
                  warning=bool(notes), missing=True, state=mark['status'])
    sheet.auto_filter.ref = f'A2:{get_column_letter(len(headers))}{max(2, sheet.max_row)}'
    # Keep package counts, their current paths and re-import available, outside the filter.
    if packages:
        row += 1
        write(('Транспортные упаковки', '', 'Вложенность на момент проверки',
               'Статус', 'Текущий владелец', '', '', ''), package=True)
        for pack in packages:
            write((pack['sscc'], '', ' → '.join(pack['path']), pack['status_ru'],
                   pack.get('owner_name') or pack.get('owner_inn'), '', '', ''),
                  package=True, state=pack.get('status'))
