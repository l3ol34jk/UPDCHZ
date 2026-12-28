"""Offline comparison of two inventories. No credentials, network or file mutations."""
from collections import Counter
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path
import re
from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from gismt_bridge import normalize_code

LIMIT = 500_000
_SPLIT = re.compile(r'[\r\n\t ]+')
_HEADERS = {'киз','киту','ки','км','cis','sscc','иденттранспупак','иденттрансу пак','иденттрансупак',
            'код','коды маркировки','код маркировки','код идентификации','код транспортной упаковки',
            'marking code','data matrix','datamatrix','код ки','киз / киту','киз/киту'}
_LONG_NUM = 10**14


def _candidate(raw):
    return raw.startswith(('01','00','(00)','(01)',']d2',']C1')) or (
        len(raw)==18 and raw.isascii() and raw.isdigit())


@dataclass
class Inventory:
    codes: dict = field(default_factory=dict)  # canonical code -> source occurrence counts
    total: int = 0
    removed: int = 0
    invalid: int = 0
    problems: list = field(default_factory=list)
    sources: set = field(default_factory=set)

    def problem(self, source, row, reason):
        self.invalid += 1
        if len(self.problems)<50:
            self.problems.append((source, row, reason))

    def add(self, value, source, row=0, strict=True):
        self.sources.add(source)
        if isinstance(value, (int,float)) and not isinstance(value,bool) and abs(value)>=_LONG_NUM:
            self.problem(source,row,'Длинное число Excel: исходный код нужен в текстовом формате')
            return
        if not isinstance(value,str):
            return
        for raw in _SPLIT.split(value.strip()):
            if not raw or raw.casefold() in _HEADERS or (not strict and not _candidate(raw)):
                continue
            try:
                code, removed = normalize_code(raw)
                if code.startswith('00') and not re.fullmatch(r'[0-9]{20}[0-9\x1d]*',code):
                    raise ValueError('Недопустимый формат транспортной упаковки.')
            except ValueError as exc:
                self.problem(source,row,str(exc))
                continue
            if self.total>=LIMIT:
                raise ValueError('Более 500 000 записей в одном списке. Разделите массив.')
            self.codes.setdefault(code,Counter())[source] += 1
            self.total += 1
            self.removed += int(removed)

    def merge(self, other):
        if self.total+other.total>LIMIT:
            raise ValueError('Более 500 000 записей в одном списке. Разделите массив.')
        for code, origins in other.codes.items():
            self.codes.setdefault(code,Counter()).update(origins)
        self.total += other.total
        self.removed += other.removed
        self.invalid += other.invalid
        self.problems.extend(other.problems[:max(0,50-len(self.problems))])
        self.sources.update(other.sources)

    @property
    def repeats(self):
        return self.total-len(self.codes)

    def type_counts(self):
        kiz=sum(c.startswith('01') for c in self.codes)
        return kiz,len(self.codes)-kiz


def from_text(text, source='Буфер обмена'):
    result=Inventory()
    for i,line in enumerate(re.split(r'\r\n|\r|\n',text),1):
        result.add(line,source,i)
    return result


def sheet_names(path):
    path=Path(path)
    if path.suffix.lower()=='.txt':
        return [None]
    if path.suffix.lower()=='.xls':
        import xlrd
        book=xlrd.open_workbook(str(path),on_demand=True)
        try:
            return [s for s in book.sheet_names() if not s.startswith('Проверка дублей')]
        finally:
            book.release_resources()
    if path.suffix.lower() not in ('.xlsx','.xlsm'):
        raise ValueError('Выберите Excel или TXT.')
    book=load_workbook(path,read_only=True,data_only=True)
    try:
        return [s for s in book.sheetnames if not s.startswith('Проверка дублей')]
    finally:
        book.close()


def _rows(result, rows, source):
    # Use the recognized code columns in UPD and UPDCHZ reports. For arbitrary
    # layouts, scan cells for identifier-shaped values, never product names/GTIN.
    columns=None
    for i,row in enumerate(rows,1):
        if not row:
            continue
        if i<=12:
            header=[j for j,v in enumerate(row) if isinstance(v,str) and v.strip().casefold() in _HEADERS]
            if header:
                columns=header
                continue
        if columns is None:
            values=row
        else:
            values=(row[j] for j in columns if j<len(row))
        for value in values:
            # even in code columns there may be grouping/header rows, so ignore
            # text labels, but do count malformed code-like strings and numbers.
            result.add(value,source,i,strict=False)


def load_files(selection):
    """selection: file -> selected worksheet names (None for TXT)."""
    result=Inventory()
    from gismt_batch import cells
    for name,sheets in selection.items():
        path=Path(name)
        try:
            if path.suffix.lower()=='.txt':
                for text in cells(path):
                    result.merge(from_text(text,path.name))
            elif path.suffix.lower()=='.xls':
                import xlrd
                book=xlrd.open_workbook(str(path),on_demand=True)
                try:
                    for s in sheets:
                        sheet=book.sheet_by_name(s)
                        _rows(result,(sheet.row_values(i) for i in range(sheet.nrows)),f'{path.name} / {s}')
                finally:
                    book.release_resources()
            else:
                book=load_workbook(path,read_only=True,data_only=True)
                try:
                    for s in sheets:
                        sheet=book[s]
                        sheet.reset_dimensions()
                        _rows(result,sheet.values,f'{path.name} / {s}')
                finally:
                    book.close()
        except Exception as exc:
            raise ValueError(f'{path.name}: {exc}') from None
    return result


@dataclass
class Comparison:
    left: Inventory
    right: Inventory
    common: int
    left_only: int
    right_only: int
    kiz: tuple
    kitu: tuple

    def rows(self):
        left,right=self.left.codes,self.right.codes
        for code,a in left.items():
            b=right.get(code)
            yield ('Совпадает' if b else 'Только в УПД',code,a,b or {})
        for code,b in right.items():
            if code not in left:
                yield ('Только по факту',code,{},b)


def compare(left,right):
    # One pass over dictionaries, no pairwise search or repeated sorting.
    counts={'01':[0,0,0],'00':[0,0,0]}
    for code in left.codes:
        counts[code[:2]][0 if code in right.codes else 1]+=1
    for code in right.codes:
        if code not in left.codes:
            counts[code[:2]][2]+=1
    totals=[a+b for a,b in zip(counts['01'],counts['00'])]
    return Comparison(left,right,*totals,tuple(counts['01']),tuple(counts['00']))


def export_comparison(report,path):
    """Streaming Excel writer. Keep identifiers/filenames as explicit text."""
    book=Workbook(write_only=True)
    sheet=book.create_sheet('Сравнение КМ')
    sheet.freeze_panes='C4'
    sheet.sheet_view.showGridLines=False
    sheet.sheet_format.defaultRowHeight=24
    sheet.row_dimensions[1].height=36
    sheet.row_dimensions[2].height=34
    sheet.row_dimensions[3].height=30
    sheet.sheet_properties.tabColor='08733F'
    widths=(25,47,19,14,14,52,52,19)
    for i,width in enumerate(widths,1):
        sheet.column_dimensions[get_column_letter(i)].width=width
    @lru_cache(maxsize=32)
    def style(bg,fg,bold):
        return PatternFill('solid',fgColor=bg),Font(name='Calibri',size=11,color=fg,bold=bold),Alignment(vertical='center',wrap_text=True)
    row_counts = {}
    def emit(target,values,bg,fg='192F43',bold=False):
        items=[]
        fill,font,alignment=style(bg,fg,bold)
        for value in values:
            if isinstance(value,str):
                value=value.replace('\x1d','<GS>')
            cell=WriteOnlyCell(target,value=value)
            if isinstance(value,str):
                cell.data_type='s'
                cell.number_format='@'
            cell.fill,cell.font,cell.alignment=fill,font,alignment
            items.append(cell)
        number=row_counts.get(target.title,0)+1
        row_counts[target.title]=number
        if target is sheet and number>3:
            lines=max((sum(max(1,(len(line)+max(10,width-5)-1)//max(10,width-5))
                           for line in str(value or '').splitlines())
                       for value,width in zip(values,widths)),default=1)
            if lines>1:
                target.row_dimensions[number].height=min(405,15*lines+6)
        target.append(items)
    def origins(counter):
        return '\n'.join(f'{name} ({n})' for name,n in counter.items())
    emit(sheet,['UPDCHZ 2.7 / Сравнение КМ', '', '', f'Совпадают: {report.common}',
                f'Только в УПД: {report.left_only}',f'Только по факту: {report.right_only}',
                f'Дубли УПД: {report.left.repeats}',f'Дубли факт: {report.right.repeats}'],'092B53','FFFFFF',True)
    emit(sheet,[f'КИЗ: {report.kiz[0]} / {report.kiz[1]} / {report.kiz[2]}',
                f'КИТУ: {report.kitu[0]} / {report.kitu[1]} / {report.kitu[2]}',
                '',f'Пропущено УПД: {report.left.invalid}',f'Пропущено факт: {report.right.invalid}',
                f'Криптохвосты УПД: {report.left.removed}',f'Криптохвосты факт: {report.right.removed}',
                'Сравнение без раскрытия КИТУ'],'EAF4FD')
    emit(sheet,['Результат','КИЗ / КИТУ','Артикул','Кол-во УПД','Кол-во факт','Источник УПД','Источник факт','Повторы'],
         '153C5C','FFFFFF',True)
    sheet.auto_filter.ref=f'A3:H{max(3,3+report.common+report.left_only+report.right_only)}'
    extra=None
    for status,code,a,b in report.rows():
        na,nb=sum(a.values()),sum(b.values())
        sa,sb=origins(a),origins(b)
        if len(sa)>32000 or len(sb)>32000:
            if extra is None:
                extra=book.create_sheet('Источники')
                emit(extra,['КИЗ / КИТУ','Список','Источник','Количество'],'153C5C','FFFFFF',True)
            for title,counter in [('УПД',a),('Факт',b)]:
                for source,n in counter.items():
                    emit(extra,[code,title,source,n],'FFFFFF')
            sa,sb='См. лист Источники','См. лист Источники'
        bg,fg={'Совпадает':('E7F5E9','166534'),'Только в УПД':('FCE3DF','B42318'),
               'Только по факту':('FFF0C4','926000')}[status]
        duplicate='УПД' if na>1 else ''
        if nb>1:
            duplicate+=(' / ' if duplicate else '')+'Факт'
        emit(sheet,[status,code,code[2:16].removeprefix('0') if code.startswith('01') else '',
                    na,nb,sa,sb,duplicate],bg,fg)
    if report.left.invalid or report.right.invalid:
        errors=book.create_sheet('Пропущенные значения')
        emit(errors,['Список','Источник','Строка','Причина'],'153C5C','FFFFFF',True)
        for title,side in [('УПД',report.left),('Факт',report.right)]:
            for source,row,reason in side.problems:
                emit(errors,[title,source,row,reason],'FFF0C4')
            if side.invalid>len(side.problems):
                emit(errors,[title,'',0,f'Показано {len(side.problems)} из {side.invalid}'],'FFF0C4')
    book.save(path)
