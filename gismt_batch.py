"""Mixed marking codes from clipboard, text and spreadsheet cells."""
from pathlib import Path
import re
from openpyxl import load_workbook
from gismt_bridge import HierarchyResult, normalize_code


def cells(path, upd_only=False):
    path = Path(path)
    ext = path.suffix.lower()
    if ext == '.txt':
        raw = path.read_bytes()
        if raw.startswith((b'\xff\xfe', b'\xfe\xff')):
            yield raw.decode('utf-16')
        else:
            try:
                yield raw.decode('utf-8-sig')
            except UnicodeDecodeError:
                yield raw.decode('cp1251')
    elif ext == '.xls':
        import xlrd
        book = xlrd.open_workbook(str(path), on_demand=True)
        try:
            for sheet in book.sheets():
                for index in range(sheet.nrows):
                    yield from sheet.row_values(index)
        finally:
            book.release_resources()
    elif ext in ('.xlsx', '.xlsm'):
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            seen = set()
            for sheet in book:
                rows = iter(sheet.values)
                first = next(rows, ())
                if first and str(first[0]).startswith('UPDCHZ ') and 'Проверка КМ' in str(first[0]):
                    headers = next(rows, ())
                    if headers[:2] == ('КИЗ', 'Артикул'):
                        # Repeated shipments for the same KIZ must not inflate duplicate counts.
                        for row in rows:
                            if not row or not row[0] or row[0] == 'Транспортные упаковки':
                                continue
                            if row[0] not in seen and not upd_only:
                                seen.add(row[0])
                                yield row[0]
                        continue
                    yield from headers
                is_upd = first[:2] == ('ИдентТрансУпак','КИЗ')
                if sheet.title.startswith('Проверка дублей') and not is_upd:
                    continue
                if upd_only and not is_upd:
                    continue
                if first[:2] == ('Статус','CIS') or first == ('Статус',None,None,None) or (first and str(first[0]).startswith('Проверка КМ   •')):
                    second = next(rows, ())
                    if first[:2] == ('Статус','CIS') or second[:2] == ('Статус','CIS'):
                        if first[:2] == ('Статус','CIS') and len(second)>1:
                            if second[1] and second[1] not in seen and not upd_only:
                                seen.add(second[1])
                                yield second[1]
                        for row in rows:
                            if len(row)>1 and row[1] and row[1] not in seen and not upd_only:
                                seen.add(row[1])
                                yield row[1]
                        continue
                    yield from second
                if not is_upd:
                    yield from first
                for row in rows:
                    yield from (row[:2] if is_upd else row)
        finally:
            book.close()
    else:
        raise ValueError('Выберите XLSX, XLSM, XLS или TXT.')


def parse(values, stats=None):
    codes, errors, repeats = {}, [], 0
    removed = 0
    for value in values:
        if isinstance(value, (int, float)) and abs(value) >= 10**14:
            errors.append('Длинное число в Excel. Загрузите исходный код в текстовом формате.')
            continue
        if not isinstance(value, str):
            continue
        for raw in re.split(r'[\r\n\t ]+', value.strip()):
            if not raw or raw.lower() in ('киз','киту','sscc','иденттрансупак','км'):
                continue
            try:
                code, trimmed = normalize_code(raw)
                if code.startswith('00') and not re.fullmatch(r'[0-9]{20}[0-9\x1d]*', code):
                    raise ValueError('Недопустимый формат транспортной упаковки.')
                removed += int(trimmed)
                if code in codes:
                    repeats += 1
                codes[code] = None
            except ValueError as exc:
                errors.append(f'{raw[:90]} — {exc}')
    if stats is not None:
        stats.update(removed=removed, loaded=len(codes)+repeats+len(errors))
    return list(codes), errors, repeats


def check_batch(reader, codes, progress=lambda message: None, sources=()):
    result = HierarchyResult(codes[0] if len(codes)==1 else f'Всего кодов: {len(codes)}')
    import time
    from gismt_bridge import GisMtError
    start = time.monotonic()
    done = 0
    known = dict.fromkeys(codes)
    def advance(n):
        nonlocal done
        done += n
        elapsed = max(.001,time.monotonic()-start)
        rate = done/elapsed
        left = f'осталось ~{round((len(known)-done)/rate)} с' if final else 'раскрываем КИТУ'
        if not final:
            progress(f'Раскрытие КИТУ  ·  получено {done} кодов  ·  {elapsed:.1f} с')
            return
        progress(f'{done*100//len(known)}%  ·  {done} из {len(known)}  ·  {rate:.0f} код/с  ·  {elapsed:.1f} с  ·  {left}')
    final = not any(c.startswith('00') for c in codes)
    reader.read(codes,advance)
    level = [c for c in known if c.startswith('00')]
    leaves = []
    for depth in range(9):
        if not level:
            break
        next_level = []
        for state in reader.read(level).values():
            for child in state.children or ():
                if child in known:
                    continue
                if child.startswith('00') and depth==8:
                    raise GisMtError('Превышена глубина вложенности КИТУ.')
                if len(known)>=500000:
                    raise GisMtError('Более 500 000 кодов. Разделите проверку.')
                known[child] = None
                (next_level if child.startswith('00') else leaves).append(child)
        level = next_level
        if level:
            reader.read(level,advance)
    final = True
    if leaves:
        advance(0)
        reader.read(leaves,advance)
    marks, packages = {}, {}
    from gismt_sources import active_sources
    groups = active_sources(sources, codes)
    memberships = {}
    for group in groups:
        group.update(marks={}, packages={})
        for code in group['codes']:
            memberships.setdefault(code, []).append(group)
    if groups:
        unassigned = set(codes) - memberships.keys()
        if unassigned:
            other = dict(number='', name='', inn='', label='Без УПД', codes=unassigned, marks={}, packages={})
            groups.append(other)
            for code in unassigned:
                memberships[code] = [other]
    def include(code, kind, key, item):
        for group in memberships.get(code, ()):
            records = group[kind]
            old = records.get(key)
            if not old or len(item['path']) > len(old['path']):
                records[key] = item
    for code in codes:
        if code.startswith('00'):

            part = reader.expand_sscc(code)
            for item in part.packages:
                include(code, 'packages', item['sscc'], item)
                old = packages.get(item['sscc'])
                if not old or len(item['path']) > len(old['path']):
                    packages[item['sscc']] = item
            for mark in part.marks:
                include(code, 'marks', mark['km'], mark)
                if mark['km'] in marks and marks[mark['km']]['parent_sscc'] != mark['parent_sscc']:
                    result.warnings.append('Разные упаковки для ' + mark['km'])
                old = marks.get(mark['km'])
                if not old or len(mark['path']) > len(old['path']):
                    marks[mark['km']] = mark
            result.warnings.extend(f'{code}: {warning}' for warning in part.warnings)
    for code in codes:
        if code.startswith('01') and code not in marks:
            part = reader.check_code(code)
            marks[code] = part.marks[0]
            result.warnings.extend(f'{code}: {warning}' for warning in part.warnings)
        if code.startswith('01'):
            for group in memberships.get(code, ()):
                group['marks'].setdefault(code, marks[code])
    result.source_groups = groups
    result.marks = list(marks.values())
    result.packages = list(packages.values())
    names = {}
    for mark in result.marks:
        if mark['product'] not in ('','-','—'):
            names.setdefault(mark['gtin'],mark['product'])
    for mark in result.marks:
        if mark['product'] in ('','-','—'):
            mark['product'] = names.get(mark['gtin'],'Не найдено')
    result.elapsed = time.monotonic()-start
    result.count = done
    return result
