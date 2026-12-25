"""Local provenance for codes: never infer a source UPD from current ownership."""
import json
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.packaging.custom import StringProperty

PROPERTY = 'UPDCHZSources'


def attach_sources(book, titles, metadata):
    pages = {title: metadata[doc] for (doc, _), title in titles.items()}
    book.custom_doc_props.append(StringProperty(name=PROPERTY, value=json.dumps(pages, ensure_ascii=False)))


def read_sources(path):
    """Read only the two-column extraction sheets, including legacy workbooks."""
    if Path(path).suffix.lower() not in ('.xlsx', '.xlsm'):
        return []
    from gismt_batch import parse
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        try:
            meta = json.loads(book.custom_doc_props[PROPERTY].value)
            if not isinstance(meta, dict):
                meta = {}
        except (KeyError, ValueError, TypeError):
            meta = {}
        groups = {}
        for sheet in book:
            rows = iter(sheet.values)
            if next(rows, ())[:2] != ('ИдентТрансУпак', 'КИЗ'):
                continue
            info = meta.get(sheet.title)
            if not isinstance(info, dict):
                # Old reports preserve the archive name, not necessarily the actual UPD number.
                info = {'key': sheet.title, 'number': '', 'label': sheet.title,
                        'name': '', 'inn': ''}
            key = str(info.get('key', sheet.title))
            codes, _, _ = parse(value for row in rows for value in row[:2])
            if not codes:
                continue
            group = groups.setdefault(key, {
                field: str(info.get(field) or '') for field in ('number', 'label', 'name', 'inn')
            })
            group['source_id'] = str(Path(path).resolve()) + '::' + key
            group.setdefault('codes', set()).update(codes)
        return list(groups.values())
    finally:
        book.close()


def active_sources(sources, codes):
    active = set(codes)
    return [dict(group, codes=group['codes'] & active)
            for group in sources if group['codes'] & active]


def add_source_sheets(book, report, text_cell, inn):
    from gismt_outline import add_outline
    from gismt_shipment_excel import tab_name, render
    from types import SimpleNamespace
    groups = getattr(report, 'source_groups', [])
    if not groups:
        return
    shipment_mode = getattr(report, 'shipments_enabled', False)
    used = {name.casefold() for name in book.sheetnames} | {'history'}
    marks = {m['km']: m for m in report.marks}
    for group in groups:
        title = group.get('number') or group.get('label') or 'Без УПД'
        name = tab_name(title, used)
        # One sheet per input document (also in shipment mode). Codes can legitimately
        # belong to several documents; preserve those actual associations.
        subset = SimpleNamespace(
            marks=[dict(marks[c], path=m['path'], parent_sscc=m['parent_sscc'])
                   for c, m in group['marks'].items()],
            packages=list(group['packages'].values()),
            checked_at=report.checked_at if hasattr(report, 'checked_at') else 'ГИС МТ')
        label = ('Исходный УПД: ' + group['number'] if group.get('number')
                 else 'Источник: ' + (group.get('label') or 'Без УПД'))
        if shipment_mode:
            records=[(mark,ship,name) for mark in subset.marks
                     for ship in mark.get('shipments') or [None]]
            render(book.create_sheet(name),records,text_cell,subset.packages,
                   caption=label, show_paths=True)
        else:
            add_outline(book, subset, text_cell, inn, sheet_name=name, caption=label)
