"""Chronological, read-only view of the available KIZ history; not an Excel field."""
from collections import OrderedDict
from gismt_bridge import clean_code, STATUS_RU
from gismt_shipments import ShipmentLookup, _when, _str
from gismt_outline import tone


def load_history(reader, report, code):
    code = clean_code(code)
    if not code.startswith('01'):
        raise ValueError('Выберите КИЗ, а не КИТУ.')
    if not hasattr(report, 'history_cache'):
        report.history_cache = OrderedDict()
    lookup = ShipmentLookup(reader, lambda: False, report.history_cache)
    return lookup.history(code)


def history_rows(report, code, events):
    """IDs are not invoice numbers. Use only already verified shipment matches."""
    docs = {s.doc_id: s for mark in report.marks if mark['km'] == code
            for s in mark.get('shipments', ()) if s.doc_id}
    def stamp(event):
        return _when(event.get('operationDate')) or _when(event.get('timestamp'))
    dated = [event for event in events if stamp(event)]
    undated = [event for event in events if not stamp(event)]
    for event in sorted(dated, key=stamp) + undated:
        dt = _str(event.get('operationDate')) or _str(event.get('timestamp'))
        status = _str(event.get('status'))
        operation = _str(event.get('turnoverType'))
        owner = ' · '.join(filter(None, (_str(event.get('ownerName')), _str(event.get('ownerInn')))))
        key = _str(event.get('docId'))
        yield (dt or 'Дата не указана', STATUS_RU.get(status, status or 'Статус не указан'),
               operation, owner, docs[key].number if key in docs else '', key, tone(status))
