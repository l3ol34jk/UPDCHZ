"""Names for both local UPD exports and read-only shipment checks."""
from datetime import date
import re


def _safe(value):
    value = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', value)
    value = ' '.join(value.split()).strip(' .')
    if re.fullmatch(r'(?i:con|prn|aux|nul|com[0-9¹²³]|lpt[0-9¹²³])', value.split('.')[0].rstrip()):
        value = '_' + value
    return value.encode('utf-16le')[:220].decode('utf-16le', errors='ignore').rstrip(' .')


def excel_filename(documents):
    """One (number, counterparty name, INN) per distinct document."""
    docs = list(documents)
    today = date.today().strftime('%d.%m.%Y')
    fallback = 'gwirio ' + today
    if len(docs) == 1:
        return (_safe(docs[0][0]) or fallback) + '.xlsx'
    if not docs:
        return fallback + '.xlsx'
    names = {name.casefold(): name for _, name, _ in docs if name}
    inns = {inn for _, _, inn in docs if inn}
    if len(inns) > 1 or (not inns and len(names) > 1):
        return f'Несколько контрагентов {today}.xlsx'
    if len(inns) == 1 and all(inn for _, _, inn in docs):
        company = next(iter(names.values()), 'ИНН ' + next(iter(inns)))
    elif len(names) == 1 and all(name for _, name, _ in docs):
        company = next(iter(names.values()))
    else:
        company = ''
    return (_safe(company) or f'УПД {today}') + '.xlsx'


def shipment_groups(report):
    """Use the verified document ID, never data from the current owner."""
    groups = {}
    for mark in report.marks:
        for ship in mark.get('shipments') or ():
            groups.setdefault(shipment_key(ship), ship)
    return groups


def shipment_key(ship):
    return ship.doc_id or (ship.number, ship.date, ship.inn, ship.correction)



def checked_filename(documents):
    """Suggested name of the checked report, distinct from primary extraction."""
    docs = list(documents)
    today = date.today().strftime('%d.%m.%Y')
    if not docs:
        base = 'Проверка КМ'
    elif len(docs) == 1:
        base = _safe(docs[0][0]) or 'УПД'
    else:
        raw = excel_filename(docs).removesuffix('.xlsx')
        if raw == 'Несколько контрагентов ' + today:
            base = 'Несколько контрагентов'
        elif raw == 'УПД ' + today:
            base = 'Несколько УПД'
        else:
            base = raw
    return base + ' от ' + today + '.xlsx'
