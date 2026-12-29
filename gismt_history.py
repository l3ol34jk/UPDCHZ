"""Chronological, read-only view of the available KIZ history; not an Excel field."""
from collections import OrderedDict
from dataclasses import dataclass
from datetime import datetime
import re
from urllib.parse import quote, urlencode

from gismt_bridge import clean_code, STATUS_RU, GisMtError, RequestError
from gismt_shipments import ShipmentLookup, _when, _str, _rows, UPD, FIX
from gismt_outline import tone
from history_operations import aggregation, combine, enrich, product_info


def load_history(reader, report, code):
    code = clean_code(code)
    if not code.startswith('01'):
        raise ValueError('Выберите КИЗ, а не КИТУ.')
    if not hasattr(report, 'history_cache'):
        report.history_cache = OrderedDict()
    lookup = ShipmentLookup(reader, lambda: False, report.history_cache)
    return lookup.history(code)


def history_rows(report, code, events):
    """Legacy event structure; kept for report compatibility and regression checks."""
    docs = {s.doc_id: s for mark in report.marks if mark['km'] == code
            for s in mark.get('shipments', ()) if s.doc_id}
    for event in ordered(events):
        dt = _str(event.get('timestamp')) or _str(event.get('operationDate'))
        status = _str(event.get('status'))
        operation = _str(event.get('turnoverType'))
        owner = ' · '.join(filter(None, (_str(event.get('ownerName')), _str(event.get('ownerInn')))))
        key = _str(event.get('docId'))
        yield (dt or 'Дата не указана', STATUS_RU.get(status, status or 'Статус не указан'),
               operation, owner, docs[key].number if key in docs else '', key, tone(status))


def ordered(events):
    def stamp(event):
        return _when(event.get('timestamp')) or _when(event.get('operationDate'))
    dated = [event for event in events if stamp(event)]
    undated = [event for event in events if not stamp(event)]
    return sorted(dated, key=stamp) + undated


@dataclass(frozen=True)
class Transfer:
    number: str
    seller: str
    seller_inn: str
    buyer: str
    buyer_inn: str
    date: str = ''
    correction: str = ''


@dataclass(frozen=True)
class HistoryRow:
    date: str
    operation: str
    participants: str
    number: str
    color: str
    details: str
    status_code: str = ''
    event_time: str = ''
    moment: str = ''
    doc_id: str = ''
    package: str = ''
    product: str = ''
    packing_only: bool = False
    explicit: bool = False


def _inn(value):
    return _str(value) if re.fullmatch(r'[0-9]{10}(?:[0-9]{2})?', _str(value)) else ''


def _party(name, inn):
    return name or ('ИНН ' + inn if inn else '')


def _cached(cache, key, value):
    cache[key] = value
    cache.move_to_end(key)
    while len(cache) > 1024:
        cache.popitem(last=False)
    return value


def _transfer(lookup, key):
    """Get only header metadata of the exact document linked to this KI event.

    /cises/history already identifies the document for the requested KI; never
    derive a relationship from successive owners, current packing or a GTIN.
    One product is enough because the event itself establishes the relation.
    """
    if not key or key in ('.','..') or len(key) > 1024:
        raise ValueError('Некорректный ID документа')
    path = '/api/v4/true-api/doc/' + quote(key, safe='') + '/info'
    data = lookup.request(path + '?body=true&limit=1&pageNumber=1&' + urlencode({'pg':lookup.reader.pg}), get=True)
    rows = _rows(data if isinstance(data, list) else [data])
    if len(rows) != 1 or rows[0].get('number') != key:
        raise ValueError('Ответ не соответствует ID документа')
    doc = rows[0]
    kind = doc.get('type')
    if not isinstance(kind, str) or not kind:
        raise ValueError('Тип документа не указан')
    if kind not in {UPD, FIX}:
        if doc.get('status')!='CHECKED_OK':
            return None,'Не УПД передачи'
        return None,(kind,tuple(' · '.join(filter(None,(_str(doc.get(prefix+'Name')),
            _party('',_inn(doc.get(prefix+'Inn')))))) for prefix in ('sender','receiver')))
    if doc.get('status') != 'CHECKED_OK':
        return None, 'УПД не подтверждён ГИС МТ'
    body = doc.get('body')
    if not isinstance(body, dict):
        raise ValueError('Нет тела документа')
    seller, buyer = body['sellerInfo'], body['buyerInfo']
    si, bi = _inn(seller.get('inn')), _inn(buyer.get('inn'))
    number = _str(body.get('upd'))
    if not number or not si or not bi:
        raise ValueError('Не хватает реквизитов УПД')
    return Transfer(number, _party(_str(seller.get('name')), si), si,
                    _party(_str(buyer.get('name')), bi), bi, _str(body.get('updDate')),
                    _str(body.get('updFix')) if kind == FIX else ''), ''


def _known_transfer(report, code, key):
    # Reuse an already verified shipment with both parties.
    for mark in report.marks:
        if mark['km'] != code:
            continue
        for ship in mark.get('shipments', ()):
            if (ship.doc_id == key and _inn(getattr(ship, 'seller_inn', ''))
                    and _inn(ship.inn) and ship.number):
                return Transfer(ship.number, _party(ship.seller, ship.seller_inn),
                                ship.seller_inn, _party(ship.buyer, ship.inn), ship.inn,
                                ship.date, ship.correction)
    return None


def load_history_view(reader, report, code):
    """Enrich selected code only, independently from the Excel shipment option."""
    code = clean_code(code)
    events = load_history(reader, report, code)
    if not hasattr(report, 'history_doc_cache'):
        report.history_doc_cache = OrderedDict()
    cache = report.history_doc_cache
    lookup = ShipmentLookup(reader, lambda: False, report.history_cache)
    result = []
    mark=next((m for m in report.marks if m['km']==code),{})
    known_docs={ship.doc_id:ship for ship in mark.get('shipments',())}
    product=product_info(mark,events)
    changes,report.packing_warning=aggregation(lookup,report,code)
    for event in ordered(events):
        raw = _str(event.get('timestamp')) or _str(event.get('operationDate'))
        # Preserve the event's given calendar date; sort by actual UTC timestamp.
        try:
            display_date = datetime.fromisoformat(raw).strftime('%d.%m.%Y')
        except ValueError:
            display_date = raw or 'Без даты'
        status = _str(event.get('status'))
        state = STATUS_RU.get(status, status or 'Статус не указан')
        turnover = _str(event.get('turnoverType'))
        owner = _party(_str(event.get('ownerName')), _inn(event.get('ownerInn')))
        key = event.get('docId')
        key = key.strip() if isinstance(key, str) else ''
        transfer, issue = None, ''
        if key:
            known = _known_transfer(report, code, key) if key in known_docs else None
            if known:
                transfer, issue = _cached(cache, key, (known, ''))
            elif key in cache:
                cache.move_to_end(key)
                transfer, issue = cache[key]
            else:
                try:
                    transfer, issue = _cached(cache, key, _transfer(lookup, key))
                except RequestError as exc:
                    issue = ('Нет доступа к сведениям о передаче' if exc.status in (403,404)
                             else f'Документ недоступен (HTTP {exc.status})')
                    if exc.status in (403,404):
                        _cached(cache, key, (None, issue))
                except (ValueError, KeyError, TypeError, AttributeError):
                    issue = 'Не удалось подтвердить реквизиты документа'
                except (GisMtError, OSError):
                    issue = 'Документ недоступен; повторите позже'
        elif turnover:
            issue = 'Документ передачи не указан'
        kind=''
        parties=()
        if isinstance(issue,tuple):
            kind,parties=issue
            issue='Не УПД передачи'
        if transfer:
            operation = 'Передача по АКС' if turnover == 'CONTRACT' else 'Передача'
            if transfer.correction:
                operation = 'Передача (УПДи)'
            color = 'transfer'
            # A confirmed shipping document must never visually hide a negative
            # lifecycle status carried by the same event (e.g. RETIRED).
            if tone(status) == 'bad':
                color = 'bad'
                operation = 'Вывод из оборота' if status == 'RETIRED' else state
            participants = f'{transfer.seller} → {transfer.buyer}'
            number = transfer.number
            if transfer.correction:
                number += f' (испр. {transfer.correction})'
        else:
            color = tone(status)
            operation = {'INTRODUCED':'В обороте','IN_CIRCULATION':'В обороте',
                         'RETIRED':'Вывод из оборота'}.get(status, state)
            # Do not present an event owner as a seller/buyer or infer a transfer.
            participants = ('Владелец: '+owner) if owner else '—'
            number = '—'
            if issue and issue != 'Не УПД передачи':
                participants = issue
            elif turnover:
                participants = 'Сведения о передаче не подтверждены'
        details = [f'КИЗ: {code}', f'Дата события: {raw or "не указана"}',
                   f'Статус: {state}']
        if turnover:
            details.append('Тип оборота: ' + {'SELLING':'Продажа','CONTRACT':'Передача по АКС'}.get(turnover, turnover))
        if owner:
            details.append('Владелец по событию: ' + owner)
        if transfer:
            details.extend([f'Продавец: {transfer.seller} (ИНН {transfer.seller_inn})',
                            f'Покупатель: {transfer.buyer} (ИНН {transfer.buyer_inn})',
                            f'УПД № {number}', f'Дата УПД: {transfer.date or "не указана"}'])
        elif issue:
            details.append(issue)
        for title,party in zip(('Отправитель документа','Получатель документа'),parties):
            if party:
                details.append(title+': '+party)
        if parties and parties[0]:
            participants='Отправитель: '+parties[0]
        if key:
            details.append('ID документа: ' + key)
        stamp=_when(event.get('timestamp')) or _when(event.get('operationDate'))
        result.append((HistoryRow(display_date,operation,participants,number,color,'\n'.join(details),
                                 status,stamp.isoformat() if stamp else ''),event,kind))
    result=[enrich(r,e,k,product) for r,e,k in result]
    return combine(result,changes,code,product)

def _equivalent(status):
    return {'IN_CIRCULATION':'INTRODUCED','DISAGGREGATED':'DISAGGREGATION'}.get(status,status)


def history_notice(current, rows):
    """Compare only the latest unambiguous dated history status to the checked one.

    Never infer a missing transfer/withdrawal, nor treat an undated event as latest.
    """
    rows=[r for r in rows if not r.packing_only]
    if not rows:
        return 'Нет доступных событий для сопоставления с текущим статусом.'
    if not current:
        return 'Текущий статус не подтверждён; сопоставление недоступно.'
    dated=[r for r in rows if r.event_time]
    if not dated:
        return 'В истории нет датированных событий для сопоставления.'
    latest=max(r.event_time for r in dated)
    last=[r for r in dated if r.event_time==latest]
    states={_equivalent(r.status_code) for r in last}
    if '' in states or len(states)!=1:
        return 'Последний датированный статус истории неоднозначен.'
    if _equivalent(current) not in states:
        row=last[0]
        text=STATUS_RU.get(row.status_code,row.status_code)
        return ('Доступная история не отражает текущий статус КИЗ. '
                f'Последнее датированное событие: {text} ({row.date}).')
    if len(dated)!=len(rows):
        return 'В истории есть события без даты; последовательность может быть неполной.'
    return ''
