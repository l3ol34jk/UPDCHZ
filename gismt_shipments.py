"""Read-only shipment tracing. True API sections 5.2, 5.4 and 6.3."""
from collections import OrderedDict
from dataclasses import dataclass
from datetime import datetime, timezone
from functools import lru_cache
import re
import time
from urllib.parse import quote, urlencode

from gismt_bridge import clean_code, GisMtError, RequestError

UPD = 'UNIVERSAL_TRANSFER_DOCUMENT'
FIX = UPD + '_FIX'
CORRECTIONS = {'UNIVERSAL_CORRECTION_DOCUMENT', 'UNIVERSAL_CORRECTION_DOCUMENT_FIX'}
PAGE = 36000


@dataclass(frozen=True)
class Shipment:
    number: str
    date: str
    buyer: str
    inn: str
    correction: str = ''
    doc_id: str = ''
    seller: str = ''
    seller_inn: str = ''


@dataclass(frozen=True)
class Document:
    kind: str
    status: str
    shipment: Shipment
    codes: frozenset


def _code(value):
    try:
        return clean_code(value)
    except ValueError:
        return None


def _when(value):
    if not value:
        return None
    try:
        stamp = datetime.fromisoformat(value)
        return stamp.astimezone(timezone.utc) if stamp.tzinfo else None
    except (TypeError, ValueError):
        return None


def _date(value):
    # The invoice's calendar date, not the time of API processing.
    return datetime.fromisoformat(value).date().isoformat() if value else ''


def _rows(data):
    if not isinstance(data, list) or not all(isinstance(row, dict) for row in data):
        raise ValueError('Некорректный список ГИС МТ')
    return data


def _str(value):
    if not isinstance(value, (str, int)):
        return ''
    return re.sub(r'[\x00-\x1f]', ' ', str(value)).strip()


class ShipmentLookup:
    def __init__(self, reader, cancelled, history_cache=None):
        self.reader = reader
        self.cancelled = cancelled
        self.base = reader.auth.base_url
        self.inn = reader.auth.inn
        self.stop = ''
        self.diagnostics = set()
        # Cache terminal per-resource failures only within this run. Transient
        # service failures still follow the existing retry and stop policy.
        self.failures = OrderedDict()
        self.history_cache = history_cache if history_cache is not None else OrderedDict()
        # Scope caches to this check, never to the session, user or disk.
        self.document = lru_cache(maxsize=128)(self._document)
        self.history = lru_cache(maxsize=1024)(self._history)
        self.links = lru_cache(maxsize=1024)(self._links)

    def request(self, path, **kwargs):
        if self.cancelled():
            self.stop = 'Поиск остановлен'
        if self.stop:
            raise GisMtError(self.stop)
        try:
            return self.reader.request_json(self.base + path, **kwargs)
        except RequestError as error:
            if error.status in (401, 429) or error.status >= 500:
                self.stop = f'Поиск прерван (HTTP {error.status})'
            raise
        except GisMtError:
            self.stop = 'ГИС МТ недоступна'
            raise

    def _history(self, code):
        if code in self.history_cache:
            self.history_cache.move_to_end(code)
            return self.history_cache[code]
        data = self.request('/api/v3/true-api/cises/history',
                            params={'cis': code}, missing_ok=True)
        result = []
        for event in _rows(data):
            if _code(event.get('cis')) != code:
                raise ValueError('Некорректный код события')
            result.append(event)
        self.history_cache[code] = result
        while len(self.history_cache) > 1024:
            self.history_cache.popitem(last=False)
        return result

    def _links(self, code):
        response = self.request('/api/v3/true-api/cises/history/list',
                                json={'cis': code})
        changes = []
        for row in _rows(response['cisAggregation']):
            parent = _code(row.get('parent'))
            stamp = _when(row.get('operationDate'))
            if _code(row.get('cis')) != code or not parent or not stamp:
                raise ValueError('Не удалось установить вложенность')
            changes.append((stamp, row.get('operationType'), parent))
        changes.sort(key=lambda c: c[0])
        return changes

    def _document(self, key):
        if not key or key in ('.','..') or len(key) > 1024:
            raise ValueError('Некорректный ID')
        path = '/api/v4/true-api/doc/' + quote(key, safe='') + '/info'
        codes = set()
        page = 1
        seen = 0
        while True:
            data = self.request(f'{path}?body=true&limit={PAGE}&pageNumber={page}&'+urlencode({'pg': self.reader.pg}), get=True)
            rows = _rows(data if isinstance(data, list) else [data])
            if len(rows) != 1 or rows[0].get('number') != key:
                raise ValueError('Неоднозначный ответ по документу')
            doc = rows[0]
            kind = doc['type']
            if not isinstance(kind, str) or not kind:
                raise ValueError('Не указан тип документа')
            if kind not in {UPD, FIX, 'FIXATION', *CORRECTIONS} or doc.get('input') is True:
                return None
            if doc['status'] == 'CANCELLED':
                return None
            body = doc['body']
            if not body['sellerInfo']['inn']:
                raise ValueError('Не указан продавец')
            if str(body['sellerInfo']['inn']) != self.inn:
                return None
            buyer = body['buyerInfo']
            shipment = Shipment(_str(body['upd']), _date(body['updDate']),
                                _str(buyer.get('name')), _str(buyer['inn']),
                                _str(body.get('updFix')) if kind == FIX else '', key,
                                _str(body['sellerInfo'].get('name')), _str(body['sellerInfo']['inn']))
            if not shipment.number or not shipment.date or not re.fullmatch(r'[0-9]{10}(?:[0-9]{2})?', shipment.inn):
                raise ValueError('Недостаточно реквизитов УПД')
            identity = (kind, doc['status'], shipment)
            if page == 1:
                first = identity
            elif first != identity:
                raise ValueError('За время проверки УПД изменился')
            products = _rows(body['products'])
            previous = len(codes)
            for product in products:
                if product.get('codeType') != 'OSU':
                    code = _code(product.get('code'))
                    if code:
                        codes.add(code)
            seen += len(products)
            total = body.get('productsTotal')
            if total is not None and seen >= int(total):
                break
            if total is None and len(products) < PAGE:
                break
            if not products or (page > 1 and len(codes) == previous) or page >= 100:
                raise ValueError('Неполный список кодов')
            page += 1
        return Document(*first, frozenset(codes))

    def resolve(self, code):
        """Use only the package at this event or a dated chain of historical parents."""
        issues, found, revisions = set(), {}, {}
        pending = {}
        checked = set()

        def guarded(fn, arg, fallback, stage):
            cache_key = (stage, arg)
            if cache_key in self.failures:
                self.failures.move_to_end(cache_key)
                issues.add(self.failures[cache_key])
                return fallback
            try:
                return fn(arg)
            except RequestError as exc:
                note = 'Нет доступа' if exc.status == 403 else f'Ошибка HTTP {exc.status}'
                issues.add(note)
                self.diagnostics.add(f'{stage}: HTTP {exc.status}')
                if exc.status in (403,404):
                    self.failures[cache_key] = note
                    if len(self.failures)>8192:
                        self.failures.popitem(last=False)
            except (GisMtError, OSError, ValueError, TypeError, KeyError, AttributeError, OverflowError):
                issues.add(self.stop or 'Неполные данные')
                self.diagnostics.add(f'{stage}: не удалось подтвердить сведения')
            return fallback

        def visit(current, chain, left=None, right=None):
            if self.stop:
                issues.add(self.stop)
                return
            if current in chain or len(chain) > 8 or len(checked) >= 128:
                issues.add('Проверьте вложенность')
                return
            node = (current, left, right)
            if node in checked:
                return
            checked.add(node)
            # Sometimes the document ID is present only on the child's event.
            # Require all aggregation intervals to contain that same event.
            if left:
                for key, (stamp, group, doc) in pending.items():
                    if (stamp and left < stamp and (not right or stamp < right)
                            and current in doc.codes):
                        found[key] = (group, doc.shipment)
            events = guarded(self.history, current, (), "История движения (5.2)")
            for event in events:
                if self.stop:
                    issues.add(self.stop)
                    return
                key = event.get('docId')
                if not isinstance(key, str) or not key.strip():
                    if event.get('turnoverType'):
                        issues.add('Нет ID документа')
                    continue
                stamp = _when(event.get('timestamp')) or _when(event.get('operationDate'))
                if left and not stamp:
                    issues.add('Нет времени операции')
                    continue
                if left and stamp in (left, right):
                    issues.add('Проверьте время вложения')
                if left and (stamp <= left or (right and stamp >= right)):
                    continue
                doc = guarded(self.document, key, None, "Получение УПД (6.3)")
                if not doc:
                    continue
                s = doc.shipment
                group = (s.number, s.date, s.inn)
                if doc.status != 'CHECKED_OK' or doc.kind == 'FIXATION':
                    issues.add('Проверьте статус УПД')
                    continue
                if doc.kind in CORRECTIONS:
                    issues.add('Есть УКД')
                    continue
                # A corrected document may have removed the code.
                if doc.kind == FIX:
                    if not re.fullmatch(r'[0-9]{1,9}', s.correction):
                        issues.add('Проверьте УПДи')
                        continue
                    revisions[group] = max(revisions.get(group, 0), int(s.correction))
                parent = _code(event.get('parent'))
                if current in doc.codes or (parent and parent in doc.codes):
                    found[key] = (group, s)
                else:
                    pending[key] = (stamp, group, doc)

            # A unit sold on its own may also have an earlier sale inside a box.
            changes = guarded(self.links, current, [], "История агрегирования (5.4)")
            for i, (start, action, parent) in enumerate(changes):
                if action != 'AGGREGATION':
                    if action not in ('DISAGGREGATION', 'AUTODISAGGREGATED', 'AUTODISAGGREGATION'):
                        issues.add('Проверьте вложенность')
                    continue
                end = changes[i+1][0] if i+1 < len(changes) else None
                begin = max(left, start) if left else start
                until = min(right, end) if right and end else right or end
                if end == start:
                    issues.add('Проверьте время вложения')
                    continue
                if not until or begin < until:
                    visit(parent, chain + (current,), begin, until)
        visit(code, ())
        if pending.keys() - found.keys():
            issues.add('КИЗ не подтверждён в УПД')
        matches = [s for group, s in found.values()
                   if int(s.correction or 0) >= revisions.get(group, 0)]
        if revisions:
            issues.add('Есть УПДи')
        return sorted(matches, key=lambda x: (x.date, x.number), reverse=True), sorted(issues)


def lookup_shipments(reader, report, progress, cancelled=lambda: False):
    start = time.monotonic()
    report.history_cache = OrderedDict()
    lookup = ShipmentLookup(reader, cancelled, report.history_cache)
    report.shipments_enabled = True
    count, partial = 0, 0
    size = len(report.marks)
    last_update = 0.0
    try:
        for index, mark in enumerate(report.marks, 1):
            if cancelled():
                lookup.stop = 'Поиск остановлен'
            if lookup.stop:
                mark['shipments'], mark['shipment_notes'] = [], [lookup.stop]
            else:
                mark['shipments'], mark['shipment_notes'] = lookup.resolve(mark['km'])
            count += bool(mark['shipments'])
            partial += bool(mark['shipment_notes'])
            now = time.monotonic()
            if index == size or (not lookup.stop and now-last_update>=.1):
                last_update=now
                progress(f'{index*100//size}%  ·  Поиск УПД  ·  {index} из {size}  ·  КИЗ с УПД: {count}')
    finally:
        for cache in (lookup.history, lookup.document, lookup.links):
            cache.cache_clear()
    report.shipment_count = count
    report.elapsed = getattr(report, 'elapsed', 0) + time.monotonic() - start
    for message in sorted(lookup.diagnostics):
        report.warnings.append(message)
    if partial:
        report.warnings.insert(0, f'УПД требуют сверки или поиск неполный: {partial} КИЗ. См. столбец F.')
    if lookup.stop:
        report.warnings.insert(0, lookup.stop)
