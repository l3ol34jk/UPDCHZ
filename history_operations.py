"""Read-only aggregation timeline (True API 5.4) and document operations."""
from collections import OrderedDict, Counter, defaultdict
from datetime import datetime, timezone, timedelta
from dataclasses import replace
from gismt_shipments import _str, _code, _rows, _when
from gismt_bridge import GisMtError

MSK = timezone(timedelta(hours=3))
PACK = 'Формирование упаковки'
UNPACK = 'Расформирование упаковки'
ACTIONS = {'AGGREGATION': PACK, 'DISAGGREGATION': UNPACK,
           'AUTODISAGGREGATION': 'Авторасформирование',
           'AUTODISAGGREGATED': 'Авторасформирование'}
KINDS = {**ACTIONS, 'AGGREGATION_DOCUMENT': PACK, 'DISAGGREGATION_DOCUMENT': UNPACK,
         'REAGGREGATION_DOCUMENT': 'Трансформация упаковки',
         'EMISSION': 'Эмиссия', 'PAYMENT': 'Оплата', 'APPLICATION': 'Нанесение',
         'INTRODUCTION': 'Ввод в оборот', 'WITHDRAWAL': 'Вывод из оборота'}
for kind in ('LP_INTRODUCE_GOODS','LP_INTRODUCE_OST','LP_FTS_INTRODUCE',
             'LK_CONTRACT_COMMISSIONING','LK_INDI_COMMISSIONING','LK_UNIVERSAL_INTRODUCE'):
    KINDS[kind]='Ввод в оборот'


def clock(raw):
    stamp = _when(raw)
    if stamp:
        return stamp.astimezone(MSK).strftime('%d.%m.%Y %H:%M:%S МСК')
    try:
        dt = datetime.fromisoformat(raw)
        return dt.strftime('%d.%m.%Y %H:%M:%S' if len(raw)>10 else '%d.%m.%Y')
    except ValueError:
        return raw or 'Без даты'


def product_info(mark, events):
    def field(name):
        return next((_str(e.get(name)) for e in events if _str(e.get(name))), '')
    group=field('productGroup') or mark.get('group','')
    pack=field('packageType') or mark.get('pack','')
    return ' · '.join(filter(None,(
        'Радиоэлектронная продукция' if group.lower()=='radio' else group,
        {'UNIT':'Единица товара','GROUP':'Групповая упаковка','SET':'Набор'}.get(pack,pack),
        mark.get('product','') if mark.get('product')!='Не найдено' else '')))


def enrich(row,event,kind,product):
    raw=_str(event.get('timestamp')) or _str(event.get('operationDate'))
    action=_str(event.get('operationType')) or kind
    label=KINDS.get(action.removesuffix('_XML').removesuffix('_CSV'))
    parent=_code(event.get('parent'))
    pack=parent if parent and parent.startswith('00') else ''
    party=row.participants
    operation=row.operation
    color=row.color
    if row.number=='—' and row.color!='bad':
        if label:
            operation=label
        if label in (PACK,UNPACK,'Авторасформирование','Трансформация упаковки'):
            color='transfer'
            party='КИТУ не указан'
            if label==PACK and pack:
                party='Вложен в КИТУ '+pack
            elif label!=PACK:
                pack=''
        elif not event.get('turnoverType') and party.startswith('Нет доступа'):
            party='Сведения о документе недоступны'
    details=[row.details,'Операция / статус: '+operation]
    if product:
        details.append('Товар: '+product)
    if action:
        details.append('Тип: '+action)
    if event.get('timestamp') and event.get('operationDate'):
        details.append('Дата документа: '+_str(event['operationDate']))
    if pack:
        details.append('КИТУ по событию: '+pack)
    return replace(row,operation=operation,participants=party,color=color,
                   details='\n'.join(details),moment=clock(raw),doc_id=_str(event.get('docId')),
                   package=pack,product=product,explicit=bool(label or row.number!='—'))


def aggregation(lookup,report,code):
    if not hasattr(report,'packing_cache'):
        report.packing_cache=OrderedDict()
    cache=report.packing_cache
    if code in cache:
        cache.move_to_end(code)
        return cache[code], ''
    try:
        data=lookup.request('/api/v3/true-api/cises/history/list',json={'cis':code})
        rows=_rows(data['cisAggregation'])
        changes=[]
        for item in rows:
            if _code(item.get('cis'))!=code:
                raise ValueError()
            parent=_code(item.get('parent'))
            op=ACTIONS.get(item.get('operationType'))
            if not parent or not op:
                raise ValueError()
            changes.append((op,parent,_str(item.get('operationDate'))))
    except (GisMtError,KeyError,TypeError,ValueError,OSError):
        return [],'История упаковок доступна не полностью.'
    cache[code]=changes
    if len(cache)>256:
        cache.popitem(last=False)
    return changes,''


def combine(rows,changes,code,product):
    from gismt_history import HistoryRow
    # Match only uniquely corroborated events. Never assume a zone for local times.
    used=set()
    by_time=defaultdict(list)
    for i,r in enumerate(rows):
        if r.event_time:
            by_time[r.event_time].append(i)
    counts=Counter((a,_when(t)) for a,p,t in changes)
    for op,parent,raw in changes:
        stamp=_when(raw)
        when=stamp.isoformat() if stamp else ''
        pack=parent if parent.startswith('00') else ''
        what='КИТУ' if pack else 'упаковку'
        text=('Вложен в '+what if op==PACK else 'Извлечён из '+('КИТУ' if pack else 'упаковки'))+' '+parent
        details=f'КИЗ: {code}\n{op}\n{text}\nДата операции: {raw or "не указана"}\nИстория агрегации ГИС МТ'
        if product:
            details+='\nТовар: '+product
        candidates=[i for i in by_time[when] if i not in used for r in (rows[i],)
                    if (r.operation==op or (not r.explicit and r.package==parent and op==PACK))
                    and (not r.package or r.package==parent) and r.color!='bad']
        if len(candidates)==1 and counts[op,stamp]==1:
            i=candidates[0]
            used.add(i)
            r=rows[i]
            rows[i]=replace(r,operation=op,participants=text,package=pack,color='transfer',
                            details=r.details+'\n'+details,explicit=True)
        else:
            used.add(len(rows))
            rows.append(HistoryRow(clock(raw).split(' ')[0],op,text,'—','transfer',details,
                                   event_time=when,moment=clock(raw),package=pack,product=product,
                                   packing_only=True,explicit=True))
    def order(row):
        if row.event_time:
            return (0,datetime.fromisoformat(row.event_time).astimezone(MSK).replace(tzinfo=None))
        try:
            return (0,datetime.strptime(row.moment,'%d.%m.%Y %H:%M:%S'))
        except ValueError:
            return (1,datetime.max)
    # Show both sides of a documented replacement, keeping individual events.
    groups=defaultdict(list)
    for i,r in enumerate(rows):
        if r.package and r.operation in ACTIONS.values() and r.event_time:
            groups[r.event_time].append(i)
    for indexes in groups.values():
        old=[rows[i].package for i in indexes if rows[i].operation!=PACK]
        new=[i for i in indexes if rows[i].operation==PACK]
        if len(old)==len(new)==1 and old[0]!=rows[new[0]].package:
            i=new[0]
            text='КИТУ: '+old[0]+' → '+rows[i].package
            rows[i]=replace(rows[i],participants=text,details=rows[i].details+'\n'+text)
    return sorted(rows,key=order)
