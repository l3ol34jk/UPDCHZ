import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from urllib.parse import urlsplit, parse_qs, unquote
from openpyxl import load_workbook

from gismt_bridge import _Transport
from gismt_batch import cells, parse, check_batch
from gismt_tk import save_result_xlsx
from gismt_shipments import lookup_shipments, UPD, FIX
from test_gismt_bridge import KI1, KI2, KI3, BOX, PAL, Resp, make_reader, item

OUR = '1234567890'
BUYER = '2222222222'
THIRD = '3333333333'


def stamp(day):
    return f'2026-12-{day:02d}T12:00:00Z'


def movement(code, doc='d1', day=10, **extra):
    return dict(cis=code, docId=doc, timestamp=stamp(day), **extra)


def link(code, parent, day, op='AGGREGATION'):
    return dict(cis=code, parent=parent, operationDate=stamp(day), operationType=op)


def document(*codes, number='DEMO-1', seller=OUR, buyer=BUYER, **kw):
    body = dict(sellerInfo=dict(inn=seller), buyerInfo=dict(inn=buyer,name='ООО «Демо»'),
                upd=number, updDate=stamp(10), products=[dict(code=c) for c in codes])
    return dict(dict(type=UPD, input=False, status='CHECKED_OK', body=body), **kw)


class Shipments(unittest.TestCase):
    def setUp(self):
        reader, http = make_reader({KI1:item(KI1,owner=THIRD), KI2:item(KI2,owner=BUYER),
                                    KI3:item(KI3,owner=None), BOX:item(BOX,child=[KI1,KI2],has_children=True)})
        self.reader, self.http = reader, http
        self.report = check_batch(reader,[BOX, KI3])
        self.moves = {KI1:[movement(KI1)], KI2:[movement(KI2)]}
        self.links = {}
        self.docs = {'d1':document(KI1,KI2)}
        self.got = []
        self.post = http.post
        self.get = http.get
        http.get = self.fetch
        http.post = self.hist

    def hist(self, url, **kw):
        if '/auth/' in url:
            return self.post(url, **kw)
        self.assertIn('Authorization',kw['headers'])
        if url.endswith('/api/v3/true-api/cises/history/list'):
            return Resp({'cisAggregation': self.links.get(kw['json']['cis'], [])})
        self.assertTrue(url.endswith('/api/v3/true-api/cises/history'))
        self.assertNotIn('json',kw)
        return Resp(self.moves.get(kw['params']['cis'], []))

    def fetch(self, url, **kw):
        if '/auth/' in url:
            return self.get(url, **kw)
        self.assertIn('Authorization',kw['headers'])
        path = urlsplit(url)
        self.assertTrue(path.path.startswith('/api/v4/true-api/doc/'))
        key = unquote(path.path.split('/')[-2])
        params = parse_qs(path.query)
        self.assertEqual(params['body'],['true'])
        page = int(params['pageNumber'][0])
        self.got.append((key,page))
        value = self.docs[(key,page)] if (key,page) in self.docs else self.docs[key]
        return value if isinstance(value,Resp) else Resp([{'number':key, **value}])

    def run_search(self, cancel=lambda: False):
        progress = []
        lookup_shipments(self.reader,self.report,progress.append,cancel)
        self.assertTrue(progress[-1].startswith('100%'))
        return {m['km']:m['shipments'] for m in self.report.marks}

    def test_one_fetch_per_document_and_excel_roundtrip(self):
        result = self.run_search()
        self.assertEqual(self.got,[('d1',1)])
        self.assertEqual(self.report.shipment_count,2)
        self.assertEqual(result[KI1][0].inn,BUYER)
        self.assertFalse(result[KI3])
        with TemporaryDirectory() as d:
            filename = Path(d)/'sheet.xlsx'
            save_result_xlsx(self.report,filename)
            book = load_workbook(filename)
            self.assertEqual(book.sheetnames,['DEMO-1','Без УПД','КИТУ'])
            s=book.active
            self.assertEqual(s.auto_filter.ref,'A2:H4')
            self.assertEqual(s['F3'].value,'DEMO-1')
            self.assertEqual(s['G3'].value.date().isoformat(),'2026-12-10')
            self.assertEqual(s['H3'].value,'ООО «Демо»')
            self.assertEqual(book['Без УПД']['F3'].value,'Сведения об отгрузках отсутствуют')
            self.assertEqual(s['H3'].border.bottom.style,'medium')
            self.assertEqual(s['E3'].border.bottom.style,'medium')
            self.assertEqual(s['E4'].border.bottom.style,'thin')
            self.assertEqual(book['Без УПД']['E3'].border.bottom.style,'thin')
            self.assertEqual(parse(cells(filename)),([KI1,KI2,KI3,BOX],[],0))
            book.close()

    def test_wrong_direction_cancelled_failed_and_other_seller(self):
        for doc in (document(KI1,input=True),document(KI1,seller=THIRD),
                    document(KI1,status='CANCELLED'),document(KI1,status='CHECKED_NOT_OK'),
                    document(KI1,type='FIXATION'),document(KI1,type='UNIVERSAL_CORRECTION_DOCUMENT')):
            with self.subTest(doc=doc):
                self.docs['d1']=doc
                self.assertFalse(self.run_search()[KI1])

    def test_movement_parent_can_verify_shipment(self):
        self.moves[KI1]=[movement(KI1,parent=PAL)]
        self.docs['d1']=document(PAL)
        hits=self.run_search()
        self.assertTrue(hits[KI1])
        self.assertFalse(hits[KI2])

    def test_historical_chain_not_current_and_outside_interval(self):
        self.moves={PAL:[movement(PAL,'early',2),movement(PAL,'ok',7),movement(PAL,'late',12)]}
        self.links={KI1:[link(KI1,BOX,3),link(KI1,BOX,9,'DISAGGREGATION')],
                    BOX:[link(BOX,PAL,4),link(BOX,PAL,15,'AUTODISAGGREGATED')]}
        self.docs={'ok':document(PAL)}
        hits=self.run_search()
        self.assertEqual(self.got,[('ok',1)])
        self.assertEqual(hits[KI1][0].number,'DEMO-1')
        self.assertFalse(hits[KI2])

    def test_cycle(self):
        self.moves={}
        self.links={KI1:[link(KI1,BOX,1)],BOX:[link(BOX,PAL,2)],PAL:[link(PAL,BOX,3)]}
        self.assertFalse(self.run_search()[KI1])
        self.assertTrue(self.report.marks[0]['shipment_notes'])

    def test_multiple_shipments_no_duplicate_event_or_formula(self):
        self.moves[KI1]=[movement(KI1),movement(KI1),movement(KI1,'d2')]
        self.docs['d2']=document(KI1,number='=1+2')
        self.docs['d2']['body']['buyerInfo']['name']='=1+2'
        self.docs['d2']['body']['updDate']=stamp(20)
        self.assertEqual([x.number for x in self.run_search()[KI1]],['=1+2','DEMO-1'])
        with TemporaryDirectory() as d:
            filename = Path(d)/'demo.xlsx'
            save_result_xlsx(self.report,filename)
            book=load_workbook(filename)
            self.assertEqual(book.active['F3'].data_type,'s')
            self.assertEqual(book.active['H3'].data_type,'s')
            self.assertEqual(parse(cells(filename)),([KI1,KI2,KI3,BOX],[],0))
            book.close()

    def test_fix_removes_code_and_replaces_original(self):
        self.docs['fix']=document(KI2,type=FIX)
        self.docs['fix']['body']['updFix']='1'
        for code in (KI1,KI2):
            self.moves[code].append(movement(code,'fix'))
        hits=self.run_search()
        self.assertFalse(hits[KI1])
        self.assertEqual([x.correction for x in hits[KI2]],['1'])

    def test_no_current_box_inference_or_gtin_match(self):
        self.docs['d1']=document(BOX)
        self.docs['d1']['body']['products'].append(dict(code=KI1,codeType='OSU'))
        self.assertFalse(self.run_search()[KI1])

    def test_doc_id_encoded_and_wrong_response_rejected(self):
        key='test/1?#'
        self.moves[KI1]=[movement(KI1,key)]
        self.docs[key]=document(KI1)
        self.assertTrue(self.run_search()[KI1])
        self.docs[key]=Resp(dict(document(KI1),number='other'))
        self.assertFalse(self.run_search()[KI1])

    def test_page_two(self):
        self.docs['d1']=document(KI2)
        self.docs['d1']['body']['productsTotal']=2
        self.docs['d1',2]=document(KI1)
        self.docs['d1',2]['body']['productsTotal']=2
        self.assertTrue(self.run_search()[KI1])
        self.assertEqual(self.got,[('d1',1),('d1',2)])

    def test_access_denied_not_confused_with_no_matches(self):
        self.docs['d1']=Resp({'error':'sensitive'},403)
        self.assertFalse(self.run_search()[KI1])
        self.assertEqual(self.report.marks[0]['shipment_notes'],['Нет доступа'])
        self.assertNotIn('sensitive',str(self.report.warnings))

    def test_cancel_preserves_checked_data(self):
        self.run_search(lambda:True)
        self.assertFalse(self.got)
        self.assertEqual(self.report.marks[0]['status'],'INTRODUCED')
        self.assertIn('Поиск остановлен',self.report.warnings)

    def test_unauthorized_refresh(self):
        old=self.http.get
        self.http.get=lambda url,**kw: old(url,**kw) if '/auth/' in url or self.reader.auth.generation>1 else Resp({},401)
        self.assertTrue(self.run_search()[KI1])
        self.assertEqual(self.reader.auth.generation,2)

    def test_post_empty_body_and_encoded_query(self):
        with patch.object(_Transport,'_send') as send:
            _Transport().post('https://example.invalid/history',params={'cis':'A+B?/&%#'},timeout=5)
            self.assertTrue(send.call_args.args[0].endswith('cis=A%2BB%3F%2F%26%25%23'))
            self.assertEqual(send.call_args.args[2],b'')

    def test_direct_and_earlier_packaged_shipment(self):
        self.moves[BOX]=[movement(BOX,'first',5)]
        self.docs['first']=document(BOX,number='OLD')
        self.docs['first']['body']['updDate']=stamp(5)
        self.links[KI1]=[link(KI1,BOX,3),link(KI1,BOX,9,'DISAGGREGATION')]
        self.assertEqual([s.number for s in self.run_search()[KI1]],['DEMO-1','OLD'])

    def test_nested_shipment_document_only_on_leaf_event(self):
        self.links[KI1]=[link(KI1,BOX,3)]
        self.links[BOX]=[link(BOX,PAL,4)]
        self.docs['d1']=document(PAL)
        self.assertTrue(self.run_search()[KI1])
        self.links[BOX].append(link(BOX,PAL,8,'DISAGGREGATION'))
        self.assertFalse(self.run_search()[KI1])

    def test_no_doc_when_history_cis_is_different(self):
        self.moves[KI1]=[movement(KI2)]
        self.assertFalse(self.run_search()[KI1])
        self.assertIn('Неполные данные',self.report.marks[0]['shipment_notes'])
