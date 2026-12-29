import unittest
from test_gismt_bridge import KI1,KI2,BOX,PAL,Resp,item,make_reader
from test_shipments import movement,link
from gismt_history import load_history_view,history_notice
from gismt_batch import check_batch
from history_operations import PACK,UNPACK


class Operations(unittest.TestCase):
    def setUp(self):
        self.reader,http=make_reader({KI1:item(KI1,productName='Демо',packageType='UNIT',productGroup='radio')})
        self.report=check_batch(self.reader,[KI1])
        self.events=[movement(KI1,status='INTRODUCED',parent=BOX)]
        self.changes=[link(KI1,BOX,10)]
        self.count=0
        self.kind='AGGREGATION_DOCUMENT'
        def post(url,**kw):
            if url.endswith('/history/list'):
                self.count+=1
                return Resp({'cisAggregation':self.changes})
            return Resp(self.events)
        http.post=post
        http.get=lambda *a,**k:Resp([dict(number='d1',type=self.kind,status='CHECKED_OK',
                                       senderInn='1234567890',senderName='Демо')])

    def rows(self):
        return load_history_view(self.reader,self.report,KI1)

    def test_exact_merge_and_cache(self):
        rows=self.rows()
        self.assertEqual(len(rows),1)
        r=rows[0]
        self.assertEqual(r.operation,PACK)
        self.assertEqual(r.package,BOX)
        self.assertIn(BOX,r.participants)
        self.assertIn('15:00:00 МСК',r.moment)
        self.assertIn('Демо',r.product)
        self.assertIn('Отправитель документа: Демо',r.details)
        self.assertEqual(r.doc_id,'d1')
        self.assertEqual(rows,self.rows())
        self.assertEqual(self.count,1)

    def test_repack_and_status(self):
        self.changes.extend([link(KI1,BOX,11,'DISAGGREGATION'),link(KI1,PAL,11)])
        rows=self.rows()
        self.assertEqual([r.operation for r in rows],[PACK,UNPACK,PACK])
        self.assertIn(BOX+' → '+PAL,rows[-1].participants)
        self.assertEqual(history_notice('INTRODUCED',rows),'')

    def test_local_time(self):
        self.changes[0]['operationDate']='2026-12-10 15:00:00'
        rows=self.rows()
        self.assertEqual(len(rows),2)
        self.assertTrue(any(r.moment=='10.12.2026 15:00:00' for r in rows))

    def test_no_invented_payment_or_parent(self):
        self.events=[dict(cis=KI1,status='EMITTED')]*2
        self.changes=[link(KI2,BOX,10)]
        rows=self.rows()
        self.assertTrue(self.report.packing_warning)
        self.assertTrue(all(not r.package and r.operation!='Оплата' for r in rows))
        self.assertEqual(len(rows),2)

    def test_explicit_operation(self):
        self.events=[dict(cis=KI1,status='EMITTED',operationType='PAYMENT')]
        self.changes=[]
        self.assertEqual(self.rows()[0].operation,'Оплата')
