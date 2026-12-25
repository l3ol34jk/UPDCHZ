"""Synthetic transfers, access failures, cache isolation, and visual widget checks."""
import os
import sys
import unittest
from urllib.parse import urlsplit, parse_qs, unquote
from gismt_batch import check_batch
from gismt_history import load_history_view, HistoryRow
from gismt_shipments import lookup_shipments
from test_gismt_bridge import KI1, KI2, Resp, make_reader, item
from test_shipments import document, movement, stamp, OUR, BUYER, THIRD


class History24(unittest.TestCase):
    def setUp(self):
        self.reader,self.http=make_reader({KI1:item(KI1),KI2:item(KI2)})
        self.report=check_batch(self.reader,[KI1,KI2])
        self.moves={}
        self.docs={}
        self.history_calls=[]
        self.document_calls=[]
        old_post,old_get=self.http.post,self.http.get
        def post(url,**kw):
            if url.endswith('/history'):
                code=kw['params']['cis']
                self.history_calls.append(code)
                return Resp(self.moves.get(code,[]))
            if url.endswith('/history/list'):
                return Resp({'cisAggregation':[]})
            return old_post(url,**kw)
        def get(url,**kw):
            if '/doc/' not in url:
                return old_get(url,**kw)
            parsed=urlsplit(url)
            key=unquote(parsed.path.split('/')[-2])
            params=parse_qs(parsed.query)
            self.assertEqual(params['body'],['true'])
            self.document_calls.append((key,params['limit'][0]))
            value=self.docs[key]
            if isinstance(value,Resp):
                return value
            return Resp([{'number':key,**value}])
        self.http.post,self.http.get=post,get

    def test_incoming_outgoing_and_third_party_document(self):
        self.moves[KI1]=[movement(KI1,'third',13,turnoverType='SELLING',status='INTRODUCED'),
                         movement(KI1,'mine',12,turnoverType='SELLING',status='INTRODUCED'),
                         movement(KI1,'incoming',10,turnoverType='SELLING',status='INTRODUCED')]
        self.docs['incoming']=document(KI1,seller=THIRD,buyer=OUR,input=True,number='0001')
        self.docs['mine']=document(KI1,seller=OUR,buyer=BUYER,number='0002')
        self.docs['third']=document(KI1,seller=BUYER,buyer=THIRD,number='0003')
        self.docs['incoming']['body']['sellerInfo']['name']='ООО Источник'
        self.docs['incoming']['body']['buyerInfo']['name']='ООО Получатель'
        rows=load_history_view(self.reader,self.report,KI1)
        self.assertEqual([r.number for r in rows],['0001','0002','0003'])
        self.assertEqual(rows[0].participants,'ООО Источник → ООО Получатель')
        self.assertIn('Продавец: ООО Источник (ИНН '+THIRD+')',rows[0].details)
        self.assertIn('Покупатель: ООО Получатель (ИНН '+OUR+')',rows[0].details)
        self.assertEqual(rows[0].date,'10.12.2026')
        self.assertTrue(all(r.color=='transfer' for r in rows))
        self.assertEqual(self.document_calls,[('incoming','1'),('mine','1'),('third','1')])
        self.assertFalse(getattr(self.report,'shipments_enabled',False))
        self.assertEqual(load_history_view(self.reader,self.report,KI1),rows)
        self.assertEqual(self.history_calls,[KI1])
        self.assertEqual(len(self.document_calls),3)
        self.moves[KI2]=[movement(KI2,'mine',12,turnoverType='SELLING')]
        self.assertEqual(load_history_view(self.reader,self.report,KI2)[0].number,'0002')
        self.assertEqual(len(self.document_calls),3)

    def test_no_invented_counterparty(self):
        self.moves[KI1]=[movement(KI1,'deny',1,turnoverType='SELLING',ownerInn=BUYER),
                         movement(KI1,'bad',2,turnoverType='SELLING'),
                         movement(KI1,'wrong',3,turnoverType='SELLING'),
                         movement(KI1,'nonupd',4,status='EMITTED',ownerInn=OUR),
                         dict(cis=KI1,status='RETIRED',turnoverType='SELLING')]
        self.docs['deny']=Resp({},403)
        self.docs['bad']=document(KI1,status='CANCELLED')
        self.docs['wrong']=dict(document(KI1),number='some-other-id')
        self.docs['nonupd']=document(KI1,type='LP_INTRODUCE_GOODS')
        rows=load_history_view(self.reader,self.report,KI1)
        self.assertIn('Нет доступа',rows[0].participants)
        self.assertIn('не подтверждён',rows[1].participants)
        self.assertIn('Не удалось подтвердить',rows[2].participants)
        self.assertEqual(rows[3].participants,'Владелец: ИНН '+OUR)
        self.assertEqual(rows[4].participants,'Документ передачи не указан')
        self.assertTrue(all('→' not in r.participants and r.number=='—' for r in rows))
        self.assertEqual(rows[3].color,'warn')
        self.assertEqual(rows[4].color,'bad')

    def test_reuse_verified_outgoing_no_extra_requests(self):
        self.moves[KI1]=[movement(KI1,'mine',12,turnoverType='SELLING')]
        self.docs['mine']=document(KI1,number='0002')
        self.docs['mine']['body']['sellerInfo']['name']='ООО Наше'
        lookup_shipments(self.reader,self.report,lambda _:None)
        before=list(self.document_calls)
        rows=load_history_view(self.reader,self.report,KI1)
        self.assertEqual(self.document_calls,before)
        self.assertEqual(self.history_calls,[KI1,KI2])
        self.assertEqual(rows[0].participants,'ООО Наше → ООО «Демо»')
        self.assertEqual(rows[0].number,'0002')

    def test_escaped_id_and_correction(self):
        key='test/1?#'
        self.moves[KI1]=[movement(KI1,key,12)]
        self.docs[key]=document(KI1,number='0002',type='UNIVERSAL_TRANSFER_DOCUMENT_FIX')
        self.docs[key]['body']['updFix']='2'
        r=load_history_view(self.reader,self.report,KI1)[0]
        self.assertIn('испр. 2',r.number)
        self.assertEqual(r.operation,'Передача (УПДи)')
        self.assertIn('ID документа: '+key,r.details)
        self.assertEqual(self.document_calls,[(key,'1')])


@unittest.skipUnless(sys.platform=='win32' or os.environ.get('DISPLAY'),'Tk display required')
class Design24(unittest.TestCase):
    def test_rounded_buttons_and_table(self):
        import tkinter as tk
        from tkinter import ttk
        from rounded_ui import install_rounded_buttons
        from gismt_history_table import HistoryTable, HEADERS
        root=tk.Tk()
        self.addCleanup(root.destroy)
        root.geometry('840x340')
        style=ttk.Style(root)
        style.theme_use('clam')
        install_rounded_buttons(root,style)
        actions=[]
        ttk.Button(root,text='Проверить коды',style='Green.TButton',
                   command=lambda: actions.append('called')).pack(fill='x')
        root.winfo_children()[0].invoke()
        self.assertEqual(actions,['called'])
        self.assertEqual(style.layout('Green.TButton')[0][0],'UPDRoundGreen')
        table=HistoryTable(root)
        table.pack(fill='both',expand=True)
        rows=[HistoryRow('01.12.2026','Передача','ООО Демо → ООО Альфа','001234','transfer','Демо')]
        rows*=30
        table.show_rows(rows)
        root.update_idletasks()
        root.update()
        self.assertEqual(table.rows,rows)
        self.assertEqual(len(table.row_bounds),30)
        labels=[table.header.itemcget(i,'text') for i in table.header.find_all()
                if table.header.type(i)=='text']
        self.assertEqual(tuple(labels),HEADERS)
        self.assertEqual(table.canvas.yview()[0],0.0)
        table.canvas.yview_moveto(1)
        root.update_idletasks()
        self.assertGreater(table.canvas.yview()[0],0.0)
        table._move(1)
        self.assertEqual(table.selected,0)
        table.copy()
        self.assertEqual(root.clipboard_get(),'Демо')
        table.show_message('Нет доступа')
        root.update_idletasks()
        self.assertFalse(table.rows)
        self.assertEqual(table.message.get(),'Нет доступа')
