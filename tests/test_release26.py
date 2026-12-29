"""Release-specific lifecycle and low-cost launch notification tests."""
import os
import sys
import time
import unittest
from pathlib import Path
from unittest.mock import patch
from gismt_history import load_history_view, history_notice, HistoryRow
from gismt_batch import check_batch
from test_gismt_bridge import KI1, item, make_reader, Resp
from test_shipments import document


class History26(unittest.TestCase):
    def get_rows(self,events,docs=None):
        reader,http=make_reader({KI1:item(KI1,status='RETIRED')})
        oldpost,oldget=http.post,http.get
        def post(url,**kw):
            if url.endswith("/history/list"):
                return Resp({"cisAggregation":[]})
            return Resp(events) if url.endswith('/history') else oldpost(url,**kw)
        def get(url,**kw):
            return (docs or Resp({},403)) if '/doc/' in url else oldget(url,**kw)
        http.post,http.get=post,get
        report=check_batch(reader,[KI1])
        rows=load_history_view(reader,report,KI1)
        self.assertEqual(len(rows),len(events))
        self.assertEqual(report.marks[0]['status'],'RETIRED')
        return rows

    def event(self,status,day,**kwargs):
        return dict(cis=KI1,status=status,operationDate=f'2026-10-{day:02d}T12:00:00Z',**kwargs)

    def test_partial_history(self):
        events=[self.event(s,day) for day,s in enumerate(
            ('EMITTED','EMITTED','APPLIED','APPLIED','APPLIED','APPLIED','APPLIED','INTRODUCED'),1)]
        rows=self.get_rows(events)
        self.assertEqual(rows[-1].operation,'В обороте')
        self.assertIn('не отражает текущий статус',history_notice('RETIRED',rows))
        self.assertNotIn('Вывод из оборота',[r.operation for r in rows])

    def test_retired_linked_to_upd_stays_red(self):
        events=[self.event('INTRODUCED',1),self.event('RETIRED',2,docId='DEMO-UPD',turnoverType='SELLING')]
        rows=self.get_rows(events,Resp([dict(number='DEMO-UPD',**document(KI1,number='DEMO-01'))]))
        last=rows[-1]
        self.assertEqual(last.color,'bad')
        self.assertEqual(last.operation,'Вывод из оборота')
        self.assertEqual(last.number,'DEMO-01')
        self.assertIn('→',last.participants)
        self.assertEqual(last.status_code,'RETIRED')
        self.assertFalse(history_notice('RETIRED',rows))

    def test_denied_withdrawal_document(self):
        rows=self.get_rows([self.event('RETIRED',2,docId='DEMO-DENIED')])
        self.assertEqual(rows[0].color,'bad')
        self.assertFalse(history_notice('RETIRED',rows))

    def test_undated_and_conflicting(self):
        first=self.event('INTRODUCED',1)
        rows=self.get_rows([first,dict(cis=KI1,status='RETIRED')])
        self.assertIn('Последнее датированное событие',history_notice('RETIRED',rows))
        rows=self.get_rows([first,self.event('RETIRED',1)])
        self.assertIn('неоднозначен',history_notice('RETIRED',rows))
        rows=self.get_rows([dict(cis=KI1,status='RETIRED')])
        self.assertIn('нет датированных событий',history_notice('RETIRED',rows))
        self.assertIn('Нет доступных событий',history_notice('RETIRED',[]))
        self.assertFalse(history_notice('IN_CIRCULATION',self.get_rows([first])))


@unittest.skipUnless(sys.platform=='win32' or os.environ.get('DISPLAY'),'Tk display required')
class Splash26(unittest.TestCase):
    def test_nonblocking_once_and_auto_close(self):
        import base64
        import tkinter as tk
        from fluent_ui import install_fluent
        from app_identity import show_splash, Splash
        root=tk.Tk()
        try:
            install_fluent(root)
            root.geometry('700x680')
            root.update()
            ico=base64.b64encode((Path(__file__).resolve().parents[1]/'upd.ico').read_bytes()).decode()
            splash=show_splash(root,ico)
            self.assertIsNotNone(splash.photo)
            self.assertIsNone(splash.grab_current())
            self.assertIsNone(show_splash(root,ico))
            self.assertEqual(splash._duration,3)
            done=[]
            root.after(100,lambda:done.append(True))
            end=time.monotonic()+5
            while splash.winfo_exists():
                root.update()
                time.sleep(.025)
                self.assertLess(time.monotonic(),end)
            self.assertTrue(done)
            self.assertTrue(root.winfo_exists())
            # Closing the root while animation is running cancels the Tk callback.
            short=Splash(root,ico,duration_ms=350)
            root.update()
            short.destroy()
            root.update()
        finally:
            root.destroy()
