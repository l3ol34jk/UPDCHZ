import os
import sys
import time
from threading import Event
import unittest
from tempfile import TemporaryDirectory
from unittest.mock import patch


@unittest.skipUnless(sys.platform == 'win32' or os.environ.get('DISPLAY'), 'Tk display required')
class Panel(unittest.TestCase):
    def test_check_and_invalidate(self):
        import tkinter as tk
        from tkinter import ttk
        from gismt_tk import build_gismt_panel
        from test_gismt_bridge import KI1, item, make_reader, Resp
        reader, http = make_reader({KI1:item(KI1)})
        gate = Event()
        history_calls = []
        old = http.post
        http.close = lambda: None
        def post(url, **kwargs):
            if url.endswith('/history'):
                history_calls.append(kwargs['params']['cis'])
                if not gate.wait(8):
                    raise TimeoutError('No UI response')
                return Resp([])
            if url.endswith('/history/list'):
                return Resp({'cisAggregation':[]})
            return old(url, **kwargs)
        http.post = post
        root = tk.Tk()
        self.addCleanup(root.destroy)
        root.withdraw()
        ttk.Style(root).configure('Title.TLabel',foreground='green')
        certs = [dict(thumbprint='DEMO',subject='Demo')]
        def descendants(parent):
            for child in parent.winfo_children():
                yield child
                yield from descendants(child)
        def until(predicate):
            deadline = time.monotonic() + 8
            while not predicate():
                root.update()
                time.sleep(.02)
                self.assertLess(time.monotonic(), deadline)
        with TemporaryDirectory() as d, patch.dict(os.environ, {'LOCALAPPDATA':d}), \
                patch('gismt_tk.list_certificates',return_value=certs), \
                patch('gismt_tk.AuthSession',return_value=reader.auth):
            _,_,busy = build_gismt_panel(root)
            items = list(descendants(root))
            combo = next(w for w in items if isinstance(w,ttk.Combobox))
            until(lambda: combo.current() == 0)
            widgets = {w.cget('text'):w for w in items if isinstance(w,(ttk.Button,ttk.Checkbutton))}
            option = widgets['Определить УПД отгрузки']
            save = widgets['Сохранить в Excel']
            self.assertFalse(option.instate(['selected']))
            next(w for w in items if type(w) is ttk.Entry).insert(0,reader.auth.inn)
            next(w for w in items if isinstance(w,tk.Text) and str(w.cget('state'))=='normal').insert('1.0',KI1)
            root.update()
            option.invoke()
            widgets['Проверить коды'].invoke()
            self.assertTrue(busy())
            until(lambda: widgets['Остановить поиск УПД'].winfo_manager() == 'pack')
            self.assertTrue(option.instate(['disabled']))
            gate.set()
            until(lambda:not busy())
            self.assertTrue(save.instate(['!disabled']))
            from openpyxl import load_workbook
            target = os.path.join(d, 'test.xlsx')
            with patch('gismt_tk.filedialog.asksaveasfilename', return_value=target):
                save.invoke()
                until(lambda:not busy())
            wb = load_workbook(target)
            self.assertEqual(wb.active['A3'].value, KI1)
            self.assertEqual(wb.active['F3'].value, 'Сведения об отгрузках отсутствуют')
            wb.close()
            widgets['История движения КИЗ'].invoke()
            until(lambda:not busy())
            self.assertEqual(history_calls, [KI1])
            from gismt_history_table import HistoryTable
            table = next(w for w in items if isinstance(w,HistoryTable))
            self.assertIn('Доступных событий нет',table.message.get())
            self.assertTrue(save.instate(['!disabled']))
            widgets['Статусы КИЗ / КИТУ'].invoke()
            option.invoke()
            self.assertTrue(save.instate(['disabled']))
