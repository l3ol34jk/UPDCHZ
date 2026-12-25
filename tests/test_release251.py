"""Regression for responsive status rows, large data and no duplicate Excel sheet."""
import os
import sys
import time
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from openpyxl import load_workbook
from test_gismt_bridge import make_reader,item
from gismt_batch import check_batch,parse,cells
from gismt_tk import save_result_xlsx


class LargeReport(unittest.TestCase):
    def test_bulk_load_and_roundtrip(self):
        for size in (100,1000,5000,10000):
            with self.subTest(size=size), TemporaryDirectory() as d:
                codes=[f'010123456789012821DEMO{i:06d}' for i in range(size)]
                groups=[dict(number='DEMO-001',label='archive',name='Демо',
                             inn='',codes=set(codes))]
                reader,http=make_reader({code:item(code) for code in codes})
                before=time.monotonic()
                report=check_batch(reader,codes,sources=groups)
                checked=time.monotonic()
                path=Path(d)/'result.xlsx'
                save_result_xlsx(report,path)
                exported=time.monotonic()
                wb=load_workbook(path,read_only=True)
                self.assertEqual(wb.sheetnames,['DEMO-001'])
                wb.close()
                actual,errors,repeats=parse(cells(path))
                self.assertEqual(set(actual),set(codes))
                self.assertFalse(errors or repeats)
                self.assertEqual(len(report.marks),size)
                print(f'2.5.1 synthetic {size}: check={checked-before:.3f}s export={exported-checked:.3f}s')


@unittest.skipUnless(sys.platform=='win32' or os.environ.get('DISPLAY'),'Tk display required')
class StatusScale(unittest.TestCase):
    def test_native_rows_at_four_scales(self):
        import tkinter as tk
        from fluent_ui import install_fluent
        from status_panel import StatusPanel
        for scale in (1,1.25,1.5,2):
            with self.subTest(scale=scale):
                root=tk.Tk()
                try:
                    root.tk.call('tk','scaling',scale*96/72)
                    install_fluent(root)
                    panel=StatusPanel(root)
                    panel.pack(fill='both',expand=True)
                    panel.set_totals([10000,500,7000,1000,2000,300,100,100])
                    root.update_idletasks()
                    root.geometry(f'{max(panel.winfo_reqwidth(),640)}x{panel.winfo_reqheight()}')
                    root.update()
                    self.assertEqual(len(panel.names),3)
                    for a,b in zip(panel.names,panel.names[1:]):
                        self.assertLessEqual(a.winfo_y()+a.winfo_height(),b.winfo_y())
                    for a,b in zip(panel.names,panel.counts):
                        self.assertGreaterEqual(a.winfo_height(),a.winfo_reqheight())
                        self.assertGreaterEqual(b.winfo_height(),b.winfo_reqheight())
                        self.assertLessEqual(b.winfo_y()+b.winfo_height(),panel.winfo_height())
                    self.assertEqual(panel.counts[-1].cget('text'),'2000  |  100')
                finally:
                    root.destroy()
