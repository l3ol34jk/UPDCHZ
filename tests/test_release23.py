from datetime import date
from pathlib import Path
import tempfile
import unittest
from openpyxl import load_workbook
from gismt_batch import check_batch, parse, cells
from gismt_sources import read_sources
from gismt_tk import save_result_xlsx, report_name
from gismt_history import load_history, history_rows
from gismt_shipments import Shipment, lookup_shipments
from test_gismt_bridge import KI1, KI2, KI3, BOX, item, make_reader, Resp
from test_release22 import export


class Release23(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)

    def test_source_tabs_without_history(self):
        for number, filename, codes in [('D-101', 'unrelated', (KI1, BOX)),
                                         ('D-102', 'other', (KI1,))]:
            tags = ''.join(f'<КИЗ>{c}</КИЗ>' if c.startswith('01') else
                           f'<ИдентТрансУпак>{c}</ИдентТрансУпак>' for c in codes)
            (self.root / (filename+'.xml')).write_text(
                f'<Файл><СвСчФакт НомерДок="{number}"><СвПокуп><ИдСв>'
                '<СвЮЛУч НаимОрг="ООО Демо" ИННЮЛ="1111111111"/>'
                f'</ИдСв></СвПокуп></СвСчФакт><НомСредИдентТов>{tags}</НомСредИдентТов></Файл>',
                encoding='utf-8')
        paths = []
        export(self.root,on_saved=paths.append)
        self.assertEqual(paths[0].name, 'ООО Демо.xlsx')
        sources = read_sources(paths[0])
        self.assertEqual({g['number'] for g in sources}, {'D-101','D-102'})
        self.assertEqual({g['name'] for g in sources}, {'ООО Демо'})
        reader, http = make_reader({BOX:item(BOX,child=[KI1,KI2],has_children=True),
                                     KI1:item(KI1), KI2:item(KI2), KI3:item(KI3)})
        report = check_batch(reader,[BOX,KI1,KI3],sources=sources)
        self.assertFalse(any('/history' in url for _,url in http.calls))
        self.assertEqual(report_name(report), date.today().strftime('ООО Демо от %d.%m.%Y.xlsx'))
        target = self.root/'checked.xlsx'
        save_result_xlsx(report,target)
        wb=load_workbook(target)
        self.addCleanup(wb.close)
        self.assertEqual(set(wb.sheetnames),{'D-101','D-102','Без УПД'})
        def codes(sheet):
            return {c.value for c in wb[sheet]['B'][2:] if c.value}
        self.assertEqual(codes('D-101'), {BOX,KI1,KI2})
        self.assertEqual(codes('D-102'), {KI1})
        self.assertEqual(codes('Без УПД'), {KI3})
        self.assertEqual(set.union(*(codes(n) for n in wb.sheetnames)),{BOX,KI1,KI2,KI3})
        self.assertEqual(wb.active.title,wb.sheetnames[0])
        actual, errors, repeats = parse(cells(target))
        self.assertEqual(set(actual), {BOX,KI1,KI2,KI3})
        self.assertEqual((errors,repeats),([],0))
        report.shipments_enabled=True
        report.marks[0]['shipments']=[Shipment('D-101','2026-12-10','Демо','1111111111',doc_id='internal')]
        save_result_xlsx(report,target)
        mixed=load_workbook(target)
        self.addCleanup(mixed.close)
        self.assertEqual(set(mixed.sheetnames),{'D-101','D-102','Без УПД'})
        self.assertEqual(mixed['D-101']['I2'].value,'Вложенность КИТУ')
        self.assertTrue(any(c.value=='D-101' for c in mixed['D-101']['F']))
        actual, errors, repeats = parse(cells(target))
        self.assertEqual(set(actual), {BOX,KI1,KI2,KI3})
        self.assertFalse(errors or repeats)

    def test_single_source_filename_and_actual_number(self):
        group = dict(number='001', label='archive', name='Демо', inn='1111111111', codes={KI1})
        reader,_ = make_reader({KI1:item(KI1)})
        report = check_batch(reader,[KI1],sources=[group])
        self.assertEqual(report_name(report), date.today().strftime('001 от %d.%m.%Y.xlsx'))
        save_result_xlsx(report,self.root/'checked.xlsx')
        wb=load_workbook(self.root/'checked.xlsx')
        self.addCleanup(wb.close)
        self.assertEqual(wb.sheetnames,['001'])
        self.assertIn('Исходный УПД: 001',wb['001']['A1'].value)

    def test_history_reuses_search_cache_and_order(self):
        reader,http=make_reader({KI1:item(KI1)})
        original=http.post
        events=[
            dict(cis=KI1,operationDate='2026-12-20T12:00:00+03:00', status='RETIRED',
                 ownerName='Получатель',ownerInn='1111111111',docId='internal-2'),
            dict(cis=KI1,operationDate='2026-12-10T12:00:00+03:00',status='INTRODUCED'),
            dict(cis=KI1,status='APPLIED')]
        calls=[]
        def post(url,**kwargs):
            if url.endswith('/history'):
                calls.append(kwargs['params']['cis'])
                return Resp(events)
            if url.endswith('/history/list'):
                return Resp({'cisAggregation':[]})
            return original(url,**kwargs)
        http.post=post
        report=check_batch(reader,[KI1])
        lookup_shipments(reader,report,lambda _:None)
        report.marks[0]['shipments']=[Shipment('001','2026-12-20','Демо','1111111111',doc_id='internal-2')]
        rows=list(history_rows(report,KI1,load_history(reader,report,KI1)))
        self.assertEqual(calls,[KI1])
        self.assertEqual(rows[1][4:6],('001','internal-2'))
        self.assertEqual(rows[2][0],'Дата не указана')
        self.assertLess(rows[0][0],rows[1][0])
        self.assertEqual(rows[1][-1],'bad')
        save_result_xlsx(report,self.root/'history.xlsx')
        wb=load_workbook(self.root/'history.xlsx')
        self.addCleanup(wb.close)
        self.assertFalse(any('История' in name for name in wb.sheetnames))

    def test_history_wrong_code_rejected(self):
        reader,http=make_reader({KI1:item(KI1)})
        report=check_batch(reader,[KI1])
        http.post=lambda *args,**kwargs: Resp([dict(cis=KI2)])
        with self.assertRaises(ValueError):
            load_history(reader,report,KI1)
