import os
import time
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from openpyxl import Workbook, load_workbook
from gismt_bridge import clean_code, normalize_code
from gismt_batch import parse
from comparison import from_text, load_files, sheet_names, compare, export_comparison
from test_gismt_bridge import KI1, KI2, KI3, BOX, Resp, make_reader, item
import test_shipments
from gismt_shipments import lookup_shipments

PREFIX='010123456789012821'
SERIAL='5Demo91EE1292+?ABCxy'
FULL=PREFIX+SERIAL
KEY='91EE1292'
SIG='Z'*43+'='


class Crypto27(unittest.TestCase):
    def test_tail_formats(self):
        for suffix in (KEY+SIG,'\x1d91EE12\x1d92'+SIG, '<GS>91EE12<GS>92'+SIG,
                       '91EE12\x1d92'+SIG, '(91)EE12(92)'+SIG):
            with self.subTest(suffix=suffix[:16]):
                self.assertEqual(normalize_code(FULL+suffix),(FULL,True))
        self.assertEqual(clean_code('(01)01234567890128(21)'+SERIAL+'(91)EE12(92)'+SIG),FULL)
        stats={}
        self.assertEqual(parse([FULL+KEY+SIG+'\n'+FULL+'\n'+BOX],stats),([FULL,BOX],[],1))
        self.assertEqual(stats,dict(loaded=3,removed=1))
        self.assertEqual(normalize_code(FULL),(FULL,False))
        self.assertEqual(clean_code(BOX+'2003'),BOX+'2003')

    def test_short_serial_not_cut(self):
        code=PREFIX+'A91EE1292ABCDE'
        self.assertEqual(clean_code(code),code)
        self.assertEqual(clean_code(PREFIX+'SHORT91EE12\x1d92'+SIG),PREFIX+'SHORT')
        self.assertEqual(clean_code(PREFIX+'SHORT91EE1292'+'A'*86+'=='),PREFIX+'SHORT')
        with self.assertRaises(ValueError):
            clean_code(FULL+KEY+'x'*12)
        with self.assertRaises(ValueError):
            clean_code(PREFIX+'SHORT91EE12\x1d92'+'x'*12)


class Compare27(unittest.TestCase):
    def test_multisheet_and_sources(self):
        with TemporaryDirectory() as d:
            path=Path(d)/'dummy.xlsx'
            wb=Workbook()
            s=wb.active; s.title='DEMO-UPD1'
            s.append(['ИдентТрансУпак','КИЗ'])
            s.append([BOX,FULL+KEY+SIG])
            s.append([None,KI2])
            s2=wb.create_sheet('DEMO-UPD2')
            s2.append(['ИдентТрансУпак','КИЗ'])
            s2.append([None,FULL])
            s2.append([None,KI3])
            s2.append([123456789012345678,None]) # Excel numbers must never become codes
            s3=wb.create_sheet('Проверка дублей')
            s3.append([KI1])
            wb.save(path); wb.close()
            names=sheet_names(path)
            self.assertEqual(names,['DEMO-UPD1','DEMO-UPD2'])
            left=load_files({str(path):names})
            self.assertEqual((len(left.codes),left.repeats,left.removed,left.invalid),(4,1,1,1))
            self.assertEqual(set(left.codes[FULL]),{'dummy.xlsx / DEMO-UPD1','dummy.xlsx / DEMO-UPD2'})
            self.assertEqual(len(load_files({str(path):['DEMO-UPD1']}).codes),3)
            txt=Path(d)/'fact.txt'
            txt.write_text(FULL+'\n'+KI2+'\n'+KI1+'\n'+KI1,encoding='utf-8')
            right=load_files({str(txt):[None]})
            report=compare(left,right)
            self.assertEqual((report.common,report.left_only,report.right_only),(2,2,1))
            self.assertEqual(report.kiz,(2,1,1))
            self.assertEqual(report.kitu,(0,1,0))
            out=Path(d)/'result.xlsx'
            export_comparison(report,out)
            result=load_workbook(out)
            try:
                ws=result.active
                self.assertEqual(ws.auto_filter.ref,'A3:H8')
                self.assertEqual(result.sheetnames,['Сравнение КМ','Пропущенные значения'])
                rows={row[1]:row for row in ws.iter_rows(min_row=4,values_only=True)}
                self.assertEqual(rows[FULL][3:5],(2,1))
                self.assertIn('DEMO-UPD2',rows[FULL][5])
                self.assertEqual(rows[KI1][0],'Только по факту')
                self.assertEqual(rows[BOX][0],'Только в УПД')
                self.assertEqual(ws['B4'].data_type,'s')
            finally:
                result.close()

    def test_case_and_literal_data(self):
        # No flattening/guessing, no case-folding.
        a=from_text(PREFIX+'ABC\n'+PREFIX+'ABc\n'+BOX)
        b=from_text(PREFIX+'ABC\n'+PREFIX+'ABC')
        result=compare(a,b)
        self.assertEqual((result.common,result.left_only,result.right_only),(1,2,0))
        self.assertEqual(b.repeats,1)

    def test_100k_compare_and_10k_export(self):
        n=100_000
        before=time.monotonic()
        left=from_text('\n'.join(PREFIX+f'DEMO{i:06d}' for i in range(n)))
        right=from_text('\n'.join(PREFIX+f'DEMO{i:06d}' for i in range(500,n+500)))
        prepared=time.monotonic()
        result=compare(left,right)
        elapsed=time.monotonic()-prepared
        self.assertEqual((result.common,result.left_only,result.right_only),(n-500,500,500))
        print(f'2.7 synthetic comparison {n} + {n}: normalize {prepared-before:.3f}s compare {elapsed:.3f}s')
        with TemporaryDirectory() as d:
            small=from_text('\n'.join(PREFIX+f'DEMO{i:06d}' for i in range(10_000)))
            out=Path(d)/'compare.xlsx'
            before=time.monotonic()
            export_comparison(compare(small,small),out)
            print(f'2.7 comparison export 10000: {time.monotonic()-before:.3f}s')
            wb=load_workbook(out,read_only=True)
            self.assertEqual(sum(1 for _ in wb.active.values),10003)
            wb.close()


class Shipment27(unittest.TestCase):
    def test_404_cached_per_document_and_diagnostics(self):
        fixture=test_shipments.Shipments()
        fixture.setUp()
        fixture.docs['d1']=Resp({'error_message':'private data not logged'},404)
        lookup_shipments(fixture.reader,fixture.report,lambda x:None)
        self.assertEqual(fixture.got,[('d1',1)])
        self.assertIn('Получение УПД (6.3): HTTP 404',fixture.report.warnings)
        self.assertNotIn('private data',str(fixture.report.warnings))
        self.assertEqual(fixture.report.marks[0]['status'],'INTRODUCED')

    def test_404_empty_history_vs_generic(self):
        for data,expected in [({'error_message':'Не найдены операции по запрашиваемому КИ'},False),({},True)]:
            reader,http=make_reader({KI1:item(KI1)})
            orig=http.post
            def post(url,**kw):
                if url.endswith('/history'):
                    return Resp(data,404)
                if url.endswith('/history/list'):
                    return Resp({'cisAggregation':[]})
                return orig(url,**kw)
            http.post=post
            from gismt_batch import check_batch
            report=check_batch(reader,[KI1])
            lookup_shipments(reader,report,lambda x:None)
            self.assertEqual(bool(report.marks[0]['shipment_notes']),expected)
