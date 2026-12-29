from test_gismt_bridge import unittest,Mock,make_reader,sscc,item,KI1,KI2,BOX,Resp,TrueApiReader
from gismt_batch import check_batch, cells, parse
from gismt_tk import save_result_xlsx
from tempfile import TemporaryDirectory
from pathlib import Path
from unittest.mock import patch
import threading
import openpyxl

class Release(unittest.TestCase):
    def test_bulk(self):
        records={}
        roots=[sscc(i+10000) for i in range(100)]
        for i,box in enumerate(roots):
            children=[KI1+'Z'+str(i*20+j) for j in range(20)]
            records[box]=item(box,child=children,has_children=True)
            records.update({k:item(k) for k in children})
        reader,http=make_reader(records)
        gate=threading.Barrier(2)
        original=http.post
        sizes=[]
        def post(url,**kw):
            if 'cises/info' in url:
                sizes.append(len(kw['json']))
                if sizes[-1]==1000:
                    gate.wait(4)
            return original(url,**kw)
        http.post=post
        progress=[]
        result=check_batch(reader,roots,progress.append)
        self.assertEqual(sizes,[100,1000,1000])
        self.assertEqual((len(result.marks),len(result.packages)),(2000,100))
        self.assertEqual(len(set(m['km'] for m in result.marks)),2000)
        self.assertTrue(progress[-1].startswith('100%'))
        print('Bulk:',sizes,'time:',round(result.elapsed,3))

    def test_report_and_import(self):
        other='011123456789012821ABC'
        reader,_=make_reader({BOX:item(BOX,child=[KI1,KI2,other],has_children=True),
            KI1:item(KI1,productName='Лампа Т8'),KI2:item(KI2,productName='-'),other:item(other)})
        report=check_batch(reader,[BOX])
        with TemporaryDirectory() as d:
            f=Path(d)/'test.xlsx'
            save_result_xlsx(report,f)
            wb=openpyxl.load_workbook(f)
            s=wb.active
            self.assertEqual(s.max_column,5)
            self.assertEqual([s[f'C{i}'].value for i in (4,5,6,7)],[None,KI1[3:16],KI2[3:16],other[2:16]])
            self.assertEqual([s[f'D{i}'].value for i in (4,5,6,7)],[None,'Лампа Т8','Лампа Т8','Не найдено'])
            self.assertEqual(s['D7'].fill.fgColor.rgb[-6:],'FFEDBE')
            wb.close()
            self.assertEqual(parse(cells(f)),([BOX,KI1,KI2,other],[],0))

    def test_retry(self):
        reader,http=make_reader({})
        reader.auth.token()
        http.post=Mock(side_effect=[Resp({},429),TimeoutError(),Resp([item(KI1)])])
        with patch('gismt_bridge.time.sleep'):
            self.assertTrue(reader.read([KI1])[KI1].status)
        self.assertTrue(reader.throttled)
        self.assertEqual(http.post.call_count,3)

    def test_reuse_login_fresh_codes(self):
        reader,http=make_reader({KI1:item(KI1)})
        check_batch(reader,[KI1])
        http.records[KI1]=item(KI1,status='RETIRED')
        report=check_batch(TrueApiReader(reader.auth),[KI1])
        self.assertEqual(report.marks[0]['status'],'RETIRED')
        self.assertEqual(sum('auth/key' in url for _,url in http.calls),1)

    def test_concurrent_expiry(self):
        reader,http=make_reader({})
        _,gen=reader.auth.authorized()
        from concurrent.futures import ThreadPoolExecutor
        with ThreadPoolExecutor(2) as pool:
            self.assertEqual([g for tok,g in pool.map(reader.auth.authorized,[gen,gen])],[2,2])
        self.assertEqual(sum('auth/key' in url for _,url in http.calls),2)
