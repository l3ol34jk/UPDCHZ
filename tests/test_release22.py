from datetime import date
from pathlib import Path
import runpy
import tempfile
import unittest
import zipfile

from openpyxl import load_workbook
from gismt_tk import report_name, save_result_xlsx
from gismt_batch import check_batch, parse, cells
from gismt_shipments import Shipment
from report_names import excel_filename
from test_gismt_bridge import KI1, KI2, KI3, item, make_reader

export = runpy.run_path(str(Path(__file__).resolve().parents[1] / 'UPDCHZ.pyw'))['export']


def sale(number, key, company='ООО «Демо»', inn='2222222222'):
    return Shipment(number, '2026-12-10', company, inn, doc_id=key)


class Tabs(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)
        codes = [KI1,KI2,KI3]
        reader, _ = make_reader({c:item(c) for c in codes})
        self.report = check_batch(reader,codes)
        self.report.shipments_enabled = True
        self.one = sale('00001', 'a')
        self.two = sale('00002', 'b')
        for mark in self.report.marks:
            mark['shipments'] = [self.one]

    def save(self):
        self.target = self.dir / report_name(self.report)
        save_result_xlsx(self.report,self.target)
        wb = load_workbook(self.target)
        self.addCleanup(wb.close)
        return wb

    def test_one(self):
        wb = self.save()
        self.assertEqual(self.target.name,date.today().strftime('00001 от %d.%m.%Y.xlsx'))
        self.assertEqual(wb.sheetnames,['Проверка КМ','00001'])
        self.assertEqual(wb.active['F3'].hyperlink.location,"'00001'!A1")
        self.assertEqual(wb['00001']['A1'].hyperlink.location,"'Проверка КМ'!A1")
        self.assertEqual(wb['00001'].auto_filter.ref,'A2:H5')

    def test_multiple_and_missing(self):
        self.report.marks[0]['shipments'].append(self.two)
        self.report.marks[2]['shipments'] = []
        self.report.marks[2]['shipment_notes'] = ['Нет доступа']
        wb = self.save()
        self.assertEqual(self.target.name,date.today().strftime('ООО «Демо» от %d.%m.%Y.xlsx'))
        self.assertEqual(wb.sheetnames,['Проверка КМ','00001','00002','Без УПД'])
        self.assertEqual([x.value for x in wb['00001']['A'][2:]],[KI1,KI2])
        self.assertEqual([x.value for x in wb['00002']['A'][2:]],[KI1])
        self.assertEqual(wb['Без УПД']['A3'].value, KI3)
        self.assertEqual(wb['Без УПД']['F3'].value,'Нет доступа')
        self.assertEqual(parse(cells(self.target)),([KI1,KI2,KI3],[],0))

    def test_same_number_different_documents_and_buyers(self):
        self.report.marks[1]['shipments'] = [sale('00001','c','Другой','3333333333')]
        wb = self.save()
        self.assertTrue(self.target.name.startswith('Несколько контрагентов '))
        self.assertEqual(wb.sheetnames,['Проверка КМ','00001','00001 (2)'])
        self.assertEqual(wb['00001 (2)']['H3'].value,'Другой')

    def test_long_unsafe_and_reserved_names(self):
        numbers = ['D/1:ка','D?1*ка',"Д'"+'Я'*56]
        for i,mark in enumerate(self.report.marks):
            mark['shipments']=[sale(numbers[i], str(i))]
        wb=self.save()
        self.assertEqual(wb.sheetnames[1:3],['D_1_ка','D_1_ка (2)'])
        self.assertLessEqual(len(wb.sheetnames[-1]),31)
        self.assertEqual(wb.worksheets[-1]['F3'].value,numbers[-1])
        self.assertIn("Д''",wb.active['F5'].hyperlink.location)
        self.assertEqual(excel_filename([('CON','','')]),'_CON.xlsx')
        self.assertEqual(excel_filename([('D/1:ка','','')]),'D_1_ка.xlsx')

    def test_nothing_confirmed(self):
        for mark in self.report.marks:
            mark['shipments']=[]
        wb=self.save()
        self.assertEqual(wb.sheetnames,['Проверка КМ','Без УПД'])
        self.assertEqual(self.target.name,date.today().strftime('Проверка КМ от %d.%m.%Y.xlsx'))

    def xml(self, number):
        return (f'<Файл><Документ><СвСчФакт НомерСчФ="{number}">'
                '<СвПокуп><ИдСв><СвЮЛУч НаимОрг="Покупатель" ИННЮЛ="1111111111"/></ИдСв></СвПокуп>'
                '<СвПрод><ИдСв><СвЮЛУч НаимОрг="Продавец" ИННЮЛ="2222222222"/></ИдСв></СвПрод>'
                f'</СвСчФакт><НомСредИдентТов><КИЗ>{KI1}</КИЗ></НомСредИдентТов></Документ></Файл>')

    def test_zip_name_and_collision(self):
        with zipfile.ZipFile(self.dir/'demo.zip','w') as archive:
            archive.writestr('ON_NSCHFDOPPR_DEMO.xml', self.xml('D/42'))
        old = self.dir/'D_42.xlsx'
        old.write_bytes(b'original')
        results=[]
        export(self.dir,on_saved=results.append)
        self.assertEqual(results[0].name, 'D_42_2.xlsx')
        self.assertEqual(old.read_bytes(),b'original')
        self.assertEqual(parse(cells(results[0],upd_only=True)),([KI1],[],0))

    def test_xml_counterparty(self):
        for i in range(2):
            (self.dir/f'{i}.xml').write_text(self.xml(f'D-{i}'),encoding='utf-8')
        results=[]
        for inn in ('2222222222','1111111111'):
            export(self.dir,our_inn=inn,on_saved=results.append)
        self.assertEqual([f.name for f in results],['Покупатель.xlsx','Продавец.xlsx'])
