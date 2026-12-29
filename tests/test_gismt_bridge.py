import unittest
from unittest.mock import Mock
from gismt_bridge import (clean_code, AuthSession, TrueApiReader,
                          GisMtError, PROD, SANDBOX, STATUS_RU)


def sscc(i):
    first17 = str(i).zfill(17)
    cd = (-sum(int(c) * (3 if p % 2 == 0 else 1)
               for p, c in enumerate(reversed(first17)))) % 10
    return '00' + first17 + str(cd)

CONT, PAL, BOX = sscc(123456), sscc(223456), sscc(323456)
KI1 = '010123456789012821SERIAL1'
KI2 = '010123456789012821SERIAL2'
KI3 = '010123456789012821SERIAL3'


def item(c, status='INTRODUCED', owner='1234567890', child=None, *, has_children=False, **extra):
    info = dict(cis=c, status=status, ownerInn=owner,
                ownerName='Test Owner' if owner else None, **extra)
    if has_children:
        info['child'] = child if child is not None else []
    return {'cisInfo': info}


class Resp:
    def __init__(self, value, status=200):
        self.value, self.status_code = value, status
    def raise_for_status(self):
        if self.status_code >= 400:
            raise RuntimeError(f'HTTP {self.status_code}')
    def json(self):
        return self.value


class FakeHttp:
    def __init__(self, records):
        self.records = records
        self.calls = []
    def get(self, url, **kwargs):
        self.calls.append(('GET', url))
        return Resp({'uuid':'test_uuid','data':'dGVzdA=='})
    def post(self, url, **kwargs):
        self.calls.append(('POST', url))
        if url.endswith('/auth/simpleSignIn'):
            self.login_payload = kwargs['json']
            return Resp({'token':'test.JWT'})
        if '/cises/info' in url:
            self.read_payload = kwargs['json']
            return Resp([self.records[c] for c in kwargs['json'] if c in self.records])
        raise AssertionError('unexpected network URL')


def make_reader(records):
    transport = FakeHttp(records)
    auth = AuthSession('1234567890','THUMBPRINT',base_url=SANDBOX,
                       http=transport,signer=lambda content, thumb:'signed-test')
    return TrueApiReader(auth), transport


class CodeParsingTests(unittest.TestCase):
    def test_sscc_prefix_and_checksum(self):
        self.assertEqual(clean_code(CONT),CONT)
        self.assertEqual(clean_code(CONT[2:]), CONT)
        self.assertEqual(clean_code('(00)'+CONT[2:]), CONT)
        self.assertEqual(clean_code(CONT+'2003'), CONT+'2003')

    def test_bad_sscc_control(self):
        bad = CONT[:-1] + str((int(CONT[-1])+1)%10)
        with self.assertRaises(ValueError):
            clean_code(bad)

    def test_kiz(self):
        self.assertEqual(clean_code(KI1), KI1)
        self.assertEqual(clean_code(']d2'+KI1+'\x1d91ABC'), KI1)

    def test_cyrillic_diagnostic(self):
        with self.assertRaisesRegex(ValueError, 'SFM-SCAN-041'):
            clean_code('010123456789012821АБВ')


class AuthenticationTests(unittest.TestCase):
    def test_signin_payload_and_reuse(self):
        reader, http = make_reader({})
        a = reader.auth.token()
        b = reader.auth.token()
        self.assertEqual(a,b)
        self.assertEqual(http.login_payload, {
            'uuid':'test_uuid', 'data':'signed-test',
            'inn':'1234567890','unitedToken':False})
        self.assertEqual(len([c for c in http.calls if c[1].endswith('/auth/key')]),1)

    def test_host_allowlist(self):
        with self.assertRaises(ValueError):
            AuthSession('1234567890','x',base_url='https://evil.example')


class ExpansionTests(unittest.TestCase):
    def test_nested_three_levels_distinct_status_owner(self):
        reader, http = make_reader({
            CONT:item(CONT,child=[PAL],has_children=True),
            PAL:item(PAL,child=[BOX],has_children=True),
            BOX:item(BOX,child=[KI1,KI2,KI3],has_children=True),
            KI1:item(KI1,status='INTRODUCED',owner='1111111111'),
            KI2:item(KI2,status='APPLIED',owner='2222222222'),
            KI3:item(KI3,status='RETIRED',owner='3333333333'),
        })
        result = reader.expand_sscc(CONT)
        self.assertEqual(len(result.packages),3)
        self.assertEqual(len(result.marks),3)
        self.assertEqual({x['status'] for x in result.marks},
                         {'INTRODUCED','APPLIED','RETIRED'})
        self.assertEqual({x['owner_inn'] for x in result.marks},
                         {'1111111111','2222222222','3333333333'})
        self.assertEqual(result.marks[0]['path'],[CONT,PAL,BOX])
        self.assertEqual(len([x for x in http.calls if '/cises/info' in x[1]]),4)

    def test_not_infer_status_or_owner_from_parent(self):
        reader, _ = make_reader({
            CONT:item(CONT,child=[KI1],has_children=True),
            KI1:item(KI1,status='APPLIED',owner=None),
        })
        result=reader.expand_sscc(CONT)
        self.assertEqual(result.marks[0]['status'],'APPLIED')
        self.assertIsNone(result.marks[0]['owner_inn'])
        self.assertFalse(result.marks[0]['owner_verified'])

    def test_unknown_leaf_from_missing_cis_response(self):
        reader, _ = make_reader({CONT:item(CONT,child=[KI1],has_children=True)})
        r = reader.expand_sscc(CONT)
        self.assertEqual(r.marks[0]['status'],None)
        self.assertFalse(r.marks[0]['verified'])

    def test_disaggregated_package_not_pretend_current_children(self):
        reader, _ = make_reader({CONT:item(CONT,status='DISAGGREGATION')})
        r=reader.expand_sscc(CONT)
        self.assertEqual(r.marks,[])
        self.assertEqual(r.packages[0]['status_ru'],'Расформирован')
        self.assertTrue(r.warnings)

    def test_cycle_is_detected(self):
        reader, _ = make_reader({
            CONT:item(CONT,child=[PAL],has_children=True),
            PAL:item(PAL,child=[CONT],has_children=True),
        })
        r=reader.expand_sscc(CONT)
        self.assertTrue(any('Циклическ' in x for x in r.warnings))

    def test_status_not_transferred_from_different_code(self):
        reader, _=make_reader({KI1:item(KI2,status='INTRODUCED')})
        r=reader.read([KI1])
        self.assertIsNone(r[KI1].status)

    def test_extended_sscc_base_only_match(self):
        extended = CONT + '2003'
        reader, http = make_reader({extended:item(CONT,child=[KI1],has_children=True),
                                    KI1:item(KI1)})
        r = reader.expand_sscc(extended)
        self.assertEqual(len(r.marks), 1)
        self.assertEqual(r.root_sscc, extended)
        self.assertEqual(r.marks[0]['path'], [extended])

    def test_conflicting_explicit_cis_rejected(self):
        reader, _ = make_reader({KI1:{'requestedCis':KI1,
                                     'cisInfo': {'cis':KI2,'status':'INTRODUCED',
                                                 'ownerInn':'1234567890'}}})
        info=reader.read([KI1])[KI1]
        self.assertIsNone(info.status)
        self.assertIsNone(info.owner_inn)

    def test_duplicate_child_detected(self):
        reader, _ = make_reader({CONT:item(CONT, child=[KI1,KI1], has_children=True),
                                 KI1:item(KI1)})
        r=reader.expand_sscc(CONT)
        self.assertEqual(len(r.marks),1)
        self.assertTrue(any('Повтор' in m for m in r.warnings))

    def test_owner_preserved_on_not_in_circulation(self):
        reader, _=make_reader({KI1:item(KI1,status='EMITTED',owner='9999999999')})
        self.assertEqual(reader.read([KI1])[KI1].status_ru,'Эмитирован')
        self.assertEqual(reader.read([KI1])[KI1].owner_inn,'9999999999')

    def test_explicit_cis_not_found_only(self):
        reader,_=make_reader({KI1:{'requestedCis':KI1,'errorCode':'cis_not_found'}})
        self.assertEqual(reader.read([KI1])[KI1].status, 'NOT_FOUND')


class IntegrationTests(unittest.TestCase):
    def test_excel(self):
        from tempfile import TemporaryDirectory
        from pathlib import Path
        from openpyxl import load_workbook
        from gismt_tk import save_result_xlsx
        foreign = item(KI2, owner='0123456789')
        foreign['cisInfo']['ownerName'] = '=1+2'
        reader, _ = make_reader({BOX:item(BOX, child=[KI1,KI2,KI3],has_children=True),
                                 KI1:item(KI1), KI2:foreign})
        report = reader.expand_sscc(BOX)
        with TemporaryDirectory() as tmp:
            path = Path(tmp)/'report.xlsx'
            save_result_xlsx(report, path)
            book = load_workbook(path)
            self.assertEqual(book.sheetnames,['Статусы'])
            sheet = book.active
            self.assertEqual([c.value for c in sheet[2]],['Статус','CIS','Артикул КМ','Наименование товара','Наименование владельца'])
            self.assertEqual(sheet['B4'].value,BOX)
            self.assertEqual(sheet['E6'].data_type,'s')
            self.assertEqual(sheet['E6'].value,'=1+2')
            self.assertEqual([m['matches_inn'] for m in report.marks],['Да','Нет','Неизвестно'])
            self.assertEqual(report.marks[1]['owner_inn'],'0123456789')
            book.close()

    def test_refresh(self):
        reader, http = make_reader({})
        http.post = Mock(side_effect=[Resp({'token':'first'}), Resp({},401),
                                      Resp({'token':'second'}), Resp([item(KI1)])])
        self.assertEqual(reader.read([KI1])[KI1].status, 'INTRODUCED')
        self.assertEqual(http.post.call_count, 4)
        self.assertEqual(http.post.call_args.kwargs['headers']['Authorization'], 'Bearer second')

    def test_transport(self):
        from unittest.mock import patch
        from gismt_bridge import _Transport
        with patch('gismt_bridge.HTTPSConnection') as conn:
            response = conn.return_value.getresponse.return_value
            response.status = 307
            with self.assertRaises(GisMtError):
                _Transport().post(SANDBOX+'/cises/info', 10, params={'pg':'radio'},
                                  json=[KI1]).raise_for_status()
            conn.return_value.request.assert_called_once()
            self.assertEqual(conn.return_value.request.call_args.args[1], '/cises/info?pg=radio')
            conn.return_value.close.assert_called_once()


class CheckTests(unittest.TestCase):
    def test_single(self):
        reader, http = make_reader({KI1:item(KI1,parent=BOX)})
        result = reader.check_code(KI1)
        self.assertEqual(http.read_payload, [KI1])
        self.assertEqual(result.marks[0]['parent_sscc'], BOX)
        self.assertEqual(result.marks[0]['status'], 'INTRODUCED')
        self.assertEqual(result.packages, [])

    def test_box(self):
        reader,_ = make_reader({BOX:item(BOX, status='EMITTED', child=[KI1], has_children=True),
                                KI1:item(KI1)})
        result = reader.check_code(BOX)
        self.assertEqual(result.packages[0]['status'], 'EMITTED')
        self.assertEqual(result.marks[0]['status'], 'INTRODUCED')

    def test_missing(self):
        reader,_ = make_reader({})
        self.assertFalse(reader.check_code(KI2).marks[0]['verified'])


class MixedCodes(unittest.TestCase):
    def test_paste(self):
        from gismt_batch import parse
        special = KI2 + ',;!?'
        self.assertEqual(parse([KI1+'\t'+BOX+'\r\n'+special+' '+KI1]),([KI1,BOX,special],[],1))

    def test_excel(self):
        from tempfile import TemporaryDirectory
        from pathlib import Path
        from openpyxl import Workbook
        from gismt_batch import cells, parse
        with TemporaryDirectory() as tmp:
            path = Path(tmp)/'demo.xlsx'
            wb = Workbook()
            wb.active.append(['КИЗ','ИдентТрансУпак'])
            wb.active.append([KI1,BOX])
            wb.create_sheet().append([KI2,1234567890123456789])
            wb.save(path)
            codes, errors, _ = parse(cells(path))
            self.assertEqual(codes,[KI1,BOX,KI2])
            self.assertEqual(len(errors),1)

    def test_text(self):
        from tempfile import TemporaryDirectory
        from pathlib import Path
        from gismt_batch import cells, parse
        with TemporaryDirectory() as tmp:
            path = Path(tmp)/'demo.txt'
            for codec in ('utf-8-sig','cp1251','utf-16'):
                path.write_bytes(('КМ\r\n'+KI2+'\n'+PAL).encode(codec))
                self.assertEqual(parse(cells(path)),([KI2,PAL],[],0))

    def test_combined(self):
        from gismt_batch import check_batch
        from gismt_tk import report_name, save_result_xlsx
        from io import BytesIO
        from openpyxl import load_workbook
        reader, http = make_reader({BOX:item(BOX,child=[KI1,KI2],has_children=True),
                                    KI1:item(KI1), KI2:item(KI2), KI3:item(KI3)})
        result = check_batch(reader,[KI1,BOX,KI3])
        self.assertEqual(len(result.marks),3)
        self.assertEqual(http.read_payload,[KI2])
        self.assertRegex(report_name(),r'^Проверка КМ от \d\d\.\d\d\.\d{4}\.xlsx$')
        buf = BytesIO()
        save_result_xlsx(result,buf)
        wb = load_workbook(buf)
        self.assertEqual(wb.sheetnames,['Статусы'])
        self.assertCountEqual([c.value for c in wb.active['B'][2:] if c.value],[BOX,KI1,KI2,KI3])
        wb.close()

    def test_invalid(self):
        from gismt_batch import parse
        codes, errors, _ = parse(['bad\n'+KI2+'\n'+KI1+'X'*25])
        self.assertEqual(codes,[KI2])
        self.assertEqual(len(errors),2)
        self.assertNotIn('SSCC',errors[0])


class OutlineTests(unittest.TestCase):
    def test_nested_outline(self):
        from gismt_batch import check_batch
        from gismt_tk import save_result_xlsx
        from openpyxl import load_workbook
        from io import BytesIO
        reader,_ = make_reader({PAL:item(PAL,child=[BOX],has_children=True),
            BOX:item(BOX,child=[KI1,KI2],has_children=True),KI1:item(KI1),
            KI2:item(KI2,status='RETIRED'),KI3:item(KI3,status='APPLIED')})
        report = check_batch(reader,[BOX,PAL,KI1,KI3])
        buf = BytesIO()
        save_result_xlsx(report,buf,inn='1234567890')
        book = load_workbook(buf)
        sheet = book.active
        self.assertEqual(sheet.title,'Статусы')
        self.assertFalse(sheet.sheet_properties.outlinePr.summaryBelow)
        self.assertTrue(sheet.sheet_view.showOutlineSymbols)
        self.assertEqual([sheet.row_dimensions[i].outlineLevel for i in range(3,10)],[0,1,2,3,3,0,1])
        self.assertEqual([c.value for c in sheet['B'][2:]],[None,PAL,BOX,KI1,KI2,None,KI3])
        self.assertEqual(sheet['A7'].value,'Выбыл из оборота')
        self.assertNotEqual(sheet['A7'].fill.fgColor.rgb,sheet['A6'].fill.fgColor.rgb)
        self.assertEqual(sheet['B4'].data_type,'s')
        book.close()

    def test_upd_transfer(self):
        from gismt_batch import cells, parse
        from tempfile import TemporaryDirectory
        from pathlib import Path
        import runpy
        export = runpy.run_path(str(Path(__file__).resolve().parents[1]/'UPDCHZ.pyw'))['export']
        with TemporaryDirectory() as tmp:
            folder = Path(tmp)
            for i in range(2):
                (folder/f'ON_NSCHFDOPPR_{i}.xml').write_text(
                    f'<Файл><СвСчФакт НомерДок="{i}"/><НомСредИдентТов ИдентТрансУпак="{BOX}"><КИЗ>{KI1}</КИЗ></НомСредИдентТов></Файл>',encoding='utf-8')
            saved = []
            export(folder,folder/'result.xlsx',on_saved=saved.append)
            codes, errors, repeats = parse(cells(saved[0],upd_only=True))
            self.assertEqual(set(codes), {BOX,KI1})
            self.assertEqual(errors,[])
            self.assertEqual(repeats,2)


class DesktopTests(unittest.TestCase):
    def test_remember_inn(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory
        from unittest.mock import patch
        from gismt_tk import load_inn, save_inn
        with TemporaryDirectory() as tmp, patch.dict('os.environ',LOCALAPPDATA=tmp, USERPROFILE=tmp):
            self.assertEqual(load_inn(),'')
            save_inn('0123456789')
            save_inn('123')
            self.assertEqual(load_inn(),'0123456789')
            save_inn('012345678901')
            self.assertEqual(load_inn(),'012345678901')
            save_inn('')
            self.assertEqual(load_inn(),'')

    def simulate(self, stage):
        from unittest.mock import patch
        import gismt_bridge as bridge
        import json
        with patch.object(bridge,'os') as system, patch.object(bridge,'subprocess') as proc:
            system.name='nt'
            system.path.isfile.return_value=True
            proc.run.side_effect=[Mock(stdout=json.dumps(dict(stage=stage,code='0x80004003'))),
                                  Mock(stdout='"test-signature"')]
            try:
                return bridge._crypto(thumb='test',data='dGVzdA==')
            finally:
                self.assertEqual(proc.run.call_count, 2 if stage=='store' else 1)

    def test_open_error_retries(self):
        self.assertEqual(self.simulate('store'),'test-signature')

    def test_sign_error_does_not_retry(self):
        with self.assertRaisesRegex(GisMtError,'0x80004003'):
            self.simulate('sign')


class SeparateExportTests(unittest.TestCase):
    def test_summary(self):
        from gismt_tk import result_summary
        reader,_ = make_reader({BOX:item(BOX,status='DISAGGREGATION',has_children=True,child=[KI1,KI2,KI3]),
                                KI1:item(KI1), KI2:item(KI2,status='RETIRED')})
        text = result_summary(reader.expand_sscc(BOX),2)
        for part in ('КИЗ: 3','Транспортные упаковки: 1','Разагрегировано: 1',
                     'В обороте: 1','Выведено из оборота: 1','Статус не подтверждён: 1','Повторов: 2'):
            self.assertIn(part,text)

    def test_colors(self):
        from gismt_tk import summary_parts
        from types import SimpleNamespace
        r = SimpleNamespace(marks=[dict(status=x) for x in ('INTRODUCED','RETIRED',None)],packages=[],warnings=['demo'])
        self.assertEqual([tag for msg,tag in summary_parts(r) if tag],['ok','bad','warn','ok','ok','warn'])

    def test_inn_secondary_location(self):
        from unittest.mock import patch
        from tempfile import TemporaryDirectory
        from pathlib import Path
        from gismt_tk import load_inn,save_inn
        with TemporaryDirectory() as tmp:
            blocked = Path(tmp)/'blocked'
            blocked.touch()
            with patch.dict('os.environ',LOCALAPPDATA=str(blocked), USERPROFILE=tmp):
                self.assertTrue(save_inn('0123456789'))
                self.assertEqual(load_inn(),'0123456789')
                save_inn('')
                self.assertEqual(load_inn(),'')

    def test_direct_signature(self):
        from unittest.mock import patch
        from gismt_bridge import sign_auth_challenge
        with patch('gismt_bridge._direct_sign',return_value='abc\r\n') as direct, patch('gismt_bridge._crypto') as fallback:
            self.assertEqual(sign_auth_challenge('dGVzdA==','DEMO'),'abc')
            direct.assert_called_once()
            fallback.assert_not_called()

    def test_no_retry_after_signing(self):
        from unittest.mock import patch
        from gismt_bridge import sign_auth_challenge
        with patch('gismt_bridge._direct_sign',side_effect=GisMtError('cancel')), patch('gismt_bridge._crypto') as fallback:
            with self.assertRaises(GisMtError):
                sign_auth_challenge('dGVzdA==','DEMO')
            fallback.assert_not_called()

    def test_export_without_network(self):
        from gismt_tk import save_result_xlsx
        from io import BytesIO
        from openpyxl import load_workbook
        reader,transport = make_reader({KI1:item(KI1)})
        report = reader.check_code(KI1)
        report.checked_at='2026-01-01 10:00:00'
        calls = list(transport.calls)
        for _ in range(2):
            stream = BytesIO()
            save_result_xlsx(report,stream)
            wb = load_workbook(stream)
            self.assertEqual(wb.properties.subject,report.checked_at)
            wb.close()
        self.assertEqual(transport.calls,calls)


class DirectComTests(unittest.TestCase):
    def simulate(self, thumb, fail_at=None):
        from unittest.mock import patch
        from types import SimpleNamespace
        from gismt_bridge import sign_auth_challenge
        calls = self.calls = []

        class ComError(Exception):
            excepinfo = (0,None,None,None,0,-2147467261)

        class Dispatch:
            def GetIDsOfNames(self, locale, name):
                return name

            def Invoke(self, name, locale, flags, result, *args):
                calls.append((name,args))
                if name == fail_at and args:
                    raise ComError()
                if name in ('Certificates','Find','Item'):
                    return Dispatch()
                if name == 'Count':
                    return 1
                if name == 'Thumbprint':
                    return 'DEMO'
                if name == 'SignCades':
                    return 'signed-test'

        def create(name,outer,context,iid):
            calls.append((name,()))
            return Dispatch()

        # Only expose methods available in pythoncom, not a permissive Mock.
        com = SimpleNamespace(com_error=ComError, CoInitialize=lambda:None,CoUninitialize=lambda:None,
            CoCreateInstance=create,CLSCTX_SERVER=21,IID_IDispatch='IDispatch',
            DISPATCH_METHOD=1,DISPATCH_PROPERTYGET=2,DISPATCH_PROPERTYPUT=4,
            DISPATCH_PROPERTYPUTREF=8)
        with patch('gismt_bridge._com_module',return_value=com), patch(
                'gismt_bridge._crypto',side_effect=AssertionError('unexpected fallback')):
            return sign_auth_challenge('dGVzdA==',thumb)

    def test_com_flow(self):
        self.assertEqual(self.simulate('DEMO'),'signed-test')
        self.assertEqual(self.calls[0][0],'CAdESCOM.Store')
        self.assertIn(('Open',(2,'My',0)),self.calls)
        self.assertIn(('Content',('dGVzdA==',)),self.calls)
        self.assertEqual([a[1:] for n,a in self.calls if n=='SignCades'],[(1,False,0)])
        self.assertEqual(self.calls[-1][0],'Close')

    def test_open_pointer_error(self):
        self.assertEqual(self.simulate('DEMO','Open'),'signed-test')
        self.assertEqual([a for n,a in self.calls if n=='Open'],[(2,'My',0),()])
        self.assertEqual(sum(n=='SignCades' for n,a in self.calls),1)

    def test_pointer_error_during_sign_never_retries(self):
        with self.assertRaisesRegex(GisMtError,'0x80004003'):
            self.simulate('DEMO','SignCades')
        self.assertEqual(sum(n=='SignCades' for n,a in self.calls),1)
        self.assertEqual(self.calls[-1][0],'Close')

    def test_wrong_certificate_never_signed(self):
        with self.assertRaisesRegex(GisMtError,'Отпечаток'):
            self.simulate('OTHER')
        self.assertNotIn('SignCades',[name for name,args in self.calls])
        self.assertEqual(self.calls[-1][0],'Close')


class LogSettingsTests(unittest.TestCase):
    def test_log_rows(self):
        from tempfile import TemporaryDirectory
        from pathlib import Path
        from unittest.mock import patch
        from gismt_tk import load_log_rows, save_log_rows
        with TemporaryDirectory() as folder, patch('gismt_tk.inn_path',return_value=Path(folder)/'inn.txt'):
            self.assertEqual(load_log_rows(),7)
            for value, expected in [(10,10),(-1,2),(100,24)]:
                save_log_rows(value)
                self.assertEqual(load_log_rows(),expected)
            (Path(folder)/'log_rows.txt').write_bytes(b'bad')
            self.assertEqual(load_log_rows(),7)
            self.assertFalse((Path(folder)/'inn.txt').exists())


if __name__ == '__main__':
    unittest.main()
