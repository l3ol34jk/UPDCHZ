import runpy
import tempfile
import unittest
import zipfile
from pathlib import Path
from openpyxl import load_workbook

export = runpy.run_path(str(Path(__file__).resolve().parents[1] / "UPDCHZ.pyw"))["export"]


class ExportTest(unittest.TestCase):
    def test_duplicates(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            for n in ("001", "002"):
                with zipfile.ZipFile(folder / (n+".zip"), "w") as archive:
                    archive.writestr(f"folder/ON_NSCHFDOPPR_{n}.xml",
                        f'<Файл><СвСчФакт НомерДок="{n}"/><НомСредИдентТов ИдентТрансУпак="00071">'
                        '<КИЗ>00DEMO</КИЗ><КИЗ>00DEMO</КИЗ></НомСредИдентТов></Файл>')
            out = folder / "result.xlsx"
            export(folder, out)
            wb = load_workbook(out)
            self.assertEqual(wb.sheetnames, ["Проверка дублей", "001", "002"])
            self.assertEqual(wb["001"].max_row, 2)
            self.assertEqual(wb["001"]["B2"].value,"00DEMO")
            self.assertEqual(set(list(wb.active.values)[4:]),
                             {("001", code, "002", code) for code in ("00DEMO","00071")})
            wb.close()
