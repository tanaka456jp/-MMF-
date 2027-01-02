"""Physical synthetic workbook mutation at validator open boundary."""
import hashlib,importlib.util,json,os,sys,unittest
from pathlib import Path
from unittest.mock import patch
from openpyxl import load_workbook
import test_ledger_physical_coordinates as fixtures


class DeliveryStability(unittest.TestCase):
    def setUp(self):
        self.f=fixtures.LedgerPhysicalCoordinates();self.f.setUp()
        self.addCleanup(self.f.doCleanups)
        path=self.f.root/'LedgerValidator.py'
        spec=importlib.util.spec_from_file_location('ledger_stability_fixture',path)
        self.validator=importlib.util.module_from_spec(spec);spec.loader.exec_module(self.validator)
        self.a=self.f.original.read_bytes()
        modified=self.f.root/'modified.xlsx'
        book=load_workbook(self.f.original)
        sheet=book['_MMF_TRANSACTIONS']
        note=[cell.value for cell in sheet[1]].index('note')+1
        sheet.cell(2,note,'changed1');book.save(modified);book.close()
        self.b=modified.read_bytes()
    def test_stable_delivery(self):
        actual=self.validator.read_workbook(self.f.original)
        self.assertEqual(actual['transactions'][0]['note'],'original')
        self.assertEqual(self.f.original.read_bytes(),self.a)
        stable=self.f.root/'stable-b.xlsx';stable.write_bytes(self.b)
        actual=self.validator.read_workbook(stable)
        self.assertEqual(actual['transactions'][0]['note'],'changed1')
    def test_mutation_after_zip_validation(self):
        for variant in ('same_size','replace_contents','after_parser_read'):
            with self.subTest(variant=variant):
                path=self.f.root/f'changed-{variant}.xlsx'
                # ZIP permits trailing padding. Equal byte length retains
                # physical file identity yet makes both complete packages valid.
                size=max(len(self.a),len(self.b))
                a=self.a+b'\0'*(size-len(self.a))
                b=self.b+b'\0'*(size-len(self.b))
                if variant=='replace_contents':a=self.a;b=self.b
                path.write_bytes(a)
                expected=hashlib.sha256(b).hexdigest()
                if variant=='after_parser_read':
                    original=self.validator.validate_data
                    def swap(data):
                        original(data);path.write_bytes(b)
                    with patch.object(self.validator,'validate_data',side_effect=swap):
                        with self.assertRaisesRegex(ValueError,'delivery file changed'):
                            self.validator.read_workbook(path)
                else:
                    original=self.validator.load_workbook
                    def swap(*args,**kwargs):
                        path.write_bytes(b);return original(*args,**kwargs)
                    with patch.object(self.validator,'load_workbook',side_effect=swap):
                        with self.assertRaisesRegex(ValueError,'delivery file changed'):
                            self.validator.read_workbook(path)
                self.assertEqual(hashlib.sha256(path.read_bytes()).hexdigest(),expected)
    @unittest.skipUnless(os.name=='posix','POSIX FIFO test')
    def test_nonregular_delivery_refused_before_zip(self):
        # No writer is needed; an ordinary blocking open would hang.
        fifo=self.f.root/'not-a-delivery.xlsx';os.mkfifo(fifo)
        with self.assertRaisesRegex(ValueError,'invalid delivery file'):
            self.validator.read_workbook(fifo)

if __name__=='__main__':unittest.main()
