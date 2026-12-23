import unittest
from pathlib import Path
from openpyxl import load_workbook
import partsdb
from etch_db import read_rows


class CatalogViewTests(unittest.TestCase):
    def test_researched_te_housing_no_longer_has_empty_specs(self):
        d=partsdb.PartsDb(str(Path(__file__).resolve().parents[1]/'data/harness_parts_db.xlsx'))
        d.load()
        self.assertFalse(d.error,d.error)
        p=d.find('1-1827864-8','TE')
        self.assertEqual(p.series,'Dynamic D1200D')
        self.assertEqual(p.get('positions'),16)
        self.assertEqual(p.get('pitch_mm'),2.5)
        self.assertNotIn('positions',p.get('mandatory_missing',''))
        self.assertEqual(p.get('engineering_approval'),'NOT_REVIEWED')
        book=load_workbook(d.path,read_only=True,data_only=True)
        try:
            master={r['part_id']:r for r in read_rows(book,'02_품목마스터')}
            detail={r['part_id']:r for r in read_rows(book,'04_커넥터')}
            self.assertEqual(detail[p.pn]['positions'],16)
            self.assertEqual(detail[p.pn]['keying'],'X')
            self.assertEqual(master[p.pn]['previous_evidence_status_v2'],'UNVERIFIED')
            self.assertTrue(master[p.pn]['application_catalog_url'])
        finally:
            book.close()


if __name__=='__main__':
    unittest.main()
