import unittest
from pathlib import Path
import partsdb
class HartingCatalogueTests(unittest.TestCase):
    def test_interfaces(self):
        db=partsdb.PartsDb(str(Path(__file__).resolve().parents[1]/'data'/'harness_parts_db.xlsx'))
        db.load()
        self.assertFalse(db.error,db.error)
        def pair(a,b):
            x,y=db.find(a,'HARTING'),db.find(b,'HARTING')
            self.assertIsNotNone(x,a);self.assertIsNotNone(y,b)
            return db.check_pair(x,y)[0]
        for a,b in [('09140073001','09140060361'),('09140073101','09140060371'),('09140060361','09300060442'),('09140022701','09140022601'),('09140023002','09320006109'),('09120053101','19200031440'),('19200031443','19000005082'),('09310062701','09300160520'),('09140009950','09140060361')]:
            with self.subTest(a=a,b=b):
                self.assertEqual(pair(a,b),'ok')
                self.assertEqual(pair(b,a),'ok')
        for a,b in [('09140073001','09320006109'),('09140073101','09140060361'),('09310062701','09300060442'),('19200031443','19000005091')]:
            self.assertNotEqual(pair(a,b),'ok',(a,b))
