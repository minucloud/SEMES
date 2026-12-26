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
        for a,b in [('09140073001','09140060361'),('09140073101','09140060371'),('09140060361','09300060442'),('09140022701','09140022601'),('09140023002','09320006109'),('09120053101','19200031440'),('19200031443','19000005082'),('09310062701','09300160520'),('09140009950','09140060361'),('09310062601','09310062701'),('09120073001','09150006106'),('09140083001','09330006107'),('09120053101','09200030301')]:
            with self.subTest(a=a,b=b):
                self.assertEqual(pair(a,b),'ok')
                self.assertEqual(pair(b,a),'ok')
        for a,b in [('09140073001','09320006109'),('09140073101','09140060361'),('09310062701','09300060442'),('19200031443','19000005091')]:
            self.assertNotEqual(pair(a,b),'ok',(a,b))

    def test_han_modular_group(self):
        from types import SimpleNamespace
        from assembly_catalog_graph import select_pairs, hmn_topology
        db=partsdb.PartsDb(str(Path(__file__).resolve().parents[1]/'data'/'harness_parts_db.xlsx'));db.load()
        refs=[SimpleNamespace(db=db.find(p,'HARTING')) for p in ('09300060442','09140060361','09140033001','09320006107','09140009950')]
        self.assertTrue(all(x.db for x in refs))
        self.assertEqual(select_pairs(db.etch,refs,[[0,1,2,3,4]],[(0,1),(1,2),(2,3),(3,4)]),[(0,1),(1,2),(1,4),(2,3)])
        self.assertEqual(hmn_topology(db.etch,refs,[0,1,2,3,4])[1],'ok')

    def test_cd_cavity_condition_preserved(self):
        db=partsdb.PartsDb(str(Path(__file__).resolve().parents[1]/'data'/'harness_parts_db.xlsx'))
        db.load()
        cd=db.find('09140073001','HARTING')
        power=db.find('09320006107','HARTING')
        self.assertEqual(db.check_pair(cd,power)[0],'unknown')
        self.assertEqual(db.etch.check_pair(cd,power,{'cavity_group':'POWER'})[0],'ok')
        self.assertEqual(db.etch.check_pair(cd,power,{'cavity_group':'SIGNAL'})[0],'ng')
