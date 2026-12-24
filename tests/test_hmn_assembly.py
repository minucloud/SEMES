"""Actual DB six-part HMN regression, plus negative/unknown checks."""
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
import unittest
import pymupdf
import partsdb,review
from assembly_catalog_graph import select_pairs,hmn_topology
ROOT=Path(__file__).resolve().parents[1]
CODES=['H6B-TG-M20','HMN-004-F','H6BN-T2-F-HD','HMN-DM','CMF-2.5','DLX-20-M']
KINDS=['HOOD','INSERT','FRAME','INSERT','CONTACT','GLAND']
EDGES=[(0,2),(0,5),(1,2),(1,4),(2,3)]
class HMNAssemblyTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.db=partsdb.PartsDb(str(ROOT/'data/harness_parts_db.xlsx'));cls.db.load()
        if cls.db.error:raise AssertionError(cls.db.error)
        cls.cat=cls.db.etch
    def part(self,pn):
        result=self.db.find(pn,'TE');self.assertIsNotNone(result,pn);return result
    def test_facts_and_aliases(self):
        h,d,g,f=map(self.part,(CODES[0],CODES[3],CODES[5],CODES[2]))
        self.assertEqual(self.part('T1320060120-000').pn,h.pn)
        self.assertEqual(self.part('T3110009902-000').pn,d.pn)
        self.assertEqual(self.cat.fact(h,'shell_size'),'H6B')
        self.assertEqual(self.cat.fact(h,'entry'),'TOP')
        self.assertEqual(self.cat.fact(d,'positions'),0)
        self.assertEqual(self.cat.fact(d,'module_slots'),1)
        self.assertEqual(self.cat.fact(f,'module_capacity'),2)
        self.assertEqual(self.cat.fact(g,'clamp_min_mm'),6)
        self.assertEqual(self.cat.fact(g,'clamp_max_mm'),12)
        self.assertEqual(self.cat.check_cable_od(g,13)[0],'ng')
        self.assertEqual(self.cat.check_cable_od(g,8)[0],'unknown')
    def test_exact_interfaces(self):
        pp=list(map(self.part,CODES))
        for i,j in EDGES:
            self.assertEqual(self.db.check_pair(pp[i],pp[j])[0],'ok',(CODES[i],CODES[j],self.db.check_pair(pp[i],pp[j])))
            self.assertEqual(self.db.check_pair(pp[j],pp[i])[0],'ok')
        self.assertNotEqual(self.db.check_pair(self.part('HMN-004-M'),pp[2])[0],'ok')
        self.assertNotEqual(self.db.check_pair(pp[0],self.part('H16BN-T4-F'))[0],'ok')
        self.assertNotEqual(self.db.check_pair(pp[3],pp[4])[0],'ok')
    def refs(self,codes):
        return [SimpleNamespace(db=self.part(pn)) for pn in codes]
    def test_topology(self):
        refs=self.refs(CODES);g=list(range(6));geo=[(i,i+1) for i in range(5)]
        self.assertEqual(select_pairs(self.cat,refs,[g],geo),EDGES)
        self.assertEqual(hmn_topology(self.cat,refs,g)[1],'ok')
        self.assertIn('2슬롯',hmn_topology(self.cat,refs,g)[2])
        refs.append(SimpleNamespace(db=self.part('HMN-012-F')))
        self.assertEqual(hmn_topology(self.cat,refs,list(range(7)))[1],'unknown')
        refs[3].db=None
        self.assertIsNone(hmn_topology(self.cat,refs,g))
    def test_real_review_function(self):
        header=['No.','TYPE','SPECIFICATION','MAKER']
        rows=[dict(zip(header,[str(i+1),kind,pn,'TE'])) for i,(pn,kind) in enumerate(zip(CODES,KINDS))]
        boxes=[SimpleNamespace(number=str(i+1),rect=pymupdf.Rect(i*11,0,i*11+10,10)) for i in range(6)]
        table=SimpleNamespace(header=header,rows=rows,row_rects=[pymupdf.Rect(0,i*10,80,i*10+10) for i in range(6)])
        ctx=SimpleNamespace(results={review.PART_LIST:SimpleNamespace(data=table),review.PART_NUMBERS:SimpleNamespace(data={'boxes':boxes})},page=lambda key:SimpleNamespace(number=0))
        with patch('partsdb._db',self.db),patch('review.digikey.client',return_value=SimpleNamespace(configured=False)):
            result=review.check_assembly(ctx)
        self.assertEqual(result.status,'ok',result.summary)
        self.assertEqual(result.data['groups'],[list(range(6))])
        self.assertEqual(result.data['evaluated_pairs'],EDGES)
        self.assertEqual(result.table.rows[0][-2],'기구호환 OK')
        self.assertIn('더미 1개', '\n'.join(result.table.row_details[0]))
if __name__=='__main__':unittest.main()
