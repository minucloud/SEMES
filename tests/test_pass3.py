import json,unittest
from pathlib import Path
import partsdb
ROOT=Path(__file__).resolve().parents[1]
class Pass3Tests(unittest.TestCase):
    def test_frontier(self):
        data=ROOT/'data';read=lambda n:json.loads((data/n).read_text(encoding='utf-8'))
        s=read('catalog_pass3_summary.json')
        self.assertEqual(s['attempted'],586)
        self.assertEqual(sum(s['statuses'].values()),586)
        self.assertEqual(s['not_yet_attempted'],0)
        self.assertEqual(s['remaining'],len(read('harness_parts_db.frontier.json')['pending_urls']))
        self.assertEqual(s['global_closure'],'OPEN')
        self.assertEqual(len(read('catalog_url_frontier_v4.json')['pending_urls']),705)
    def test_declared_mates(self):
        db=partsdb.PartsDb(str(ROOT/'data'/'harness_parts_db.xlsx'));db.load();self.assertFalse(db.error)
        pairs=[('RT0W7106SNH','RT0W6106PNH'),('RT0W71419PNH','RT0W61419SNH'),('RT0W71419SNH','RT0W61419PNH'),('RT0W71626PNH','RT0W61626SNH'),('RT0W71626SNH','RT0W61626PNH'),('RT0W71832PNH','RT0W61832SNH'),('RT0W71832SNH','RT0W61832PNH')]
        for a,b in pairs:
            x,y=db.find(a,'AMPHENOL'),db.find(b,'AMPHENOL');self.assertIsNotNone(x,a);self.assertIsNotNone(y,b)
            self.assertEqual(db.check_pair(x,y)[0],'ok',(a,b))
            if a=='RT0W71626PNH':
                # Round 5 workbook includes exact base-PN manufacturer mating evidence.
                records=db.etch.pairs[frozenset((x.pn,y.pn))]
                self.assertTrue(any(r.get('relation_id')=='V4_5C322073B8EEEE' and r.get('source_url') and r.get('basis_type')=='EXPLICIT_MANUFACTURER_MATING_FIELD' for r in records))
