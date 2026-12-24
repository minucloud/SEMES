import csv
import json
import sys
import unittest
from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'tools'))
from catalog_url_audit import url_key, frontier_digest, jst_gate

class URLAuditTests(unittest.TestCase):
    def test_only_known_cache_tokens_removed(self):
        u='https://www.jst-mfg.com/product/pdf/jpn/JFA-J300.pdf'
        self.assertEqual(url_key(u+'?6b2b81d039d1c'),u)
        self.assertEqual(url_key(u+'?revision=2'),u+'?revision=2')
        v='https://www.jst-mfg.com/product/index.php?type=10&series=137&doc=4&filename=F32FSS-02V-KX.pdf'
        self.assertEqual(url_key(v),v)
        self.assertNotEqual(url_key(v),url_key(v.replace('doc=4','doc=3')))
        self.assertNotEqual(url_key(v),url_key(v.replace('KX','KY')))
    def test_real_audit_conservation(self):
        data=ROOT/'data'
        original=json.loads((data/'harness_parts_db.frontier.json').read_text(encoding='utf-8'))['pending_urls']
        clean=json.loads((data/'catalog_url_queue.json').read_text(encoding='utf-8'))
        summary=json.loads((data/'catalog_url_summary.json').read_text(encoding='utf-8'))
        self.assertEqual(frontier_digest(original),clean['original_frontier_sha256'])
        self.assertEqual(len(original),705)
        self.assertEqual(len(clean['pending']),586)
        self.assertEqual(len(clean['removed_duplicate_urls']),119)
        self.assertEqual(set(x[0] for x in original),set(x[0] for x in clean['pending'])|set(clean['removed_duplicate_urls']))
        self.assertFalse(set(x[0] for x in clean['pending'])&set(clean['removed_duplicate_urls']))
        with (data/'catalog_url_audit.csv').open(encoding='utf-8-sig',newline='') as f: rows=list(csv.DictReader(f))
        self.assertEqual(len(rows),705)
        self.assertTrue(all(r['automatic_ok']=='0' for r in rows))
        self.assertEqual(sum(r['status']=='DECLARED_MATE_PRIORITY' for r in rows),7)
        self.assertEqual(sum(r['priority']=='1' for r in rows),43)
        self.assertEqual(clean['global_closure'],'OPEN')
        self.assertEqual(summary['new_documents_verified'],0)
if __name__=='__main__':unittest.main()
