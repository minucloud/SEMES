"""Regression tests against the expanded workbook, not a fabricated data fixture."""
from collections import Counter
from copy import deepcopy
from pathlib import Path
from types import SimpleNamespace
from zipfile import ZipFile
import json
import unittest
from openpyxl import load_workbook
import partsdb
from etch_db import read_rows
from assembly_catalog_graph import select_pairs
from catalog_rules_v4 import evaluate_pair

ROOT = Path(__file__).resolve().parents[1]


class ClosedLoopTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.db = partsdb.PartsDb(str(ROOT / 'data' / 'harness_parts_db.xlsx'))
        cls.db.load()
        if cls.db.error:
            raise AssertionError(cls.db.error)
        cls.cat = cls.db.etch

    def part(self, pn, maker):
        p = self.db.find(pn, maker)
        self.assertIsNotNone(p, (pn, maker))
        return p

    def verdict(self, a, b, maker):
        return self.db.check_pair(self.part(a, maker), self.part(b, maker))[0]

    def test_reported_cases(self):
        self.assertEqual(self.verdict('H16BN-T4-F', 'H16B-TSH-RO-M40', 'TE'), 'ok')
        self.assertEqual(self.verdict('T2070164201-000', 'T1330160140-000', 'TE'), 'ok')
        self.assertEqual(self.verdict('RT06122SNH', 'SS12A1T', 'AMPHENOL'), 'ok')
        self.assertEqual(self.verdict('RT06122SNH', 'RT0B-12CG-NS1', 'AMPHENOL'), 'ok')
        self.assertNotEqual(self.verdict('H10BN-T3-F', 'H16B-TSH-RO-M40', 'TE'), 'ok')
        self.assertNotEqual(self.verdict('RT06122SNH', 'SP12A1T', 'AMPHENOL'), 'ok')

    def test_exact_order_codes_and_keying(self):
        self.assertIsNone(self.db.find('RTOB-12CG-NS1', 'AMPHENOL'))
        self.assertNotEqual(self.part('SF3F-41-P2.0', 'JST').pn, self.part('SF3F-41GF-P2.0', 'JST').pn)
        self.assertEqual(self.verdict('F32FSS-02V-KX', 'LF3F-41GF-P2.0', 'JST'), 'ok')
        self.assertEqual(self.verdict('F32FSS-02V-KX', 'F32MSF-02V-KX', 'JST'), 'ok')
        self.assertNotEqual(self.verdict('F32FSS-02V-KX', 'F32MSF-02V-KY', 'JST'), 'ok')
        self.assertEqual(self.verdict('20017HS-04', '20017TS', '연호전자'), 'ok')

    def test_conflicting_cable_clamp_values_are_not_selected(self):
        part = self.part('RT0B-12CG-NS1', 'AMPHENOL')
        self.assertIsNone(self.cat.fact(part, 'clamp_min_mm'))
        self.assertIsNone(self.cat.fact(part, 'clamp_max_mm'))

    def test_group_selects_actual_catalogue_interfaces(self):
        refs = [SimpleNamespace(db=self.part(pn, 'AMPHENOL')) for pn in ('RT06122SNH', 'RT0B-12CG-NS1', 'SS12A1T')]
        self.assertEqual(select_pairs(self.cat, refs, [[0, 1, 2]], [(0, 1), (1, 2)]), [(0, 1), (0, 2)])
        refs[2].db = None
        self.assertEqual(select_pairs(self.cat, refs, [[0, 1, 2]], [(0, 1), (1, 2)]), [(0, 1), (1, 2)])

    def test_every_reviewed_relation_is_symmetric_and_scoped(self):
        counts = Counter()
        for row in self.cat.relations:
            if row.get('rule_schema') != 'MECHANICAL_V4':
                continue
            a, b = self.cat.parts[row['part_id_a']], self.cat.parts[row['part_id_b']]
            forward = self.cat.check_pair(a, b)
            reverse = self.cat.check_pair(b, a)
            with self.subTest(relation=row['relation_id']):
                self.assertEqual(forward[0], reverse[0])
                self.assertTrue(row.get('source_url'))
                self.assertTrue(row.get('source_location'))
                # A literal manufacturer mating field can still be blocked by conflicting specs.
                if row['decision_scope'] != 'MATING_DECLARED':
                    self.assertEqual(forward[0], row['mechanical_decision'].lower(), forward)
            counts[forward[0]] += 1
        self.assertGreater(sum(counts.values()), 500)
        print('V4_EVALUATED_RELATION_COUNTS=' + json.dumps(counts))

    def test_missing_source_never_approves(self):
        a, b = self.part('RT06122SNH', 'AMPHENOL'), self.part('SS12A1T', 'AMPHENOL')
        key = frozenset((a.pn, b.pn))
        old = self.cat.pairs[key]
        try:
            self.cat.pairs[key] = deepcopy(old)
            for row in self.cat.pairs[key]:
                row['source_url'] = ''
            self.assertIsNone(evaluate_pair(self.cat, a, b))
        finally:
            self.cat.pairs[key] = old

    def test_all_discovered_nodes_are_queued_and_unfinished_stays_open(self):
        book = load_workbook(self.db.path, read_only=True, data_only=True)
        try:
            master = list(read_rows(book, '02_품목마스터'))
            staged = list(read_rows(book, '34_Discovered_Parts'))
            queue = list(read_rows(book, '28_Research_Queue'))
            ids = {row['part_id'] for row in master + staged}
            self.assertEqual(ids, {row['part_id'] for row in queue})
            self.assertEqual(len(ids), len(queue))
            self.assertTrue(all(row['closure_complete'] == 0 for row in queue))
            for row in read_rows(book, '29_Relation_Candidates'):
                self.assertIn(row['part_id_a'], ids)
                self.assertIn(row['part_id_b'], ids)
                self.assertEqual(row['automatic_ok'], 0)
            summary = {row['key']: row['value'] for row in read_rows(book, '33_Closure_Summary')}
            self.assertEqual(summary['global_closure'], 'OPEN')
            self.assertEqual(sum(row['origin'] == 'OBSERVED' for row in master), 200)
        finally:
            book.close()
        with ZipFile(self.db.path) as archive:
            self.assertIsNone(archive.testzip())
            self.assertFalse(any(n.startswith(('xl/tables/', 'xl/charts/', 'xl/drawings/')) for n in archive.namelist()))


if __name__ == '__main__':
    unittest.main()
