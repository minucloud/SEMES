"""Real-workbook compatibility tests: mechanical fit is not electrical approval."""
from collections import Counter
from copy import deepcopy
from pathlib import Path
import json
import unittest
from zipfile import ZipFile

import partsdb
from catalog_rules_v3 import evaluate_pair

ROOT = Path(__file__).resolve().parents[1]


class CatalogV3Tests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.db = partsdb.PartsDb(str(ROOT / 'data' / 'harness_parts_db.xlsx'))
        cls.db.load()
        if cls.db.error:
            raise AssertionError(cls.db.error)
        cls.cat = cls.db.etch

    def part(self, pn, maker='TE'):
        p = self.db.find(pn, maker)
        self.assertIsNotNone(p, (pn, maker))
        return p

    def result(self, a, b, maker='TE', context=None):
        return self.cat.check_pair(self.part(a, maker), self.part(b, maker), context=context)

    def test_requested_te_pair(self):
        a, b = self.part('1827587-2'), self.part('1-1827864-8')
        result = self.db.check_pair(a, b)
        self.assertEqual(result[0], 'ok', result)
        self.assertEqual(self.db.check_pair(b, a)[0], 'ok')
        self.assertIn('V3_', '\n'.join(result[1]))
        self.assertIsNone(self.db.find('1-827864-8', 'TE'))
        self.assertIsNone(self.db.find('1827587-2', 'MOLEX'))

    def test_d1100_exception(self):
        self.assertEqual(self.result('1-1827863-1', '1827572-2')[0], 'ng')
        self.assertEqual(self.result('1-1827863-1', '1827587-2')[0], 'ok')
        self.assertEqual(self.result('1-1827864-8', '1827572-2')[0], 'ok')

    def test_jst_contact_direction(self):
        self.assertEqual(self.result('SMR-04V-N', 'SYM-001T-P0.6', 'JST')[0], 'ok')
        self.assertEqual(self.result('SMP-04V-NC', 'SHF-001T-0.8BS', 'JST')[0], 'ok')
        self.assertEqual(self.result('SMR-04V-N', 'SHF-001T-0.8BS', 'JST')[0], 'ng')

    def test_molex_fit_without_family_guessing(self):
        self.assertEqual(self.result('39012040', '39-00-0038', 'MOLEX')[0], 'ok')
        self.assertNotEqual(self.result('39012040', '50079-8100', 'MOLEX')[0], 'ok')

    def test_all_explicit_catalogue_relationships(self):
        tested = Counter()
        for row in self.cat.relations:
            if row.get('rule_schema') != 'MECHANICAL_V3':
                continue
            a, b = self.cat.parts[row['part_id_a']], self.cat.parts[row['part_id_b']]
            context = json.loads(row.get('required_context_json') or '{}')
            want = row['mechanical_decision'].lower()
            with self.subTest(rule=row['relation_id']):
                forward = self.cat.check_pair(a, b, context=context)
                reverse = self.cat.check_pair(b, a, context=context)
                self.assertEqual(forward[0], want, forward)
                self.assertEqual(reverse[0], want, reverse)
                if context and want == 'ok':
                    self.assertEqual(self.cat.check_pair(a, b)[0], 'unknown')
                self.assertTrue(row.get('source_url'))
                self.assertTrue(row.get('source_location'))
            tested[want] += 1
        self.assertGreaterEqual(tested['ok'], 480)
        self.assertGreaterEqual(tested['ng'], 170)
        print('CATALOG_RULE_COUNTS=' + json.dumps(tested))

    def test_coding_requirement(self):
        a, b = self.part('09120053004', 'HARTING'), self.part('09120053104', 'HARTING')
        self.assertEqual(self.cat.check_pair(a, b)[0], 'unknown')
        self.assertEqual(self.cat.check_pair(a, b, {'coding_matches': True})[0], 'ok')
        self.assertEqual(self.cat.check_pair(a, b, {'coding_matches': False})[0], 'ng')
        self.assertEqual(self.cat.check_pair(a, b, {'coding_matches': 1})[0], 'ng')

    def test_missing_evidence_or_conflict_never_approves(self):
        a, b = self.part('1-1827864-8'), self.part('1827587-2')
        pair = frozenset((a.pn, b.pn))
        original = self.cat.pairs[pair]
        try:
            self.cat.pairs[pair] = deepcopy(original)
            for row in self.cat.pairs[pair]:
                row['source_url'] = ''
            self.assertIsNone(evaluate_pair(self.cat, a, b))
        finally:
            self.cat.pairs[pair] = original
        key = (b.pn, 'contact_gender')
        old = list(self.cat.facts[key])
        try:
            self.cat.facts[key].append({'value': 'PIN', 'evidence_scope': 'EXACT_PRODUCT', 'source_url': 'https://example.invalid/test'})
            self.assertEqual(self.cat.check_pair(a, b)[0], 'unknown')
        finally:
            self.cat.facts[key] = old

    def test_workbook_and_usage_provenance(self):
        from openpyxl import load_workbook
        from etch_db import read_rows
        path = ROOT / 'data' / 'harness_parts_db.xlsx'
        with ZipFile(path) as z:
            self.assertIsNone(z.testzip())
            self.assertFalse(any(p.startswith(('xl/tables/', 'xl/drawings/', 'xl/charts/')) for p in z.namelist()))
        wb = load_workbook(path, data_only=True, read_only=True)
        try:
            master = list(read_rows(wb, '02_품목마스터'))
            self.assertGreaterEqual(len(master), 420)
            candidates = [p for p in master if p.get('origin') == 'CATALOG_CANDIDATE']
            self.assertGreaterEqual(len(candidates), 190)
            for part in candidates:
                self.assertIn(part.get('pdf_count_lower'), (0, None, ''))
                self.assertIn(part.get('pdf_count_upper'), (0, None, ''))
            version = {r['key']: r['value'] for r in read_rows(wb, '27_버전정보')}
            self.assertEqual(version['catalog_version'], '2026-12-23.compat-v3')
            self.assertEqual(version['original_parts'], 230)
        finally:
            wb.close()


if __name__ == '__main__':
    unittest.main()
