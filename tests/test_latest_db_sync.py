"""Regression tests for the actual pass3 workbook and offline review paths."""
import json
from pathlib import Path
from types import SimpleNamespace
import unittest
from unittest.mock import patch

import pymupdf
import partsdb
import review
from assembly import PartRef, check_pair_offline
from etch_db import wire_inputs

ROOT = Path(__file__).resolve().parents[1]


class LatestDbTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.db = partsdb.PartsDb(str(ROOT / 'data/harness_parts_db.xlsx'))
        cls.db.load()
        if cls.db.error:
            raise AssertionError(cls.db.error)
        cls.cat = cls.db.etch

    def part(self, pn, maker):
        p = self.db.find(pn, maker)
        self.assertIsNotNone(p, (pn, maker))
        return p

    def test_runtime_reads_current_workbook_counts(self):
        audit = json.loads((ROOT / 'data/harness_parts_db.closed_loop.json').read_text(encoding='utf-8'))
        self.assertEqual(len(self.cat.parts), audit['parts'])
        self.assertEqual(self.cat.fact_count, audit['facts'])
        self.assertEqual(len(self.cat.relations), audit['relationships'])
        self.assertEqual(len(self.cat.staged_rows), audit['staged_candidates'])
        self.assertEqual(self.cat.dataset_version, self.cat.version['label_reconciliation_version'])
        self.assertIn(self.cat.dataset_version, self.db.dataset_summary)

    def test_conflict_is_not_displayed_as_verified(self):
        for pn, fields in [('RT0B-12CG-NS1', ('clamp_min_mm', 'clamp_max_mm')),
                           ('SS12A1T', ('wire_min_mm2', 'wire_max_mm2')),
                           ('RT0W7106SNH', ('catalog_voltage_V',))]:
            part = self.part(pn, 'AMPHENOL')
            self.assertEqual(self.cat.part_status(part), '등록 / 사양 충돌')
            for field in fields:
                self.assertIsNone(self.cat.fact(part, field))
                self.assertIsNone(part.get(field))
                self.assertIn(field, part.get('_conflicting_fields'))
                self.assertIn(field, part.summary)
        lines = '\n'.join(self.cat.part_details(self.part('RT0B-12CG-NS1', 'AMPHENOL')))
        self.assertIn('clamp_min_mm: 사양 충돌', lines)
        self.assertIn('6.5', lines)
        self.assertIn('https://', lines)
        self.assertNotIn('최소 케이블 OD mm=6.5', self.part('RT0B-12CG-NS1', 'AMPHENOL').summary)

    def test_candidates_never_become_active_parts(self):
        for row in self.cat.staged_rows.values():
            self.assertIsNone(self.db.find(row['part_number'], row['manufacturer']))
            self.assertEqual(self.db.lookup_issue(row['part_number'], row['manufacturer'])[0], '조사 후보 / 사양 미확인')
        self.assertEqual(self.db.lookup_issue('1827587-2', 'MOLEX')[0], '제조사 불일치 / 확인 필요')
        self.assertEqual(self.db.lookup_issue('RTOB-12CG-NS1', 'AMPHENOL')[0], '미등록 / 확인 필요')

    def test_group_review_uses_latest_db(self):
        codes = [('CONNECTOR', 'RT06122SNH', 'AMPHENOL'), ('BACKSHELL', 'RT0B-12CG-NS1', 'AMPHENOL'),
                 ('CONTACT', 'SS12A1T', 'AMPHENOL'), ('FRAME', 'H16BN-T4-F', 'TE'),
                 ('HOOD', 'H16B-TSH-RO-M40', 'TE'), ('CONTACT', '1827587-2', 'TE'),
                 ('CONNECTOR', '1-1827864-8', 'TE')]
        header = ['No.', 'TYPE', 'SPECIFICATION', 'MAKER']
        rows = [dict(zip(header, [str(i+1), *x])) for i,x in enumerate(codes)]
        table = SimpleNamespace(header=header, rows=rows, row_rects=[pymupdf.Rect(0, i*10, 80, i*10+10) for i in range(len(rows))])
        boxes = [SimpleNamespace(number=str(i+1), rect=pymupdf.Rect(x, 0, x+10, 10)) for i,x in enumerate([0,11,22,100,111,200,211])]
        ctx = SimpleNamespace(results={review.PART_LIST: SimpleNamespace(data=table),
                                       review.PART_NUMBERS: SimpleNamespace(data={'boxes': boxes})},
                              page=lambda _key: SimpleNamespace(number=0))
        with patch('partsdb._db', self.db), patch('review.digikey.client', return_value=SimpleNamespace(configured=False)):
            result = review.check_assembly(ctx)
        self.assertEqual(result.status, 'ok', result.summary)
        self.assertEqual(len(result.table.rows), 3)
        self.assertEqual(result.data['groups'], [[0,1,2],[3,4],[5,6]])
        self.assertEqual(result.data['evaluated_pairs'], [(0,1),(0,2),(3,4),(5,6)])
        self.assertEqual(result.table.rows[0][1:5], ['RT06122SNH','RT0B-12CG-NS1','SS12A1T','기구호환 OK'])
        self.assertIn(self.cat.dataset_version, '\n'.join(result.details))

    def test_catalogue_review_shows_research_and_conflict(self):
        candidate = next(iter(self.cat.staged_rows.values()))
        header = ['No.', 'TYPE', 'SPECIFICATION', 'MAKER']
        table = SimpleNamespace(header=header,
                                rows=[dict(zip(header, x)) for x in [('1','BACKSHELL','RT0B-12CG-NS1','AMPHENOL'),
                                      ('2','CONNECTOR',candidate['part_number'],candidate['manufacturer']),
                                      ('3','CONTACT','1827587-2','MOLEX')]],
                                row_rects=[pymupdf.Rect(0, i*10, 80, i*10+10) for i in range(3)])
        ctx = SimpleNamespace(results={review.PART_LIST: SimpleNamespace(data=table)}, page=lambda _key: SimpleNamespace(number=0))
        with patch('partsdb._db', self.db):
            result = review.check_catalog_parts(ctx)
        self.assertEqual(result.status, 'warn')
        self.assertEqual([r[4] for r in result.table.rows], ['등록 / 사양 충돌','조사 후보 / 사양 미확인','제조사 불일치 / 확인 필요'])
        self.assertIn('clamp_min_mm: 사양 충돌', '\n'.join(result.table.row_details[0]))
        self.assertEqual(len(result.table.row_details), 3)
        self.assertIn(self.cat.dataset_version, '\n'.join(result.details))

    def test_registered_cable_runs_wire_comparison(self):
        pin = self.part('39-00-0038', 'MOLEX')
        cable = self.part('7000-74711-3780250', 'MURRELEKTRONIK')
        # Fixture facts added only in memory. Current actual cable lacks verified size.
        key = (cable.pn, 'conductor_awg')
        old = list(self.cat.facts.get(key, []))
        try:
            self.cat.facts[key] = [{'value': 19, 'evidence_scope':'EXACT_PRODUCT','source_url':'https://example.invalid/test-only'}]
            self.assertEqual(self.db.check_pair(pin,cable)[0], 'ng')
            self.assertEqual(self.db.check_pair(cable,pin)[0], 'ng')
            with patch('partsdb._db', self.db):
                a = PartRef('1', pin.part_number, None, db=pin)
                b = PartRef('2', cable.part_number, None, db=cable, part_type='CABLE')
                self.assertEqual(check_pair_offline(a,b)[0], 'ng')
                b.spec += ' AWG20'
                self.assertEqual(check_pair_offline(a,b)[0], 'unknown')
            self.cat.facts[key][0]['value'] = 20
            self.assertEqual(self.db.check_pair(pin,cable)[0], 'unknown')
        finally:
            self.cat.facts[key] = old

    def test_clamp_thread_and_wire_inputs(self):
        backshell = self.part('RT0B-12CG-NS1', 'AMPHENOL')
        result = self.cat.check_cable_od(backshell, 20)
        self.assertEqual(result[0], 'unknown')
        self.assertIn('상충', '\n'.join(result[1]))
        pin = self.part('SS12A1T', 'AMPHENOL')
        self.assertEqual(self.cat.check_wire(pin, awg=22)[0], 'ng')
        result = self.cat.check_wire(pin, sq=10)
        self.assertEqual(result[0], 'unknown')
        self.assertIn('충돌', '\n'.join(result[1]))
        self.assertIsNone(wire_inputs('CABLE 1/0 AWG', 'WIRE'))
        self.assertIsNone(wire_inputs('CABLE AWG22 + AWG18', 'WIRE'))
        self.assertIsNone(wire_inputs('CABLE 0.5SQ + 1.5SQ', 'WIRE'))

if __name__ == '__main__':
    unittest.main()
