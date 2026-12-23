import os
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook
from partsdb import PartsDb
from etch_db import wire_inputs, awg_set


def sheet(book, name, headers, rows):
    ws = book.create_sheet(name)
    ws.append(["Title"])
    ws.append(["Description"])
    ws.append([])
    ws.append(["표시\n" + h for h in headers])
    for row in rows:
        ws.append(row)


def fixture(path):
    b = Workbook()
    b.remove(b.active)
    master = ["part_id", "manufacturer", "part_number", "category", "family",
              "evidence_status", "engineering_approval"]
    sheet(b, "02_품목마스터", master, [
        ("A", "TE Connectivity", "1-1827863-1", "CONNECTOR", "D1100", "CATALOG_VERIFIED", "NOT_REVIEWED"),
        ("B", "TE Connectivity", "1827572-2", "CONTACT", "D1000", "CATALOG_VERIFIED", "NOT_REVIEWED"),
        ("C", "TE Connectivity", "1827570-2", "CONTACT", "D1000", "CATALOG_VERIFIED", "NOT_REVIEWED"),
        ("D", "MOLEX", "0039000038", "CONTACT", "Mini-Fit Jr.", "CATALOG_VERIFIED", "NOT_REVIEWED"),
        ("E", "MOLEX", "0039000040", "CONTACT", "Mini-Fit Jr.", "CATALOG_VERIFIED", "NOT_REVIEWED"),
        ("F", "MOLEX", "0430200400", "CONNECTOR", "Micro-Fit 3.0", "CATALOG_VERIFIED", "NOT_REVIEWED"),
        ("G", "DDK", "17JE-13090-02-D1", "CONNECTOR", "17JE", "UNVERIFIED", "NOT_REVIEWED"),
        ("H", "DDK", "17JE-13090-02-D1-A", "CONNECTOR", "17JE", "UNVERIFIED", "NOT_REVIEWED"),
        ("J", "LAPP", "53112020", "GLAND", "SKINTOP", "CATALOG_VERIFIED", "NOT_REVIEWED"),
    ])
    for name in ("04_커넥터", "05_핀접점", "06_기구글랜드", "07_전선열전대"):
        sheet(b, name, ["part_id"], [])
    url = "https://example.invalid/catalogue-test-fixture"
    sheet(b, "08_사양근거", ["part_id", "field", "value", "evidence_scope", "source_url"], [
        ("D", "wire_awg_set", "18,20,22,24", "EXACT_PRODUCT", url),
        ("D", "insulation_min_mm", 1.3, "EXACT_PRODUCT", url),
        ("D", "insulation_max_mm", 3.1, "EXACT_PRODUCT", url),
        ("D", "wire_min_mm2", 0.2, "PRODUCT_FAMILY", url),
        ("D", "wire_max_mm2", 0.8, "PRODUCT_FAMILY", url),
        ("J", "clamp_min_mm", 7, "EXACT_PRODUCT", url),
        ("J", "clamp_max_mm", 13, "EXACT_PRODUCT", url),
    ])
    sheet(b, "09_호환관계", ["relation_id", "manufacturer_a", "entity_a", "relation_type", "manufacturer_b", "entity_b", "catalog_decision", "evidence_status", "conditions", "source_url", "part_id_a", "part_id_b"], [
        ("R1", "TE Connectivity", "1-1827863-1", "REJECTS_CONTACT", "TE Connectivity", "1827572-2", "INCOMPATIBLE", "CATALOG_RULE", "D1100 exclusion", url, "A", "B"),
        ("R2", "TE Connectivity", "1-1827863-1", "USES_CONTACT", "TE Connectivity", "1827570-2", "CONDITIONAL", "CATALOG_RULE", "check application", url, "A", "C"),
        ("R3", "TE Connectivity", "1-1827863-1", "USES_CONTACT", "TE Connectivity", "1827572-2", "CONDITIONAL", "CATALOG_RULE", "conflicting positive", url, "A", "B"),
        ("R4", "MOLEX", "0430200400", "REJECTS_CONTACT", "MOLEX", "43031-5xxx", "NG", "CATALOG_VERIFIED", "TPA only", url, "F", None),
    ])
    sheet(b, "19_원문매핑", ["part_id", "component_text", "component_role", "manufacturer_original", "original_specification"], [
        ("D", "39-00-0038 (18-24AWG)", "SINGLE", "MOLEX", "39-00-0038 (18-24AWG)"),
    ])
    sheet(b, "22_Molex품번대조", ["part_id", "sample_alias", "identity_status"], [
        ("E", "5558T", "CATALOG_ALIAS_CONFIRMED"),
    ])
    b.save(path)
    b.close()


class EtchTests(unittest.TestCase):
    def test_catalog_and_checks(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "db.xlsx"
            fixture(path)
            d = PartsDb(str(path))
            d.load()
            self.assertFalse(d.error, d.error)
            self.assertEqual(d.schema, "etch_v2")
            self.assertEqual(len(d.parts), 9)
            a = d.find("1-1827863-1", "AMP")
            b = d.find("1827572-2", "TE")
            c = d.find("1827570-2", "TE")
            self.assertEqual(d.check_pair(a, b)[0], "ng")
            self.assertEqual(d.check_pair(b, a)[0], "ng")
            self.assertEqual(d.check_pair(a, c)[0], "unknown")
            pin = d.find("39-00-0038")
            self.assertEqual(pin.part_number, "0039000038")
            self.assertEqual(d.find("39-00-0038 (18-24AWG)", "MOLEX"), pin)
            self.assertIsNone(d.find("39-00-0038", "JST"))
            self.assertEqual(d.find("5558T").part_number, "0039000040")
            self.assertNotEqual(d.find("17JE-13090-02-D1"), d.find("17JE-13090-02-D1-A"))
            self.assertIsNone(d.find("17JE-13090-02-D1-Z"))
            self.assertEqual(d.etch.check_wire(pin, awg=19)[0], "ng")
            self.assertEqual(d.etch.check_wire(pin, awg=20)[0], "unknown")
            self.assertEqual(d.etch.check_wire(pin, sq=1.5)[0], "unknown")
            self.assertEqual(d.etch.check_wire(pin, insulation=4)[0], "ng")
            self.assertIsNone(d.find_wire("UL1007 AWG22"))
            gland = d.find("53112020", "LAPP")
            self.assertEqual(d.check_cable_od(gland, 14, "test")[0], "ng")
            self.assertEqual(d.check_cable_od(gland, 8, "test")[0], "unknown")
            housing = d.find("0430200400")
            self.assertEqual(d.etch.exclusions(housing, None, maker_b="MOLEX", spec_b="43031-5123")[0], "ng")
            self.assertIsNone(d.etch.exclusions(housing, None, maker_b="JST", spec_b="43031-5123"))

    def test_wire_types(self):
        self.assertEqual(awg_set("18,20,22,24"), {18,20,22,24})
        self.assertEqual(awg_set("14..12"), {12,13,14})
        self.assertIsNone(wire_inputs("39-00-0038 (18-24AWG)", "PIN"))
        self.assertIsNone(wire_inputs("1827570-2 (22AWG)"))
        self.assertEqual(wire_inputs("UL1007 AWG22", "WIRE")["awg"], 22)
        self.assertEqual(wire_inputs("CABLE 1.5SQ CABLE OD 10", "CABLE")["cable_od"], 10)

    def test_real_bundled_workbook(self):
        path = Path(__file__).resolve().parents[1] / "data" / "harness_parts_db.xlsx"
        d = PartsDb(str(path))
        d.load()
        self.assertFalse(d.error, d.error)
        self.assertTrue(d.parts)
        self.assertEqual(d.schema, "etch_v2")
        from zipfile import ZipFile
        with ZipFile(path) as z:
            self.assertIsNone(z.testzip())
            self.assertFalse(any(n.startswith(("xl/tables/", "xl/drawings/", "xl/comments/", "xl/charts/")) for n in z.namelist()))
        self.assertGreaterEqual(len(d.etch.relations), 63)
        self.assertGreaterEqual(len(d.parts), 230)
        self.assertEqual(d.find("5558T", "MOLEX").part_number, "0039000040")
        self.assertEqual(d.find("39012040", "MOLEX").part_number, "0039012040")
        self.assertEqual(d.check_pair(d.find("1-1827863-1", "TE"), d.find("1827572-2", "TE"))[0], "ng")
        self.assertEqual(d.check_pair(d.find("39012040", "MOLEX"), d.find("39-00-0038", "MOLEX"))[0], "unknown")
        self.assertEqual(d.find("5559-08P-210", "MOLEX").part_number, "0039012086")
        self.assertTrue(d.etch.check_thread_annotation(d.find("17JE-09H-1C-CF", "DDK"), "17JE-09H-1C-CF (M3 Bolt)"))
        self.assertTrue(Path(path.parent / "harness_parts_db_legacy.xlsx").is_file())
        wire = d.find_wire("ILSAN UL1007 AWG22", "WIRE")
        self.assertIsNotNone(wire)
        self.assertIn("구 DB 참고값", wire.note)
        from assembly import PartRef, check_pair_offline
        from unittest.mock import patch
        pin = d.find("39-00-0038", "MOLEX")
        with patch("partsdb._db", d):
            x = PartRef("1", "39-00-0038", None, db=pin)
            y = PartRef("2", "UL1007 AWG19", None, part_type="WIRE")
            self.assertEqual(check_pair_offline(x, y)[0], "ng")
            y.spec = "UL1007 AWG20"
            self.assertEqual(check_pair_offline(x, y)[0], "unknown")
            y.spec, y.part_type = "OTHER-PIN (19AWG)", "PIN"
            self.assertEqual(check_pair_offline(x, y)[0], "unknown")

    def test_migration_preserves_legacy(self):
        import shutil
        from apppaths import _migrate_legacy_db, _workbook_schema
        data = Path(__file__).resolve().parents[1] / "data"
        with tempfile.TemporaryDirectory() as folder:
            destination = Path(folder) / "harness_parts_db.xlsx"
            source = data / "harness_parts_db.xlsx"
            shutil.copy2(data / "harness_parts_db_legacy.xlsx", destination)
            old = destination.read_bytes()
            backup = _migrate_legacy_db(source, destination)
            self.assertEqual(Path(backup).read_bytes(), old)
            self.assertEqual(destination.read_bytes(), source.read_bytes())
            self.assertEqual(_workbook_schema(destination), "etch_v2")
            self.assertIsNone(_migrate_legacy_db(source, destination))

    def test_migration_repairs_only_exact_shipped_v2(self):
        import hashlib
        from unittest.mock import patch
        from openpyxl import load_workbook
        from apppaths import _migrate_legacy_db
        source = Path(__file__).resolve().parents[1] / "data" / "harness_parts_db.xlsx"
        with tempfile.TemporaryDirectory() as folder:
            destination = Path(folder) / "harness_parts_db.xlsx"
            workbook = load_workbook(source)
            workbook["02_품목마스터"]["R5"] = "user edit"
            workbook.save(destination)
            workbook.close()
            old_bytes = destination.read_bytes()
            self.assertIsNone(_migrate_legacy_db(source, destination))
            self.assertEqual(destination.read_bytes(), old_bytes)
            with patch("apppaths.REPAIR_DB_SHA256", {hashlib.sha256(old_bytes).hexdigest()}):
                backup = _migrate_legacy_db(source, destination)
                self.assertEqual(Path(backup).read_bytes(), old_bytes)
                self.assertIn("before_repair", Path(backup).name)
                self.assertEqual(destination.read_bytes(), source.read_bytes())
                self.assertIsNone(_migrate_legacy_db(source, destination))


if __name__ == "__main__":
    unittest.main()
