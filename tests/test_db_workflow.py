"""Offline synthetic fixtures only; no real products or API credentials."""
from pathlib import Path
import tempfile
import threading
import time
import tkinter as tk
import unittest
from unittest.mock import Mock, patch
import urllib.error
from types import SimpleNamespace
from openpyxl import load_workbook
from db_catalog import Catalog, CatalogError, SCHEMA, digest, fill_sheet, key, template
from db_provider import DigiKey, LookupError, NoRedirect, decode, update
from db_integration import table_items


def part(mpn='001-A', maker='TEST'):
    record = dict.fromkeys(SCHEMA['Parts'], '')
    record.update(manufacturer=maker, mpn=mpn, series='TEST-SERIES', source='TEST FIXTURE', source_url='https://example.invalid', checked_at='2026-12-22')
    return record


def relation(verdict='OK'):
    record = dict.fromkeys(SCHEMA['Relations'], '')
    record.update(manufacturer_a='TEST', mpn_a='001-A', manufacturer_b='TEST', mpn_b='002-B', relation='mating', verdict=verdict, approval='approved', scope='mechanical', source='TEST FIXTURE', source_url='https://example.invalid', reason='Test-only explicit relationship', checked_at='2026-12-22')
    return record


def remote():
    return {'ManufacturerProductNumber': '001-A', 'Manufacturer': {'Name': 'TEST'}, 'ProductVariations': [{'DigiKeyProductNumber': 'TEST-ND'}], 'ProductUrl': 'https://example.invalid', 'Parameters': [{'ParameterText': 'Pitch', 'ValueText': '2.5mm'}]}


class CatalogTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.catalog = Catalog(Path(self.tmp.name) / 'missing_parts.xlsx')

    def add(self, spec='001-A', source='a'):
        self.catalog.collect([{'spec': spec, 'maker': 'TEST'}], source * 64)
        return self.catalog.read()['MissingParts'][0]

    def confirmed(self):
        record = self.add()
        self.catalog.confirm(record['id'], 'TEST', '001-A')
        return self.catalog.read()['MissingParts'][0]

    def test_empty_catalog_ignores_legacy_database(self):
        (Path(self.tmp.name) / 'harness_parts_db.xlsx').write_bytes(b'broken legacy')
        self.assertTrue(all(not rows for rows in self.catalog.read().values()))

    def test_repeated_review_and_unique_drawing_counts(self):
        self.add()
        before = self.catalog.path.read_bytes()
        self.add()
        self.assertEqual(before, self.catalog.path.read_bytes())
        self.add(source='b')
        data = self.catalog.read()
        self.assertEqual(len(data['MissingParts']), 1)
        self.assertEqual(len(data['_Seen']), 2)
        self.assertTrue(list((self.catalog.path.parent / 'db_backups').glob('*.xlsx')))

    def test_formula_like_text_and_leading_zeros(self):
        self.add('=HYPERLINK("https://example.invalid")')
        self.add('001-A', 'b')
        book = load_workbook(self.catalog.path)
        try:
            self.assertEqual(book['MissingParts']['B2'].data_type, 's')
            self.assertEqual(book['MissingParts']['B3'].value, '001-A')
        finally:
            book.close()

    def test_confirmation_required_before_network(self):
        record = self.add()
        provider = Mock()
        with self.assertRaises(CatalogError):
            update(self.catalog, provider, [record['id']])
        provider.lookup.assert_not_called()

    def test_provider_permission_required_before_network(self):
        record = self.confirmed()
        provider = DigiKey('id', 'secret', '0', permit='', company=True)
        provider.permit = ''
        provider.lookup = Mock()
        with self.assertRaises(CatalogError):
            update(self.catalog, provider, [record['id']])
        provider.lookup.assert_not_called()

    def test_success_saves_specs_but_not_automatic_compatibility(self):
        record = self.confirmed()
        provider = Mock()
        provider.lookup.return_value = (part(), [])
        self.assertEqual(update(self.catalog, provider, [record['id']])['updated'], 1)
        self.assertEqual(len(self.catalog.read()['Parts']), 1)
        self.assertEqual(self.catalog.collect([{'spec': '001-A', 'maker': 'TEST'}], 'b' * 64)['missing'], 0)
        self.assertEqual(self.catalog.pair({'spec': '001-A'}, {'spec': '002-B'})[0], 'unknown')

    def test_wrong_response_identity_never_inserted(self):
        record = self.confirmed()
        with self.assertRaises(CatalogError):
            self.catalog.finish(record, part('001-B'), status='updated')
        self.assertFalse(self.catalog.read()['Parts'])

    def test_identity_edit_during_lookup_discards_response(self):
        record = self.confirmed()
        self.catalog.confirm(record['id'], 'TEST', '001-B')
        with self.assertRaises(CatalogError):
            self.catalog.finish(record, part(), status='updated')

    def test_rate_limit_stops_batch_and_preserves_remaining_queue(self):
        self.add()
        self.add('002-B', 'b')
        rows = self.catalog.read()['MissingParts']
        for record in rows:
            self.catalog.confirm(record['id'], 'TEST', record['query_mpn'])
        provider = Mock()
        provider.lookup.side_effect = LookupError('error', 'quota', True)
        self.assertEqual(update(self.catalog, provider, [r['id'] for r in rows])['error'], 1)
        self.assertEqual(provider.lookup.call_count, 1)
        self.assertEqual(self.catalog.read()['MissingParts'][1]['status'], 'pending')

    def test_cancel_before_request(self):
        record = self.confirmed()
        event = threading.Event()
        event.set()
        provider = Mock()
        self.assertEqual(update(self.catalog, provider, [record['id']], event)['cancelled'], 1)
        provider.lookup.assert_not_called()

    def test_failed_replace_preserves_existing_workbook(self):
        self.add()
        before = self.catalog.path.read_bytes()
        with patch('db_catalog.os.replace', side_effect=PermissionError):
            with self.assertRaises(CatalogError):
                self.add('002-B', 'b')
        self.assertEqual(before, self.catalog.path.read_bytes())
        self.assertFalse(self.catalog.path.with_suffix('.lock').exists())

    def test_existing_writer_lock_is_not_removed(self):
        self.catalog.read()
        lock = self.catalog.path.with_suffix('.lock')
        lock.write_text('999')
        with self.assertRaises(CatalogError):
            self.add()
        self.assertTrue(lock.exists())

    def test_corrupt_file_is_not_replaced(self):
        self.catalog.path.write_bytes(b'broken')
        with self.assertRaises(CatalogError):
            self.add()
        self.assertEqual(self.catalog.path.read_bytes(), b'broken')

    def test_authorized_import_requires_sources_and_preserves_custom_sheets(self):
        self.catalog.read()
        book = load_workbook(self.catalog.path)
        book.create_sheet('Notes')['A1'] = 'keep'
        book.save(self.catalog.path)
        book.close()
        path = Path(self.tmp.name) / 'import.xlsx'
        template(path)
        book = load_workbook(path)
        fill_sheet(book, 'Parts', [part()])
        book.save(path)
        book.close()
        self.catalog.import_file(path)
        book = load_workbook(self.catalog.path)
        self.assertEqual(book['Notes']['A1'].value, 'keep')
        book.close()
        invalid = part()
        invalid['source_url'] = ''
        book = load_workbook(path)
        fill_sheet(book, 'Parts', [invalid])
        book.save(path)
        book.close()
        with self.assertRaises(CatalogError):
            self.catalog.import_file(path)

    def test_same_series_is_not_ok_only_approved_relationships(self):
        self.catalog.transaction(lambda data: (data['Parts'].extend([part(), part('002-B')]), True))
        a, b = {'spec': '001-A', 'maker': 'TEST'}, {'spec': '002-B', 'maker': 'TEST'}
        self.assertEqual(self.catalog.pair(a, b)[0], 'unknown')
        self.catalog.transaction(lambda data: (data['Relations'].append(relation()), True))
        self.assertEqual(self.catalog.pair(b, a)[0], 'ok')
        self.catalog.transaction(lambda data: (data['Relations'].append(relation('NG')), True))
        self.assertEqual(self.catalog.pair(a, b)[0], 'unknown')

    def test_manufacturers_suffixes_and_zeros_are_distinct(self):
        data = {name: [] for name in SCHEMA}
        data['Parts'] = [part(), part(maker='OTHER')]
        self.assertIsNone(Catalog.find(data, '001-A'))
        self.assertEqual(Catalog.find(data, '001-A', 'OTHER')['manufacturer'], 'OTHER')
        self.assertNotEqual(key('TEST', '001-A'), key('TEST', '1-A'))
        self.assertNotEqual(key('TEST', '001-A'), key('TEST', '001A'))

    def test_misdetected_part_list_header_is_not_collected(self):
        table = SimpleNamespace(header=['1', 'PIN', 'TEST'], rows=[])
        with self.assertRaises(CatalogError):
            table_items(table)
        table.header = ['No.', 'Type', 'Maker', 'Specification']
        table.rows = [{'No.': '1', 'Type': 'PIN', 'Maker': 'TEST', 'Specification': '001-A'}]
        self.assertEqual(table_items(table), [{'spec': '001-A', 'maker': 'TEST', 'kind': 'PIN'}])


class ProviderTests(unittest.TestCase):
    def test_exact_identity_and_sku_endpoints(self):
        provider = DigiKey('id', 'secret', '0', 'test-permit', True)
        provider.request = Mock(side_effect=[{'Products': [remote()]}, {'Product': remote()}, {'ProductAssociations': {}}])
        row, relations = provider.lookup('001-A', 'TEST')
        self.assertEqual(row['pitch'], '2.5mm')
        self.assertFalse(relations)
        self.assertEqual(provider.request.call_args_list[0].args[2]['Keywords'], '001-A')
        self.assertTrue(provider.request.call_args_list[1].args[1].endswith('/TEST-ND/productdetails'))

    def test_wrong_suffix_or_manufacturer_is_rejected(self):
        for maker, mpn in [('TEST', '001'), ('OTHER', '001-A')]:
            provider = DigiKey('id', 'secret', '0', 'test-permit', True)
            provider.request = Mock(return_value={'Products': [remote()]})
            with self.assertRaises(LookupError):
                provider.lookup(mpn, maker)

    def test_productdetails_identity_is_rechecked(self):
        wrong = remote()
        wrong['ManufacturerProductNumber'] = '002-B'
        provider = DigiKey('id', 'secret', '0', 'test-permit', True)
        provider.request = Mock(side_effect=[{'Products': [remote()]}, {'Product': wrong}])
        with self.assertRaises(LookupError):
            provider.lookup('001-A', 'TEST')

    def test_relations_start_pending_and_remain_distinct(self):
        other = remote()
        other['ManufacturerProductNumber'] = '002-B'
        _, relations = decode(remote(), {'ProductAssociations': {'MatingProducts': [other], 'AssociatedProducts': [other]}})
        self.assertEqual({r['relation'] for r in relations}, {'mating', 'associated'})
        self.assertTrue(all(r['verdict'] == 'UNKNOWN' and r['approval'] == 'pending' for r in relations))

    def test_empty_specifications_are_not_success(self):
        product = remote()
        product['Parameters'] = []
        with self.assertRaises(LookupError):
            decode(product, {})

    def test_auth_error_redacts_secret_and_stops(self):
        provider = DigiKey('id', 'secret', '0', 'test-permit', True)
        provider.opener.open = Mock(side_effect=urllib.error.HTTPError('url', 403, 'secret', {}, None))
        with self.assertRaises(LookupError) as error:
            provider.request('POST', '/v1/oauth2/token', {}, token=True)
        self.assertNotIn('secret', str(error.exception))
        self.assertTrue(error.exception.stop)

    def test_no_credentials_forwarded_to_redirect(self):
        self.assertIsNone(NoRedirect().redirect_request(None, None, 302, '', {}, 'https://example.invalid'))


class GuiTests(unittest.TestCase):
    def test_real_tk_queue_and_worker(self):
        from db_manager import Manager
        try:
            root = tk.Tk()
        except tk.TclError as exc:
            if 'display' in str(exc).lower():
                self.skipTest('No display; Windows CI runs real Tk.')
            raise
        root.withdraw()
        try:
            with tempfile.TemporaryDirectory() as tmp:
                catalog = Catalog(Path(tmp) / 'db.xlsx')
                catalog.collect([{'spec': '001-A', 'maker': 'TEST'}], 'a' * 64)
                row = catalog.read()['MissingParts'][0]
                catalog.confirm(row['id'], 'TEST', '001-A')
                ui = Manager(root, catalog)
                root.update()
                self.assertEqual(len(ui.tree.get_children()), 1)
                provider = Mock()
                provider.lookup.return_value = (part(), [])
                ui.start(lambda: update(catalog, provider, [row['id']]))
                end = time.monotonic() + 10
                while ui.busy and time.monotonic() < end:
                    root.update()
                    time.sleep(.02)
                self.assertFalse(ui.busy)
                self.assertEqual(catalog.read()['MissingParts'][0]['status'], 'updated')
                ui.close()
        finally:
            root.destroy()


class IntegrationTests(unittest.TestCase):
    def test_registry_preserves_geometry_and_is_idempotent(self):
        import review
        from db_integration import install, COLLECTION
        old = list(review.CHECKS)
        geometry = {name: fn for name, fn, types in old if name in (review.PART_LIST, review.REGIONS, review.PART_NUMBERS)}
        try:
            with tempfile.TemporaryDirectory() as tmp:
                catalog = Catalog(Path(tmp) / 'db.xlsx')
                install(catalog)
                install(catalog)
                self.assertEqual(sum(name == COLLECTION for name, fn, types in review.CHECKS), 1)
                for name, fn, types in review.CHECKS:
                    if name in geometry:
                        self.assertIs(fn, geometry[name])
        finally:
            review.CHECKS[:] = old

    def test_sample_drawings_collect_without_network(self):
        import review
        import excel_pdf
        import pymupdf
        from db_integration import install, COLLECTION
        old = list(review.CHECKS)
        try:
            with tempfile.TemporaryDirectory() as tmp:
                catalog = Catalog(Path(tmp) / 'db.xlsx')
                install(catalog)
                items = excel_pdf.extract_pdfs(str(Path(__file__).parent / 'data' / 'multi_pdf.xlsx'))
                self.assertTrue(items)
                with patch('digikey.client', side_effect=AssertionError('Legacy online lookup must not run')):
                    for item in items:
                        with pymupdf.open(stream=item.data, filetype='pdf') as doc:
                            self.assertEqual(digest(doc), digest(doc))
                            results = review.run_review(doc, '', 'harness')
                            result = next(r for r in results if r.name == COLLECTION)
                            self.assertIsNotNone(result.data, result.summary)
                            self.assertGreater(result.data['missing'], 0)
                            assembly = next(r for r in results if r.name == review.ASSEMBLY)
                            self.assertFalse(assembly.summary.startswith('오류:'), assembly.summary)
                            self.assertNotIn('Traceback', '\n'.join(assembly.details))
                self.assertTrue(catalog.read()['MissingParts'])
                self.assertFalse(catalog.read()['Parts'])
        finally:
            review.CHECKS[:] = old


if __name__ == '__main__':
    unittest.main()
