"""Local Excel queue/catalog. No network and no seeded/legacy parts DB."""
from __future__ import annotations
import contextlib
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import sys
import tempfile
import unicodedata
from datetime import datetime, timezone
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

SCHEMA = {
    'MissingParts': ['id', 'raw_spec', 'raw_manufacturer', 'kind', 'query_mpn', 'query_manufacturer', 'confirmed', 'status', 'message', 'first_seen', 'last_seen'],
    'Parts': ['manufacturer', 'mpn', 'category', 'series', 'description', 'pitch', 'positions', 'contact_type', 'wire_gauge', 'insulation_diameter', 'voltage', 'current', 'termination', 'datasheet_url', 'source', 'source_url', 'checked_at', 'parameters_json'],
    'Relations': ['manufacturer_a', 'mpn_a', 'manufacturer_b', 'mpn_b', 'relation', 'verdict', 'approval', 'scope', 'source', 'source_url', 'reason', 'checked_at'],
    '_Seen': ['id', 'drawing_hash'],
}

class CatalogError(Exception):
    pass


def text(value):
    return '' if value is None else str(value).strip()


def norm(value):
    # Preserve punctuation, suffixes and leading zeros; no fuzzy identity matching.
    return re.sub(r'\s+', '', unicodedata.normalize('NFKC', text(value))).upper()


def key(maker, mpn):
    return norm(maker), norm(mpn)


def stamp():
    return datetime.now(timezone.utc).isoformat(timespec='microseconds')


def default_path():
    root = Path(sys.executable if getattr(sys, 'frozen', False) else __file__).resolve().parent
    return Path(os.environ.get('HARNESS_DB_WORKSPACE') or root / 'data' / 'missing_parts.xlsx')


def digest(doc, path=''):
    h = hashlib.sha256()
    if path and Path(path).is_file():
        with open(path, 'rb') as f:
            for block in iter(lambda: f.read(1024 * 1024), b''):
                h.update(block)
    else:
        h.update(doc.tobytes(no_new_id=True))
    return h.hexdigest()


def signature(path):
    return (path.stat().st_mtime_ns, path.stat().st_size) if path.exists() else None


def read_book(path, partial=False):
    if not Path(path).exists():
        return {name: [] for name in SCHEMA}
    try:
        wb = load_workbook(path, read_only=True, data_only=False)
        result = {}
        try:
            for name, columns in SCHEMA.items():
                if name not in wb.sheetnames:
                    if not partial:
                        raise CatalogError('필수 시트가 없습니다: ' + name)
                    result[name] = []
                    continue
                ws = wb[name]
                ws.reset_dimensions()
                rows = iter(ws.iter_rows())
                headers = [c.value for c in next(rows, ())]
                while headers and headers[-1] is None:
                    headers.pop()
                if headers != columns:
                    raise CatalogError('열 이름/순서가 다릅니다. 원래 양식을 사용하세요: ' + name)
                result[name] = []
                for cells in rows:
                    if not any(c.value is not None for c in cells):
                        continue
                    if any(c.data_type == 'f' for c in cells):
                        raise CatalogError('수식은 허용하지 않습니다. 값을 텍스트로 붙여넣으세요.')
                    if any(c.value is not None for c in cells[len(columns):]):
                        raise CatalogError('예상하지 않은 추가 열: ' + name)
                    result[name].append({k: text(cells[i].value) if i < len(cells) else '' for i, k in enumerate(columns)})
        finally:
            wb.close()
        return result
    except CatalogError:
        raise
    except Exception as exc:
        raise CatalogError('엑셀을 읽지 못했습니다. 파일 형식, 접근 권한 및 Excel 잠금을 확인하세요.') from exc


def blank_book():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Guide'
    for row in [
        ('SEMES 부품 DB', '미등록 목록 / 출처가 있는 사양 / 검증된 결합 관계'),
        ('MissingParts', '도면 원문은 로컬에 보관합니다. 조회 전 정확한 제조사와 전체 품번을 확인하세요.'),
        ('Parts', '사양 등록은 결합 가능 판정과 다릅니다. 제조사, 품번, 출처 및 확인일을 보존하세요.'),
        ('Relations', '승인된 mechanical 범위의 mating/use_with 관계와 출처가 있을 때만 OK/NG로 판정합니다.'),
        ('품번', '텍스트 형식으로 입력하세요. 앞자리 0, 접미사, 구분기호를 임의로 제거하지 마세요.'),
        ('DigiKey', '기본 API 약관은 자체 DB 구축/갱신을 제한합니다. 저장·일괄조회 용도의 별도 허가가 필요합니다.'),
        ('공식 약관', 'https://developer.digikey.com/api-user-agreement'),
        ('보안', '업데이트를 승인한 품번만 조회합니다. 도면, 파일명, 수량, 원문 설명은 전송하지 않습니다.'),
        ('백업', '기존 파일은 교체 전에 db_backups 폴더에 백업합니다. 업데이트 전 Excel을 닫으세요.'),
        ('_Seen', '로컬 SHA256으로 같은 PDF의 반복 검토를 구분합니다. 도면 수는 부품 수량이 아닙니다.'),
    ]:
        ws.append(row)
    ws.column_dimensions['A'].width, ws.column_dimensions['B'].width = 25, 105
    ws.freeze_panes = 'A2'
    ws.sheet_view.showGridLines = False
    for row in ws:
        ws.row_dimensions[row[0].row].height = 36
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical='top')
    for c in ws[1]:
        c.font = Font(bold=True, color='FFFFFF', size=13)
        c.fill = PatternFill('solid', fgColor='17394C')
    return wb


def fill_sheet(wb, name, rows):
    ws = wb[name] if name in wb.sheetnames else wb.create_sheet(name)
    ws.delete_rows(1, ws.max_row)
    ws.append(SCHEMA[name])
    for c in ws[1]:
        c.font = Font(bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor='17394C')
        c.alignment = Alignment(wrap_text=True, vertical='center')
    for i, row in enumerate(rows, 2):
        for j, field in enumerate(SCHEMA[name], 1):
            value = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', text(row.get(field)))
            if len(value) > 32767:
                raise CatalogError('엑셀 셀 길이 제한 초과입니다. 품번을 잘라서 저장하지 않습니다.')
            c = ws.cell(i, j)
            c.value, c.data_type, c.number_format = value, 's', '@'
            c.font = Font(name='Calibri', size=11, color='1565C0' if field in ('query_mpn', 'query_manufacturer', 'confirmed', 'approval', 'verdict', 'scope', 'reason') else '28734A')
            c.alignment = Alignment(wrap_text=True, vertical='top')
    for i, field in enumerate(SCHEMA[name], 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = 46 if field in ('raw_spec', 'description', 'message', 'reason', 'source_url') else 25
    ws.freeze_panes, ws.auto_filter.ref = 'B2', ws.dimensions
    ws.row_dimensions[1].height = 32
    ws.sheet_view.showGridLines = False
    if name.startswith('_'):
        ws.sheet_state = 'hidden'
    if name == 'MissingParts':
        ws.column_dimensions['A'].hidden = True


def part_key(r):
    return key(r['manufacturer'], r['mpn'])


def relation_key(r):
    return key(r['manufacturer_a'], r['mpn_a']), key(r['manufacturer_b'], r['mpn_b']), r['relation'], r['scope']


def validate_part(r):
    if any(not text(r.get(k)) for k in ('manufacturer', 'mpn', 'source', 'source_url', 'checked_at')):
        raise CatalogError('사양에는 제조사, 전체 품번, 출처, 출처 URL/문서 위치, 확인일이 필요합니다.')
    if r.get('parameters_json'):
        try:
            if not isinstance(json.loads(r['parameters_json']), dict):
                raise ValueError()
        except (ValueError, TypeError) as exc:
            raise CatalogError('parameters_json은 JSON 객체여야 합니다.') from exc


def validate_relation(r):
    if r.get('approval') == 'approved':
        fields = ('manufacturer_a', 'mpn_a', 'manufacturer_b', 'mpn_b', 'source', 'source_url', 'reason', 'checked_at')
        if any(not text(r.get(k)) for k in fields) or r.get('scope') != 'mechanical' or r.get('relation') not in ('mating', 'use_with') or r.get('verdict') not in ('OK', 'NG'):
            raise CatalogError('승인 관계에는 두 부품 식별자, mechanical 범위, mating/use_with, OK/NG, 출처·사유·확인일이 필요합니다.')


def upsert(rows, record, identity):
    hits = [r for r in rows if identity(r) == identity(record)]
    if len(hits) > 1:
        raise CatalogError('DB에 중복된 식별자가 있습니다. 먼저 정리하세요.')
    if hits:
        hits[0].update({k: v for k, v in record.items() if text(v)})
    else:
        rows.append(dict(record))


class Catalog:
    def __init__(self, path=None):
        self.path = Path(path) if path is not None else default_path()

    @contextlib.contextmanager
    def lock(self):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        path = self.path.with_suffix('.lock')
        try:
            fd = os.open(path, os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o600)
        except FileExistsError as exc:
            raise CatalogError('DB 사용 중입니다. 비정상 종료로 남은 .lock은 모든 프로그램을 종료한 뒤에만 삭제하세요.') from exc
        try:
            with os.fdopen(fd, 'w') as f:
                f.write(str(os.getpid()))
            yield
        finally:
            path.unlink(missing_ok=True)

    def transaction(self, action):
        with self.lock():
            sig = signature(self.path)
            data = read_book(self.path)
            result, changed = action(data)
            if not changed and sig is not None:
                return result
            if signature(self.path) != sig:
                raise CatalogError('다른 프로그램이 파일을 수정했습니다. 다시 불러오세요.')
            wb = load_workbook(self.path) if self.path.exists() else blank_book()
            temp = None
            try:
                for name in SCHEMA:
                    fill_sheet(wb, name, data[name])
                fd, temp = tempfile.mkstemp(dir=self.path.parent, prefix='.parts-', suffix='.xlsx')
                os.close(fd)
                wb.save(temp)
                wb.close()
                if signature(self.path) != sig:
                    raise CatalogError('파일이 외부에서 변경되어 저장하지 않았습니다.')
                if self.path.exists():
                    backup = self.path.parent / 'db_backups'
                    backup.mkdir(exist_ok=True)
                    tag = datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%S%fZ')
                    shutil.copy2(self.path, backup / (self.path.stem + '-' + tag + '.xlsx'))
                os.replace(temp, self.path)
                temp = None
            except PermissionError as exc:
                raise CatalogError('Excel을 닫고 쓰기 권한을 확인하세요. 기존 DB는 교체하지 않았습니다.') from exc
            finally:
                wb.close()
                if temp:
                    Path(temp).unlink(missing_ok=True)
            return result

    def read(self):
        if not self.path.exists():
            self.transaction(lambda d: (None, False))
        return read_book(self.path)

    @staticmethod
    def find(data, spec, maker=''):
        hits = [p for p in data['Parts'] if norm(p['mpn']) == norm(spec) and (not maker or norm(p['manufacturer']) == norm(maker))]
        if not hits:
            targets = {key(q['query_manufacturer'], q['query_mpn']) for q in data['MissingParts'] if key(q['raw_manufacturer'], q['raw_spec']) == key(maker, spec) and q['confirmed'] == 'yes'}
            hits = [p for p in data['Parts'] if part_key(p) in targets]
        return hits[0] if len(hits) == 1 else None

    def collect(self, items, source_hash):
        if not re.fullmatch('[a-f0-9]{64}', source_hash):
            raise CatalogError('로컬 SHA256 도면 해시가 필요합니다.')
        def apply(d):
            known = {r['id']: r for r in d['MissingParts']}
            seen = {(r['id'], r['drawing_hash']) for r in d['_Seen']}
            missing, added, changed = set(), 0, False
            for item in items:
                spec, maker = text(item.get('spec')), text(item.get('maker'))
                if not spec or self.find(d, spec, maker):
                    continue
                identity = hashlib.sha256(json.dumps(key(maker, spec), ensure_ascii=False).encode()).hexdigest()
                missing.add(identity)
                if identity not in known:
                    r = dict.fromkeys(SCHEMA['MissingParts'], '')
                    r.update(id=identity, raw_spec=spec, raw_manufacturer=maker, kind=text(item.get('kind')), query_mpn=spec, query_manufacturer=maker, confirmed='no', status='pending', first_seen=stamp(), last_seen=stamp())
                    d['MissingParts'].append(r)
                    known[identity] = r
                    added, changed = added + 1, True
                if (identity, source_hash) not in seen:
                    d['_Seen'].append({'id': identity, 'drawing_hash': source_hash})
                    seen.add((identity, source_hash))
                    known[identity]['last_seen'] = stamp()
                    changed = True
            return {'added': added, 'missing': len(missing)}, changed
        return self.transaction(apply)

    def confirm(self, identity, maker, mpn):
        if not text(maker) or len(maker) > 120 or any(c in maker for c in '\r\n\t') or not re.fullmatch(r'[A-Za-z0-9][A-Za-z0-9 ._()/+#-]{1,119}', text(mpn)):
            raise CatalogError('전체 설명 대신 정확한 제조사와 전체 제조사 품번을 입력하세요.')
        def apply(d):
            r = next((r for r in d['MissingParts'] if r['id'] == identity), None)
            if r is None:
                raise CatalogError('선택한 항목이 없어졌습니다.')
            r.update(query_manufacturer=text(maker), query_mpn=text(mpn), confirmed='yes', status='pending', message='')
            return None, True
        self.transaction(apply)

    def finish(self, query, part=None, relations=(), status='error', message=''):
        def apply(d):
            r = next((r for r in d['MissingParts'] if r['id'] == query['id']), None)
            if r is None or any(r[k] != query[k] for k in ('query_manufacturer', 'query_mpn', 'confirmed')):
                raise CatalogError('조회 중 품번이 수정되었습니다. 응답을 저장하지 않았습니다.')
            if part is not None:
                validate_part(part)
                if part_key(part) != key(r['query_manufacturer'], r['query_mpn']):
                    raise CatalogError('응답의 제조사/품번이 다릅니다. 저장하지 않았습니다.')
                upsert(d['Parts'], part, part_key)
                for relation in relations:
                    validate_relation(relation)
                    old = next((x for x in d['Relations'] if relation_key(x) == relation_key(relation)), None)
                    if old is None or old['approval'] != 'approved':
                        upsert(d['Relations'], relation, relation_key)
            r.update(status=status, message=text(message))
            return None, True
        self.transaction(apply)

    def import_file(self, path):
        incoming = read_book(path, partial=True)
        if not incoming['Parts'] and not incoming['Relations']:
            raise CatalogError('가져올 사양/관계가 없습니다.')
        for name, validator, identity in [('Parts', validate_part, part_key), ('Relations', validate_relation, relation_key)]:
            seen = set()
            for r in incoming[name]:
                validator(r)
                if identity(r) in seen:
                    raise CatalogError('가져올 파일에 중복 식별자가 있습니다.')
                seen.add(identity(r))
        def apply(d):
            for r in incoming['Parts']:
                upsert(d['Parts'], r, part_key)
            for r in incoming['Relations']:
                upsert(d['Relations'], r, relation_key)
            for r in d['MissingParts']:
                if self.find(d, r['raw_spec'], r['raw_manufacturer']):
                    r.update(status='updated', message='')
            return {'parts': len(incoming['Parts']), 'relations': len(incoming['Relations'])}, True
        return self.transaction(apply)

    def pair(self, a, b, data=None):
        d = self.read() if data is None else data
        pa, pb = self.find(d, a['spec'], a.get('maker', '')), self.find(d, b['spec'], b.get('maker', ''))
        if pa is None or pb is None:
            return 'unknown', ['한쪽 또는 양쪽의 정확한 품번이 등록되지 않았습니다.']
        wanted = (part_key(pa), part_key(pb))
        evidence = []
        for r in d['Relations']:
            if r['approval'] != 'approved' or r['scope'] != 'mechanical' or r['relation'] not in ('mating', 'use_with'):
                continue
            if (key(r['manufacturer_a'], r['mpn_a']), key(r['manufacturer_b'], r['mpn_b'])) in (wanted, wanted[::-1]) and r['verdict'] in ('OK', 'NG') and all(r[k] for k in ('source', 'source_url', 'reason', 'checked_at')):
                evidence.append(r)
        verdicts = {r['verdict'] for r in evidence}
        if len(verdicts) != 1:
            return 'unknown', ['승인된 기계적 결합 관계가 없거나 근거가 충돌합니다. 같은 시리즈만으로 결합을 확정하지 않습니다.']
        return ('ok' if next(iter(verdicts)) == 'OK' else 'ng'), [r['reason'] + ' [' + r['source_url'] + ']' for r in evidence]


def template(path):
    if Path(path).exists():
        raise CatalogError('새 파일명을 지정하세요. 기존 파일을 덮어쓰지 않습니다.')
    wb = blank_book()
    for name in ('Parts', 'Relations'):
        fill_sheet(wb, name, [])
    wb.save(path)
    wb.close()
