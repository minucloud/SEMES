"""Explicit, authorized DigiKey update. No crawling or drawing upload."""
from __future__ import annotations
import json
import os
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from db_catalog import CatalogError, SCHEMA, key, stamp, text, validate_part

MAX_BATCH = 25


class LookupError(CatalogError):
    def __init__(self, status, message, stop=False):
        super().__init__(message)
        self.status, self.stop = status, stop


class NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None  # Never forward API credentials to redirect targets.


class DigiKey:
    BASE = 'https://api.digikey.com'

    def __init__(self, client_id='', secret='', account='', permit='', company=False):
        self.client_id = client_id or os.environ.get('DIGIKEY_CLIENT_ID', '')
        self.secret = secret or os.environ.get('DIGIKEY_CLIENT_SECRET', '')
        self.account = account or os.environ.get('DIGIKEY_ACCOUNT_ID', '')
        self.permit = permit or os.environ.get('DIGIKEY_DB_PERMISSION_REF', '')
        self.company = company
        self.token, self.expires, self.last = '', 0.0, 0.0
        self.opener = urllib.request.build_opener(NoRedirect())

    def preflight(self):
        if not self.permit.strip():
            raise CatalogError('DigiKey 기본 API 약관은 자체 DB 구축/갱신을 제한합니다. 저장·일괄조회에 대한 별도 서면 허가가 필요합니다. API 키나 체크박스는 허가를 대신하지 않습니다.')
        if not self.company:
            raise CatalogError('선택한 제조사/품번의 외부 전송에 대한 회사 승인이 필요합니다.')
        if not self.client_id or not self.secret or not self.account:
            raise CatalogError('Client ID, Client Secret, Account ID를 입력하세요. 키는 파일에 저장하지 않습니다.')

    def request(self, method, path, body=None, token=False, retry=True):
        self.preflight()
        headers = {'Accept': 'application/json'}
        if token:
            headers['Content-Type'] = 'application/x-www-form-urlencoded'
            raw = urllib.parse.urlencode(body).encode()
        else:
            headers.update({'Authorization': 'Bearer ' + self.get_token(), 'X-DIGIKEY-Client-Id': self.client_id,
                            'X-DIGIKEY-Locale-Site': 'US', 'X-DIGIKEY-Locale-Language': 'en', 'X-DIGIKEY-Locale-Currency': 'USD'})
            if path.endswith('/productdetails'):
                headers['X-DIGIKEY-Account-Id'] = self.account
            raw = json.dumps(body).encode() if body is not None else None
            if raw is not None:
                headers['Content-Type'] = 'application/json'
        delay = 0.65 - (time.monotonic() - self.last)
        if delay > 0:
            time.sleep(delay)
        self.last = time.monotonic()
        req = urllib.request.Request(self.BASE + path, data=raw, headers=headers, method=method)
        try:
            with self.opener.open(req, timeout=25) as r:
                content = r.read(2 * 1024 * 1024 + 1)
            if len(content) > 2 * 1024 * 1024:
                raise LookupError('error', '응답 크기 제한을 초과했습니다.', True)
            result = json.loads(content)
            if not isinstance(result, dict):
                raise LookupError('error', '예상하지 않은 JSON 응답 구조입니다.', True)
            return result
        except urllib.error.HTTPError as exc:
            if exc.code == 401 and retry and not token:
                self.token, self.expires = '', 0.0
                return self.request(method, path, body, retry=False)
            if exc.code in (401, 403, 429):
                raise LookupError('error', f'인증/호출 한도 오류({exc.code}). 일괄조회를 중단했습니다. 키·계정·권한·한도를 확인하세요.', True) from None
            if exc.code == 404:
                raise LookupError('not_found', '품목 또는 조회 주소를 찾지 못했습니다.') from None
            raise LookupError('error', f'DigiKey HTTP {exc.code}. 이 품목의 사양은 저장하지 않았습니다.', exc.code >= 500) from None
        except (urllib.error.URLError, TimeoutError, OSError):
            raise LookupError('error', '인터넷/SSL/방화벽 연결 오류입니다. 보안 설정을 우회하지 않았습니다.', True) from None
        except (ValueError, TypeError):
            raise LookupError('error', 'JSON 응답을 읽지 못했습니다. 사양을 저장하지 않았습니다.', True) from None

    def get_token(self):
        if self.token and time.time() < self.expires - 60:
            return self.token
        r = self.request('POST', '/v1/oauth2/token', {'grant_type': 'client_credentials', 'client_id': self.client_id, 'client_secret': self.secret}, token=True)
        if not r.get('access_token'):
            raise LookupError('error', '인증 토큰을 받지 못했습니다.', True)
        self.token, self.expires = r['access_token'], time.time() + float(r.get('expires_in', 600))
        return self.token

    def lookup(self, mpn, maker):
        self.preflight()
        r = self.request('POST', '/products/v4/search/keyword', {'Keywords': mpn, 'Limit': 50, 'Offset': 0})
        products = (r.get('ExactMatches') or []) + (r.get('Products') or [])
        exact = [p for p in products if key((p.get('Manufacturer') or {}).get('Name'), p.get('ManufacturerProductNumber')) == key(maker, mpn)]
        if not exact:
            candidates = '; '.join(f"{(p.get('Manufacturer') or {}).get('Name', '')} / {p.get('ManufacturerProductNumber', '')}" for p in products[:5])
            raise LookupError('needs_review', '제조사와 전체 품번이 정확히 일치하지 않습니다. 공식 표기를 확인하세요. 검색 후보: ' + candidates)
        numbers = [v.get('DigiKeyProductNumber') for v in exact[0].get('ProductVariations') or [] if v.get('DigiKeyProductNumber')]
        if not numbers:
            raise LookupError('needs_review', 'DigiKey 주문 품번이 없어 모호한 상세 조회를 중단했습니다.')
        sku = urllib.parse.quote(numbers[0], safe='')
        detail = self.request('GET', '/products/v4/search/' + sku + '/productdetails')
        candidates = detail.get('Products') or ([detail['Product']] if isinstance(detail.get('Product'), dict) else [])
        exact = [p for p in candidates if key((p.get('Manufacturer') or {}).get('Name'), p.get('ManufacturerProductNumber')) == key(maker, mpn)]
        if len(exact) != 1:
            raise LookupError('needs_review', '상세 응답에서 확인한 제조사/품번이 유일하게 일치하지 않습니다.')
        assoc = self.request('GET', '/products/v4/search/' + sku + '/associations')
        return decode(exact[0], assoc)


def decode(p, assoc):
    params = {text(x.get('ParameterText')): text(x.get('ValueText')) for x in p.get('Parameters') or [] if x.get('ParameterText')}
    if not params:
        raise LookupError('needs_review', '일치한 제품에 사양 항목이 없습니다. 빈 사양을 등록하지 않았습니다.')
    def param(*names):
        return next((params[n] for n in names if params.get(n)), '')
    row = dict.fromkeys(SCHEMA['Parts'], '')
    row.update(manufacturer=text((p.get('Manufacturer') or {}).get('Name')), mpn=text(p.get('ManufacturerProductNumber')),
               category=text((p.get('Category') or {}).get('Name')), series=text((p.get('Series') or {}).get('Name')),
               description=text((p.get('Description') or {}).get('DetailedDescription') or (p.get('Description') or {}).get('ProductDescription')),
               pitch=param('Pitch - Mating', 'Pitch'), positions=param('Number of Positions'), contact_type=param('Contact Type', 'Contact Gender'),
               wire_gauge=param('Wire Gauge'), insulation_diameter=param('Insulation Diameter'), voltage=param('Voltage Rating'), current=param('Current Rating (Amps)'),
               termination=param('Contact Termination', 'Termination'), datasheet_url=text(p.get('DatasheetUrl')), source='DigiKey',
               source_url=text(p.get('ProductUrl')), checked_at=stamp(), parameters_json=json.dumps(params, ensure_ascii=False))
    if not row['source_url']:
        raise LookupError('needs_review', '제품 출처 URL이 없습니다. 수동 확인이 필요합니다.')
    validate_part(row)
    relations = []
    for field, kind in [('MatingProducts', 'mating'), ('ForUseWithProducts', 'use_with'), ('AssociatedProducts', 'associated')]:
        for other in (assoc.get('ProductAssociations') or {}).get(field) or []:
            if not other.get('ManufacturerProductNumber'):
                continue
            r = dict.fromkeys(SCHEMA['Relations'], '')
            r.update(manufacturer_a=row['manufacturer'], mpn_a=row['mpn'], manufacturer_b=text((other.get('Manufacturer') or {}).get('Name')),
                     mpn_b=text(other.get('ManufacturerProductNumber')), relation=kind, verdict='UNKNOWN', approval='pending', scope='mechanical',
                     source='DigiKey', source_url=row['source_url'], checked_at=row['checked_at'], reason=field + ': 후보 관계입니다. 제조사 조립 자료와 사용 조건을 확인한 후 승인하세요.')
            relations.append(r)
    return row, relations


def update(catalog, provider, ids, cancel=None, progress=None):
    provider.preflight()  # Must happen before the first network request.
    wanted = set(ids)
    rows = [r for r in catalog.read()['MissingParts'] if r['id'] in wanted]
    if not 1 <= len(rows) <= MAX_BATCH or len(rows) != len(wanted):
        raise CatalogError(f'존재하는 품목 1~{MAX_BATCH}개를 선택하세요.')
    if any(r['confirmed'] != 'yes' or not r['query_manufacturer'] or not re.fullmatch(r'[A-Za-z0-9][A-Za-z0-9 ._()/+#-]{1,119}', r['query_mpn']) for r in rows):
        raise CatalogError('선택한 모든 제조사와 전체 품번을 먼저 확인하세요.')
    totals = {'updated': 0, 'needs_review': 0, 'not_found': 0, 'error': 0, 'cancelled': 0}
    for i, r in enumerate(rows, 1):
        if cancel and cancel.is_set():
            totals['cancelled'] = len(rows) - i + 1
            break
        status, stop = 'updated', False
        try:
            p, relations = provider.lookup(r['query_mpn'], r['query_manufacturer'])
            catalog.finish(r, p, relations, status='updated')
        except LookupError as exc:
            status, stop = exc.status, exc.stop
            catalog.finish(r, status=status, message=str(exc))
        totals[status] += 1
        if progress:
            progress(i, len(rows), r['query_mpn'], status)
        if stop:
            break
    return totals
