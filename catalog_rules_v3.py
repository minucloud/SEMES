"""Manufacturer-confirmed mechanical interfaces; never an electrical release."""
import json
import math
import re

SCOPES = {'CONTACT_FIT', 'MATING_INTERFACE', 'HOOD_INSERT', 'MODULE_FRAME'}
LABEL = {'CONTACT_FIT': '접점 장착', 'MATING_INTERFACE': '커넥터 맞물림', 'HOOD_INSERT': '후드/인서트 장착', 'MODULE_FRAME': '모듈/프레임 장착'}
LIMIT = '이 OK는 해당 기구 접속부만 판정합니다. 전선/압착, 전압/전류/온도, 핀맵, 사내 승인은 별도 평가입니다.'


def normalized_fact(value, field=''):
    text = str(value).strip().upper()
    if field == 'wire_awg_set':
        text = re.sub(r'\s+', '', text)
        if re.fullmatch(r'\d{1,2}(?:,\d{1,2})*', text):
            return ('awg', tuple(sorted({int(n) for n in text.split(',')})))
        match = re.fullmatch(r'(\d{1,2})\.{2,3}(\d{1,2})(?:\(CATALOGUERANGE\))?', text)
        if match:
            a, b = sorted(map(int, match.groups()))
            return ('awg', tuple(range(a, b + 1)))
    if field == 'shell_size':
        return ('text', text.replace(' ', ''))
    if field == 'plating' and re.fullmatch(r'GOLD(?:\s+\d+(?:\.\d+)?\s*(?:UM|ΜM))?', text):
        return ('text', 'GOLD')
    try:
        n = float(value)
        if math.isfinite(n):
            return ('number', n)
    except (TypeError, ValueError):
        pass
    return ('text', text)


def _identity(cat, part, field):
    records = [r for r in cat.facts[part.pn, field]
               if r.get('evidence_scope') in {'EXACT_PRODUCT', 'CATALOG_TABLE'} and r.get('source_url')]
    values = {normalized_fact(r['value'], field) for r in records if r.get('value') not in (None, '')}
    return (next(iter(values))[1], False) if len(values) == 1 else (None, len(values) > 1)


def evaluate_pair(cat, a, b, context=None):
    """Only exact researched relationships can return scoped OK. Missing conditions cannot."""
    context = context or {}
    found = cat.pairs.get(frozenset((a.pn, b.pn)), ())
    rows = [r for r in found if r.get('rule_schema') == 'MECHANICAL_V3'
            and r.get('evidence_status') == 'CATALOG_VERIFIED' and r.get('source_url')
            and r.get('source_location') and r.get('decision_scope') in SCOPES]
    if not rows:
        return None

    def reason(row):
        return f"[{row['relation_id']}] {LABEL[row['decision_scope']]}: {row.get('conditions', '')} / {row['source_location']} / {row['source_url']}"

    rejects = [r for r in rows if r.get('mechanical_decision') == 'NG']
    if rejects:
        return 'ng', [reason(r) for r in rejects]
    positive = [r for r in rows if r.get('mechanical_decision') == 'OK' and r.get('automatic_ok') == 1]
    if not positive:
        return 'unknown', ['해당 접속부의 기구 호환 근거 확인 필요']
    pending, accepted = [], []
    for row in positive:
        scope = row['decision_scope']
        fields = ('positions',) if scope == 'HOOD_INSERT' else ('contact_gender',)
        if scope == 'MATING_INTERFACE':
            fields += ('positions', 'pitch_mm', 'keying')
        for field in fields:
            x, xc = _identity(cat, a, field)
            y, yc = _identity(cat, b, field)
            if xc or yc:
                return 'unknown', [f'사양 근거 충돌: {field}; 상충하는 출처를 먼저 확인하세요.', reason(row)]
            if x is None or y is None:
                continue
            bad = (x == y) if field == 'contact_gender' and scope == 'MATING_INTERFACE' else (x != y)
            if bad:
                return 'ng', [f'접속부 제약 불일치: {field}={x} / {y}', reason(row)]
        try:
            required = json.loads(row.get('required_context_json') or '{}')
            if not isinstance(required, dict):
                raise ValueError('expected object')
        except (ValueError, TypeError):
            return 'unknown', ['호환 관계 조건 형식 오류', reason(row)]
        missing = [k for k in required if k not in context]
        mismatches = [k for k, v in required.items() if k in context and (type(context[k]) is not type(v) or context[k] != v)]
        if mismatches:
            return 'ng', ['기구 호환 조건 불일치: ' + ', '.join(mismatches), reason(row)]
        if missing:
            pending.append('도면/실물 확인값 필요: ' + ', '.join(missing))
        else:
            accepted.append(row)
    # A broader duplicate record must not bypass a specific mandatory prerequisite.
    if pending:
        return 'unknown', pending + [reason(r) for r in positive]
    if accepted:
        return 'ok', [f"기구 호환 OK - {LABEL[r['decision_scope']]}" for r in accepted] + [reason(r) for r in accepted] + [LIMIT]
    return 'unknown', ['기구 접속부 판정 근거 부족']
