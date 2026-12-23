"""Idempotent narrow integration patch; never alter PDF detection algorithms."""
from pathlib import Path
import hashlib
import json
ROOT=Path(__file__).resolve().parents[1]


def patch(path,old,new):
    p=ROOT/path;s=p.read_text(encoding='utf-8')
    if new in s:return
    if s.count(old)!=1:raise ValueError(f'Patch anchor changed: {path}: {old[:100]}')
    p.write_text(s.replace(old,new,1),encoding='utf-8')


def main():
    protected=['numberbox.py','partlist.py','coordinates.py','pdf_viewer.py']
    before={p:hashlib.sha256((ROOT/p).read_bytes()).hexdigest() for p in protected}
    patch('etch_db.py','        if not self.parts:\n            raise ValueError("Etch DB 품목마스터가 비어 있습니다.")','''        if not self.parts:
            raise ValueError("Etch DB 품목마스터가 비어 있습니다.")
        alias_sheet = "25_공식품번별칭"
        if alias_sheet in workbook.sheetnames:
            for row in read_rows(workbook, alias_sheet, ("part_id", "alias", "identity_status", "source_url")):
                if row.get("identity_status") == "CATALOG_ALIAS_CONFIRMED" and row.get("source_url"):
                    pid = text(row.get("part_id"))
                    if pid not in self.parts:
                        raise ValueError("Official alias references unknown part: " + pid)
                    self.add_alias(self.parts[pid], row.get("alias"))
        self.catalog_version = "legacy-v2"
        if "27_버전정보" in workbook.sheetnames:
            version = dict((r.get("key"), r.get("value")) for r in read_rows(workbook, "27_버전정보", ("key", "value")))
            self.catalog_version = version.get("catalog_version", "unknown")''')
    patch('etch_db.py','''        values = {str(r["value"]) for r in rows}
        if len(values) != 1:
            return None
        return rows[0]["value"]''','''        from catalog_rules_v3 import normalized_fact
        values = {normalized_fact(r["value"], field) for r in rows}
        if len(values) != 1:
            return None
        kind, value = next(iter(values))
        return ",".join(map(str, value)) if kind == "awg" else value''')
    patch('etch_db.py','    def check_pair(self, a, b):','    def check_pair(self, a, b, context=None):')
    patch('etch_db.py','        matches = self.pairs.get(frozenset((a.pn, b.pn)), ())','''        from catalog_rules_v3 import evaluate_pair
        scoped = evaluate_pair(self, a, b, context)
        if scoped is not None:
            return scoped
        matches = self.pairs.get(frozenset((a.pn, b.pn)), ())''')
    patch('review.py','    label = {"ok": "체결 가능", "ng": "체결 불가", "unknown": "확인 필요"}','    label = {"ok": "기구호환 OK", "ng": "체결 불가", "unknown": "확인 필요"}')
    patch('review.py','Etch DB v2: 제조사 조건부 관계는 확인 필요, 금지 관계는 NG. 회로 핀맵·전류·전압·온도·공차 입력 없이는 전기적 합격 판정하지 않습니다.','Etch DB: 검증된 제조사 조합은 해당 기구 접속부에 한해 OK; 금지는 NG; 누락 조건은 확인 필요. 전선/압착, 전기 부하, 핀맵과 사내 승인은 별도 검토입니다.')
    patch('review.py','state = "표기 충돌" if conflict else "등록 / 승인 미확인"','state = "표기 충돌" if conflict else "DB 등록"')
    patch('review.py',"부품 {counts['ok']}쌍 모두 체결 가능합니다.","평가한 접속부 {counts['ok']}쌍 기구호환 OK (전기/공정 별도).")
    patch('tests/test_etch_db.py','self.assertEqual(d.check_pair(d.find("39012040", "MOLEX"), d.find("39-00-0038", "MOLEX"))[0], "unknown")','self.assertEqual(d.check_pair(d.find("39012040", "MOLEX"), d.find("39-00-0038", "MOLEX"))[0], "ok")')
    patch('tests/test_assembly_display.py','self.assertEqual(result.table.rows[1][4], "체결 가능")','self.assertEqual(result.table.rows[1][4], "기구호환 OK")')
    patch('HarnessCheck.spec','"partsdb", "etch_db", "assembly"','"partsdb", "etch_db", "catalog_rules_v3", "assembly"')
    patch('apppaths.py','REPAIR_DB_SHA256 = frozenset({','''REPAIR_DB_SHA256 = frozenset({
    # Exact unedited clean-v2 distribution; user-modified copies are never replaced.
    "40f06f837ab145da86a753bcbb12bd85168fbee3620d3b0e45ef675c163cdad9",''')
    patch('apppaths.py','    old_schema = _workbook_schema(destination)','''    if hashlib.sha256(source.read_bytes()).digest() == hashlib.sha256(destination.read_bytes()).digest():
        return None
    old_schema = _workbook_schema(destination)''')
    for path in ('review_app.py','harness_check.py'):
        patch(path,'{"ok": "체결 가능", "ng": "체결 불가", "unknown": "확인 필요"}','{"ok": "기구호환 OK", "ng": "체결 불가", "unknown": "확인 필요"}')
    patch('README.md','## Etch Harness DB v2 (Molex 포함)','''## 제조사 호환관계 DB v3

제조사 적용표를 정확한 품번 관계, 출처 페이지, 기구 판정 범위와 필수 확인 조건으로 구조화했습니다. 확인된 관계는 **해당 기구 접속부에 한해 OK**를 반환합니다. 전선·압착·전기적 부하·핀맵·사내 승인은 별도입니다. 금지 조합이 우선하며, 코딩/모듈 배열/접점 캐비티가 미확인인 조합은 확인 필요로 남깁니다.

- 원본 230품목과 PDF 원문·사용빈도를 보존합니다. 추가 부품은 `CATALOG_CANDIDATE`이며 실제 회사 사용품으로 집계하지 않습니다.
- `09_호환관계`: 기존 근거 + MECHANICAL_V3 범위 한정 판정 관계.
- `24_호환보강감사`: 전체 품목별 보강 여부와 미확인 과제. 이 목록에 남아 있는 품목은 호환성 검증이 끝난 것이 아닙니다.
- `25_공식품번별칭`: 제조사 주문품번/명칭 대조. 오탈자는 자동 수정하지 않습니다.
- `26_사양충돌`: 상충한 정확 사양은 자동 채택하지 않습니다.
- `27_버전정보`: 실제 생성 수치 및 승인 범위.
- `python tools/enrich_catalog.py`는 검증된 표를 재현하며 같은 버전은 중복 추가하지 않습니다.
- `python tools/install_catalog_v3.py`는 관련 코드만 갱신합니다. 번호 네모/Part List 검출과 좌표는 변경하지 않습니다.
- `python -m unittest discover -s tests -p "test_catalog_v3.py" -v`는 실제 DB의 허용·금지·예외 조건을 검사합니다.
- 기존 배포본과 파일 해시가 정확히 일치하는 DB만 백업 후 갱신합니다. 사용자가 수정한 파일은 덮어쓰지 않습니다.

### 이전 v2 설계 설명 (아래 자동 OK 금지 설명은 구 버전 기준)

## Etch Harness DB v2 (Molex 포함)''')
    after={p:hashlib.sha256((ROOT/p).read_bytes()).hexdigest() for p in protected}
    assert before==after,'PDF detection files changed unexpectedly'
    print(json.dumps({'protected_files_unchanged':before},indent=2))


if __name__=='__main__':main()
