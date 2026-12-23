"""Integrate the researched graph without altering PDF detection algorithms."""
from pathlib import Path
import hashlib
import json

ROOT = Path(__file__).resolve().parents[1]


def patch(file, old, new):
    path = ROOT / file
    text = path.read_text(encoding='utf-8')
    if new in text:
        return
    if text.count(old) != 1:
        raise ValueError('Integration anchor changed: ' + file + ' / ' + old[:80])
    path.write_text(text.replace(old, new, 1), encoding='utf-8', newline='\n')


def main():
    protected = ['numberbox.py', 'partlist.py', 'coordinates.py', 'pdf_viewer.py', 'assembly.py']
    before = {p: hashlib.sha256((ROOT / p).read_bytes()).hexdigest() for p in protected}
    patch('etch_db.py',
          '        from catalog_rules_v3 import evaluate_pair\n        scoped = evaluate_pair(self, a, b, context)',
          '        from catalog_rules_v4 import evaluate_pair as evaluate_v4\n        scoped_v4 = evaluate_v4(self, a, b, context)\n        if scoped_v4 is not None:\n            return scoped_v4\n        from catalog_rules_v3 import evaluate_pair\n        scoped = evaluate_pair(self, a, b, context)')
    patch('etch_db.py',
          '    "CABLE": "케이블", "RF_CABLE": "RF 케이블",',
          '    "CABLE": "케이블", "RF_CABLE": "RF 케이블",\n    "BACKSHELL": "백쉘", "TOOL": "공구", "SEAL": "실/마개",')
    patch('etch_db.py',
          '            self.catalog_version = version.get("catalog_version", "unknown")',
          '            self.catalog_version = version.get("catalog_version", "unknown")\n            self.closed_loop_version = version.get("closed_loop_version", "not-installed")')
    patch('review.py',
          '    pair_results = {g: [] for g in range(1, len(groups) + 1)}\n    for i, j in sorted(pairs, key=lambda p: (group_of[p[0]], p)):',
          '    pair_results = {g: [] for g in range(1, len(groups) + 1)}\n    from assembly_catalog_graph import select_pairs\n    evaluated_pairs = select_pairs(getattr(pdb, "etch", None), refs, groups, pairs)\n    for i, j in sorted(evaluated_pairs, key=lambda p: (group_of[p[0]], p)):')
    patch('review.py', '"pair_results": pair_results})',
          '"pair_results": pair_results, "evaluated_pairs": evaluated_pairs})')
    patch('review.py',
          'state = "표기 충돌" if conflict else "DB 등록"',
          'state = "표기 충돌" if conflict else "DB 등록"\n            research_state = part.get("research_state_v4", "")\n            if not conflict and research_state:\n                state = {"SOURCE_REQUIRED": "등록 / 사양 미확인", "CONFLICT_REVIEW": "등록 / 사양 충돌", "PARTIAL_SPECS": "등록 / 사양 일부 확인", "SPEC_FIELDS_PRESENT": "등록 / 필수 필드 확인"}.get(research_state, state)')
    patch('HarnessCheck.spec', '"catalog_rules_v3", "assembly"',
          '"catalog_rules_v3", "catalog_rules_v4", "assembly_catalog_graph", "assembly"')
    seed = ROOT / 'data' / 'harness_parts_db.seed-v3.xlsx'
    if not seed.is_file():
        raise ValueError('Immutable v3 seed missing')
    digest = hashlib.sha256(seed.read_bytes()).hexdigest()
    patch('apppaths.py', 'REPAIR_DB_SHA256 = frozenset({',
          'REPAIR_DB_SHA256 = frozenset({\n    # Exact unedited v3 distribution only; edited user files are preserved.\n    "' + digest + '",')
    path = ROOT / 'review.py'
    text = path.read_text(encoding='utf-8')
    text = text.replace('맞닿은 부품 쌍별 판정 근거', '제조사 지정 관계 및 인접 부품 판정 근거')
    text = text.replace('맞닿은 부품 쌍 {len(pairs)}개', '도면 인접 쌍 {len(pairs)}개, 실제 평가 관계 {len(evaluated_pairs)}개')
    path.write_text(text, encoding='utf-8', newline='\n')
    for p, digest in before.items():
        if hashlib.sha256((ROOT / p).read_bytes()).hexdigest() != digest:
            raise AssertionError('Protected file changed: ' + p)
    path = ROOT / 'README.md'
    text = path.read_text(encoding='utf-8')
    heading = '## 폐쇄루프 방식의 제조사 조사 v4'
    if heading not in text:
        note = '''## 폐쇄루프 방식의 제조사 조사 v4

기존 428품목을 시작점으로 제조사 자료의 상대 커넥터, 적용 접점, 백쉘, 프레임, 후드와 공구를 조사 목록에 다시 넣습니다. 제조사가 명시한 관계만 기구 판정에 사용하며, 일반 관련 상품과 후속품 링크는 호환 근거로 승격하지 않습니다.

- `09_호환관계`: 제조사 근거, 적용 범위와 필수 조건을 갖춘 판정 관계.
- `28_Research_Queue`: 기존 품목과 새로 발견된 모든 품목의 사양 누락·충돌·추가 조사 상태.
- `29_Relation_Candidates`: 아직 호환성이 승인되지 않은 관련 품목 링크.
- `30_Source_Audit`, `31_Catalogue_Fields`: 접근 결과·문서 해시·제조사 원문 필드.
- `32_Research_Issues`, `33_Closure_Summary`: 출처 충돌과 현재의 실제 조사 범위.
- `34_Discovered_Parts`: 품명만 발견되어 아직 사양을 확인하지 못한 품목. 실제 검도 DB의 확정 품목과 분리합니다.
- 신규 품목은 회사 사용품이 아니라 카탈로그 후보로 구분하며 원본 사용 횟수를 유지합니다.
- `global_closure=OPEN`은 아직 미확인 사양이나 미조사 관계가 남았다는 뜻입니다. 자료를 내려받았거나 일부 관계를 확인했다는 이유만으로 완료 처리하지 않습니다.
- `tools/build_closed_loop.py`는 보존된 v3 원본과 수집 자료로 중복 없이 재현합니다. `.frontier.json`의 미완료 큐를 다음 조사에서 이어 사용합니다.
- 도면의 묶음 검출은 변경하지 않습니다. 같은 묶음 안의 제조사 지정 접속 관계를 추가 검사하며, 커넥터에 각각 붙는 백쉘과 접점을 서로 직접 체결하는 부품처럼 오판하지 않도록 구분합니다.
- 숫자 0과 알파벳 O, 생략된 접점 도금 코드는 임의로 보정하지 않습니다.
- 기구호환 OK는 실제 캐비티·전선/압착·전압/전류/온도·핀맵·사내 승인 전체를 통과했다는 뜻이 아닙니다.

'''
        path.write_text(note + text, encoding='utf-8', newline='\n')
    print(json.dumps({'protected_files_unchanged': before}, indent=2))


if __name__ == '__main__':
    main()
