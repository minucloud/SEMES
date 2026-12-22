# 미등록 품목 수집 / DB 업데이트

## 실행

도면 검토와 자동 수집은 `python harness_check.py` 또는 릴리즈의 `HarnessCheck.exe`로 실행합니다. 상단 **DB 관리 / 업데이트** 버튼으로 별도 관리창을 엽니다.

DB 기능만 실행하려면 `python db_manager.py` 또는 `run_db_manager.bat`를 실행합니다. EXE 릴리즈에는 `DB-manager.bat`가 포함됩니다. Git 명령은 필요 없습니다.

`python harness_check.py review 도면.pdf`는 명령줄 검토와 미등록 수집을 함께 실행합니다. 좌표 수집기는 기존대로 `python harness_check.py --picker 도면.pdf`입니다.

## 일상 작업

1. PDF를 검토하면 Part list의 미등록 제조사/사양이 `data/missing_parts.xlsx`에 누적됩니다.
2. 같은 PDF를 반복 검토해도 중복 행이 추가되지 않습니다. 도면 수는 고유 PDF 내용의 수이며 부품 수량이 아닙니다.
3. 관리창에서 품목을 선택하고 **제조사/품번 확인**을 눌러 설명을 제외한 정확한 제조사명과 전체 제조사 품번을 확인합니다. 처음 수집한 항목은 확인되지 않은 상태입니다.
4. 사양을 보충할 때 확인된 품목 1~25개를 선택해 **DB 업데이트**를 누릅니다. 외부 전송 목록을 확인한 뒤 진행합니다.
5. 정확히 일치하는 제품만 사양과 출처를 저장합니다. 비슷한 품번, 제조사 불일치, 빈 사양, 접속 오류는 확인 필요/오류로 남습니다.
6. 업데이트가 끝나면 검토 화면의 **다시 검토(F5)**를 눌러 새 DB를 적용합니다.

Part list 제목 행을 잘못 읽어 Specification 열을 찾지 못하면 수집 오류를 표시합니다. 행 전체를 임의의 품번으로 간주하지 않습니다.

## 엑셀 구성

- `MissingParts`: 원문 사양/제조사, 종류, 확인한 조회 품번/제조사, confirmed, 상태, 사유, 최초/최근 발견 시각.
- `Parts`: 제조사+전체 품번으로 식별한 사양. 계열, 피치, 극수, 컨택트 종류, AWG, 피복 외경, 전압/전류, 접속 방식, 데이터시트, 출처와 확인일, 원본 파라미터.
- `Relations`: 부품 간 결합 관계와 근거. 사양과 별도로 승인합니다.
- `_Seen`: 같은 도면 반복 검토를 구분하는 로컬 SHA256. 도면 파일이나 파일명은 저장하지 않습니다.

품번은 텍스트로 입력합니다. 앞자리 0, 접미사, 구분기호는 임의로 제거하지 않습니다. 제조사 별칭은 추정하지 않습니다. API에 표시되는 정식 제조사명과 다르면 확인 필요 메시지의 후보를 보고 수정합니다.

## DigiKey 사용 조건과 보안

DigiKey API User Agreement 5.1(d)-(e)는 대량 다운로드와 자체 DB 생성/갱신을 제한합니다. **API 키만으로 이 기능의 저장 용도가 허용되는 것은 아닙니다.** 이 저장·일괄조회 방식에 대한 별도 서면 허가 및 회사의 품번 외부 전송 승인을 받은 경우에만 API 업데이트를 사용하세요. 관리창에 허가 근거를 입력해도 실제 허가 취득을 대신하지 않습니다.

필요한 입력은 Client ID, Client Secret, Account ID, 별도 허가 근거, 회사 승인 확인입니다. 환경변수도 지원합니다:

- DIGIKEY_CLIENT_ID
- DIGIKEY_CLIENT_SECRET
- DIGIKEY_ACCOUNT_ID
- DIGIKEY_DB_PERMISSION_REF

키는 현재 프로세스 메모리에만 사용하고 Excel, GitHub, 릴리즈에 저장하지 않습니다. 공유 EXE에 공통 비밀키를 넣지 마세요. 회사 공용 배포는 승인된 내부 서비스/비밀 관리 도구를 사용해야 합니다.

조회에는 확인한 제조사 품번만 사용합니다. 제조사명은 응답과 대조합니다. PDF, 도면 파일명, 수량, 원문 설명 또는 엑셀 전체는 업로드하지 않습니다. HTTPS 인증서 검증을 유지하며 리다이렉트로 인증 헤더를 넘기지 않습니다. 웹사이트 크롤링이나 회사 보안 우회는 구현하지 않았습니다.

인증/호출한도/네트워크 오류는 일괄조회를 중단합니다. 이미 저장된 품목은 남고 나머지는 재시도할 수 있습니다. 중단 버튼은 현재 항목 이후를 중단하며, 엑셀 저장 도중 파일을 끊지 않습니다.

## 허가된 자료 가져오기

별도 API 저장 허가가 없으면 **입력 양식**으로 Excel 양식을 만든 뒤 저장 권한이 있는 제조사 자료로 채워 **승인 자료 가져오기**를 사용합니다. 제조사, 품번, 출처, 문서 위치/URL, 확인일이 필요합니다. 누락/중복된 입력은 저장 전에 거부합니다. 자료 가져오기도 외부 자료의 저장 권한을 대신하지 않습니다.

## 사양 등록과 결합 판정은 다름

API의 MatingProducts, ForUseWithProducts, AssociatedProducts를 서로 구분하여 기록하고 모두 pending/UNKNOWN으로 시작합니다. 관련 부품이라고 직접 결합 가능한 부품인 것은 아닙니다. 같은 계열이라는 이유만으로 OK를 내리지 않습니다.

검증한 관계만 Relations에 양쪽 제조사/전체 품번, relation=mating 또는 use_with, verdict=OK 또는 NG, approval=approved, scope=mechanical, 출처/출처 URL 또는 문서 위치, 조건을 포함한 사유와 확인일을 입력하세요. 서로 충돌하는 근거는 판정 보류입니다.

이 판정은 기계적 결합 근거에 대한 것입니다. 전압, 전류, 온도, 환경, 압착 품질까지 적합하다는 인증이 아닙니다.

## 초기화, 백업, 복구

기존 `data/harness_parts_db.xlsx`는 이번 코드와 EXE 번들에서 제거했습니다. Git 이력에는 남아 있습니다. PC의 기존 파일은 자동 삭제하지 않지만 새 실행 경로에서는 사용하지 않습니다. 새 DB는 빈 상태로 생성되며 가상/AI 추정 부품을 넣지 않습니다. 기존 `coordinates.py`는 덮어쓰지 않습니다.

기존 워크북을 변경할 때마다 `data/db_backups`에 먼저 백업한 후 임시 파일을 원자적으로 교체합니다. 업데이트 전 Excel을 닫으세요. 동시 쓰기는 .lock 파일로 차단합니다. 비정상 종료로 남은 lock은 모든 인스턴스를 종료한 뒤에만 삭제하세요. 손상된 파일/예상 밖 열/외부 변경은 조용히 덮어쓰지 않습니다.

복원하려면 모든 프로그램과 Excel을 닫고 현재 파일을 별도로 보관한 뒤 원하는 백업을 `data/missing_parts.xlsx`로 복사합니다. `HARNESS_DB_WORKSPACE`로 승인된 쓰기 가능한 경로를 지정할 수 있습니다. Git 체크포인트는 프로그램 코드만 보존하며 PC의 DB는 별도 백업해야 합니다.

## 변경 범위와 검증

DB 기능은 db_catalog.py, db_provider.py, db_manager.py, db_integration.py로 분리했습니다. 기존 numberbox.py, partlist.py, regions.py, coordinates.py, review.py, review_app.py, pdf_viewer.py 파일은 수정하지 않았습니다. 새 launcher는 기존 검토 레지스트리에 수집 검사와 오프라인 결합 판정을 연결합니다.

**새 기능은 harness_check.py로 실행하세요.** 옛 review.py 또는 review_app.py를 직접 실행하면 새 어댑터가 연결되지 않습니다.

테스트 명령: `python -m unittest discover -s tests -p "test_db*.py" -v`

API 검증은 합성 응답과 가상 테스트 품번을 사용합니다. 실제 DigiKey 키, 계정 권한, 실제 품번 검색 범위와 회사 방화벽 연결은 사용자 승인 환경에서 확인해야 합니다.

## 공식 참고 문서

- https://developer.digikey.com/api-user-agreement
- https://developer.digikey.com/products/product-information-v4/productsearch/keywordsearch
- https://developer.digikey.com/products/product-information-v4/productsearch/productdetails
- https://developer.digikey.com/products/product-information-v4/productsearch/associations
- https://developer.digikey.com/node/2381/oas-download
- https://developer.digikey.com/changelog

문서상 2-legged ProductDetails 호출은 X-DIGIKEY-Account-Id가 필요합니다. KeywordSearch/Associations에는 이 헤더를 넣지 않습니다.
