# SEMES / HarnessCheck

하네스 도면 검토와 **미등록 품목 수집 / 오프라인 DB 관리** 프로그램입니다.

## 실행

Git 명령 없이 소스 ZIP을 풀고 실행할 수 있습니다.

```bat
python -m pip install -r requirements.txt
python harness_check.py
```

첫 줄은 필요한 라이브러리를 설치하고, 둘째 줄은 기존 도면 검토 UI와 새 DB 기능을 실행합니다.

DB 관리창만 별도로 열려면 `run_db_manager.bat`를 더블 클릭하거나 `python db_manager.py`를 실행하세요.
Windows 릴리즈는 ZIP 압축 해제 후 `HarnessCheck.exe`를 실행합니다. `DB-manager.bat`는 DB 창만 엽니다.

## 미등록 수집과 업데이트

PDF 검토 → 미등록 품목을 `data/missing_parts.xlsx`에 누적 → **DB 관리 / 업데이트** → 제조사/전체 품번 확인 → 허가된 API 또는 승인 자료로 사양 보완 → 다시 검토(F5).

같은 PDF의 반복 검토는 중복 행을 만들지 않습니다. 새 DB는 **빈 상태로 시작**하며 기존 추정 부품 DB는 제거했습니다. PC에 남은 옛 DB를 자동 삭제하지 않지만 새 실행 경로에서는 사용하지 않습니다. 좌표 수집기에서 저장한 coordinates.py는 그대로 유지됩니다.

**DigiKey API 키만으로 자체 DB 저장이 허용되지는 않습니다.** 기본 API 약관상 DB 생성/갱신 제한이 있으므로 저장·일괄조회에 대한 별도 서면 허가와 회사의 외부 전송 승인이 있어야 API 업데이트를 사용합니다. 허가가 없으면 저장 권한이 있는 제조사 자료를 입력 양식으로 가져오세요. 크롤러나 보안 우회는 포함하지 않습니다.

사양을 저장했다고 바로 결합 OK가 되는 것은 아닙니다. 관계 데이터는 미승인 상태로 수집하고, 출처가 있는 명시적인 기계적 결합 관계만 승인해 사용합니다.

자세한 사용법: [DB_WORKFLOW.md](docs/DB_WORKFLOW.md)

## 파일과 복구

- `db_catalog.py`: Excel 미등록 큐, 사양, 결합 근거, 중복 방지와 백업.
- `db_provider.py`: 명시적 승인 후 DigiKey 조회 및 정확한 품번 확인.
- `db_manager.py`: 별도 DB 관리 UI.
- `db_integration.py`: 기존 도면 검토와 새 DB 연결.
- `harness_check.py`: 권장 실행 진입점.

Excel 변경 전에는 data/db_backups에 백업합니다. 로컬 품목 목록과 API 비밀키는 GitHub에 올리지 마세요.

기존 도면·표·번호 박스 탐색 코드는 변경하지 않았습니다. 새 DB 연결은 harness_check.py를 통해 사용해야 합니다. 옛 review.py 또는 review_app.py를 직접 실행하면 새 DB 연결을 건너뜁니다.

좌표 수집기: `python harness_check.py --picker 도면.pdf`
명령줄 검토: `python harness_check.py review 도면.pdf`
부품 조회: `python harness_check.py db 제조사품번`

## 검증

```bat
python -m unittest discover -s tests -p "test_db*.py" -v
python harness_check.py --db-selftest
```

자동 테스트는 가상 응답으로 검증합니다. 실제 API 계정/품번/회사 방화벽 연결은 별도 확인이 필요합니다.
