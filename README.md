## 폐쇄루프 방식의 제조사 조사 v4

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

# SEMES HarnessCheck

하네스 도면 PDF 검토 프로그램.

## 제조사 호환관계 DB v3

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

## Etch Harness DB v2 (Molex 포함)

`data/harness_parts_db.xlsx`는 Etch Harness DB v2의 데이터와 수식을 보존한 Excel 호환 재작성본입니다 (230품목·63개 호환 관계). 기존 표/차트 및 셀 메모 객체를 제거하고 일반 필터와 `23_셀근거메모` 시트로 대체했습니다. 구 DB는 `data/harness_parts_db_legacy.xlsx`에 보존했습니다. EXE 최초 실행 시 기존 구 형식의 DB는 `harness_parts_db_before_v2.xlsx` 등 고유 이름으로 백업한 뒤 v2로 교체합니다. 이전에 배포된 Excel 복구 경고 v2 파일 두 종류는 파일 SHA-256이 정확히 일치하는 경우에만 `harness_parts_db_before_repair.xlsx` 등으로 백업 후 재작성본으로 교체합니다. 편집된 v2 파일과 알 수 없는 형식은 덮어쓰지 않습니다. 파일 잠금·쓰기권한 문제로 교체되지 않으면 새 폴더에서 실행하세요. `HARNESS_PARTS_DB`로 지정한 DB는 자동 마이그레이션하지 않습니다.

- v2는 4행 영문 헤더, 품목 ID/제조사/품번, 원문 매핑, 제조사 출처, 호환 관계를 읽습니다. 실제 품번·접미사를 보존하고 공식 Molex 별칭을 지원합니다. Part List MAKER와 TYPE을 판정에 사용합니다.
- 제조사 금지 관계는 NG, 조건부 허용/미확인은 확인 필요. 피치·극수 등 검증된 동일 계열 제약, 정확한 AWG 집합/mm² 범위, 개별 피복 OD, 글랜드 완성 케이블 OD 범위를 비교합니다. v2에서는 Digi-Key 자동 추정과 같은 계열 자동 OK를 하지 않습니다.
- v2에는 기존 Wires 카탈로그와 같은 상세 전선 제품 데이터가 없습니다. 구 DB 전선 조회는 참고값으로 표시하며 v2 판정에는 사용하지 않습니다. 실제 전선 품번/피복·완성 외경/전류 조건을 수집해야 합니다. 회로의 실제 전압·전류·온도/동시 통전·핀맵·안전 승인 없이는 전기적 합격을 판정하지 않습니다.
- DB 조회에서 카탈로그 사양, 출처 URL, 승인 상태와 미확인 사양이 표시됩니다. `python harness_check.py db "39012040" "39-00-0038"`로 확인할 수 있습니다.
- Part List 전체의 품번/제조사 등록 여부, 확인 필요 사양 및 DDK 나사 주석 충돌을 별도 검토 항목에 표시합니다.
- `python -m unittest discover -s tests -p "test_etch_db.py" -v`로 실제 번들 v2 DB, 구 DB 참고 조회, 마이그레이션과 판정 규칙을 검증합니다.


## HarnessCheck — 하나로 묶은 프로그램 (윈도우 실행 파일)

도면 검토 화면, 좌표 수집기, Etch Harness DB v2 및 구 전선 참고 DB를 하나로 묶었습니다.

**받기**: GitHub 저장소의 **Releases → latest → `HarnessCheck-windows.zip`** (main 에 올릴 때마다 자동으로 새로 만들어짐).
압축을 풀고 `HarnessCheck.exe` 를 실행하면 됩니다. 파이썬을 설치할 필요가 없습니다.

- 처음 실행하면 exe 옆에 `data\harness_parts_db.xlsx`(부품·전선 DB)와 `coordinates.py`(기준 좌표)가 생깁니다.
  엑셀을 고쳐 저장하거나 좌표를 다시 찍으면 다음 검토(F5)부터 반영됩니다.
- 화면 왼쪽 위 **도면 종류**에서 하네스 / 특주 / 공수 중 하나를 고릅니다 (마지막으로 고른 종류를 기억).
  지금까지 만든 검토(part list 읽기, 번호 네모 대조, 조립/체결·부품/전선 DB)와 아래 세 도구는 **하네스 도면에만** 적용됩니다.
  특주·공수 도면은 아직 검토 항목이 없어서 '검토 항목 없음'으로 표시됩니다.
- **엑셀에 개체로 넣은 PDF**: 엑셀(.xlsx/.xlsm/.xlsb/.xls)을 창에 끌어다 놓거나 [PDF·엑셀 열기]로 열면,
  [삽입 → 개체]로 넣은 PDF 를 꺼내 바로 검토합니다. PDF 가 여러 개면 고르는 창이 뜨고, [다른 첨부 PDF]로 바꿔 볼 수 있습니다.
  그림(이미지)으로 붙인 도면은 PDF 가 아니라서 찾지 못합니다.
- 화면 위 오른쪽 버튼 (하네스 도면일 때만)
  - **좌표 수집기**: 도면에서 part list 등 기준 영역을 찍는 창을 엽니다.
  - **부품·전선 DB 조회**: 품번(또는 `ILSAN UL1007 22AWG` 같은 전선 표기)을 넣으면 정보, 두 개를 넣으면 체결 판정.
  - **DB 엑셀 열기**: 부품·전선 DB 엑셀을 엽니다.
- `HarnessCheck-console.exe` 는 명령줄용입니다 (같은 기능, 글자 출력):
  `HarnessCheck-console.exe review 도면.pdf` / `HarnessCheck-console.exe db "품번A" "품번B"`
- 직접 만들려면 윈도우에서 `build_exe.bat` (→ `dist\HarnessCheck.exe`).

소스로 실행할 때:

```
pip install -r requirements.txt
python harness_check.py                      # 도면 검토 화면
python harness_check.py 도면.pdf|도면.xlsx    # 바로 열고 검토 (엑셀이면 안에 든 PDF 개체)
python harness_check.py --type 특주 도면.pdf   # 도면 종류를 골라서 시작 (하네스 / 특주 / 공수)
python harness_check.py --picker [도면.pdf]   # 좌표 수집기
python harness_check.py review 도면.pdf|폴더 [--type 특주]  # 글자로 검토 결과
python harness_check.py db "품번A" ["품번B"]   # DB 조회 / 체결 판정
```

아래는 각 부분 설명입니다 (예전처럼 따로 실행해도 됩니다).

## pdf_coord_picker.py — 도면 좌표 수집기

PDF 도면을 열고 마우스로 점/영역을 찍으면, 이름과 함께 `coordinates.py`에 파이썬 코드로 저장합니다.

```
pip install -r requirements.txt
python pdf_coord_picker.py [도면.pdf]
```

- 클릭: 점 좌표 추가 / 드래그: 사각 영역 좌표 추가
- Ctrl+휠: 확대/축소, PageUp/PageDown: 페이지 이동
- 오른쪽 목록 더블클릭: 해당 위치로 이동 / Delete: 삭제

좌표는 PDF 포인트(pt) 단위, 페이지 왼쪽 위 원점(PyMuPDF 기준)으로 저장되며,
회전된 페이지도 회전 전 원본 좌표로 저장됩니다.

```python
from coordinates import COORDINATES
import pymupdf

c = COORDINATES["표제란"]
page = pymupdf.open("도면.pdf")[c["page"] - 1]
print(page.get_text("text", clip=pymupdf.Rect(c["rect"])))
```

## review_app.py — 도면 검토 프로그램 (화면)

```
python review_app.py              # 실행 후 [PDF 열기] (Ctrl+O)
python review_app.py 도면.pdf      # 바로 열고 검토
```

- PDF를 열면 등록된 검토 항목을 모두 실행하고, 결과(통과 / 확인 필요 / 실패)를 오른쪽에 보여줍니다.
- 항목을 고르면 도면에서 해당 위치를 강조하고, 아래 표(예: part list 품목)에서 행을 고르면 그 행을 강조합니다.
- 부품 조립/체결 사양: 실제 도면의 연결 묶음마다 한 행을 표시합니다. 부품 A/B/C…는 번호 접두사 없이 품번만 표시하고, 묶음을 선택하면 전체 네모 및 실제 인접 쌍별 판정 근거를 보여 줍니다. 묶음 판정 우선순위는 NG > 확인 필요 > OK입니다.
- 상세 표와 근거창은 가로·세로 스크롤바를 끌어 이동할 수 있으며, 가운데 마우스 버튼 드래그로도 이동합니다. 열 제목 경계를 끌어 열 너비를, 표와 근거창 사이 경계를 끌어 높이를 조절할 수 있습니다.
- `기준 영역 표시`: coordinates.py에 찍어 둔 영역을 회색 점선으로 표시합니다.
- F5: 다시 검토 / Ctrl+휠: 확대·축소 / 휠 버튼 드래그: 화면 이동
- (선택) `pip install tkinterdnd2` 를 하면 PDF를 창에 끌어다 놓아 열 수 있습니다.

## review.py — 검토 엔진 (글자 출력)

```
python review.py 도면.pdf            # 검토 결과 출력
python review.py 도면.pdf --debug    # + part list 확인용 PNG 저장 (<pdf이름>_partlist.png)
python review.py 도면폴더            # 폴더 안 PDF 전부
```

| 파일 | 역할 |
|---|---|
| `harness_check.py` | 하나로 묶은 실행 진입점 (화면 / 좌표 수집기 / review / db) |
| `apppaths.py` | 파일 위치 (소스 실행·exe 실행 공통, exe 옆 사용자 파일) |
| `coordio.py` | coordinates.py 읽기/쓰기 |
| `regions.py` | 도면 영역 찾기: designation 표 위로 올라가 처음 만나는 선이 밑변인 네모 = circuit diagram |
| `excel_pdf.py` | 엑셀 안 '개체 삽입' PDF 꺼내기 (`python excel_pdf.py 파일.xlsx [저장폴더]`) |
| `tests/` | 시험용 엑셀 만들기(`make_test_excels.py`)와 시험 파일 |
| `HarnessCheck.spec`, `build_exe.bat`, `.github/workflows/build-windows.yml` | 윈도우 exe 만들기 (자동 빌드 → Releases latest) |
| `coordinates.py` | 기준 좌표 (pdf_coord_picker.py로 생성) |
| `assembly.py` | 붙어 있는 네모 묶기, 두 부품 체결 판정 규칙 |
| `partsdb.py` | 내장 부품 DB(`data/harness_parts_db.xlsx`) 읽기와 오프라인 체결 판정 |
| `data/harness_parts_db.xlsx` | 내장 부품 DB (커넥터 후드·하우징, 인서트, 전선 대 전선 커넥터, 컨택트, 쐐기, 글랜드 + 조립 규칙 + 조합표) |
| `digikey.py` | Digi-Key 부품 검색 (API) |
| `numberbox.py` | 도면 안의 숫자가 든 네모 칸 찾기 |
| `partlist.py` | part list 표 찾기: 제목 줄부터 위로 표 테두리가 끝나는 곳까지 스캔, 칸별 텍스트 읽기 |
| `review.py` | 검토 항목 모음 + 실행. 화면/글자 출력 모두 여기 항목을 사용 |
| `review_app.py` | 검토 화면 |
| `pdf_viewer.py` | PDF 보기 위젯 (확대/축소, 영역 표시) |

### 현재 검토 항목

| 항목 | 내용 | 쓰는 좌표 |
|---|---|---|
| Part list 읽기 | 제목 줄부터 위로 표를 찾아 품목 행을 읽음 | `part list` |
| Part list 번호 ↔ 도면 번호 네모 | part list 위쪽(도면 영역)에서 숫자가 든 네모 칸을 찾아 part list No.와 양방향 대조 (도면에 없는 번호 / part list에 없는 번호) | `part list` (도면 영역은 자동) |
| 부품 조립/체결 사양 | 맞닿은 번호 네모의 품번·제조사 및 도면 기재 사양을 v2 호환관계/제조사 근거로 검토. 금지·확인된 불일치는 NG, 조건부/미확인은 확인 필요 | 자동 |
| 부품 DB 품번·사양 확인 | 지정 소모품 TYPE(명판·케이블·수축튜브·넘버링 등) 및 MAKER 공란/하이픈 제외 후 품목 조회·미등록·주석 충돌·출처 확인 | `part list` |

### 구 DB 설명 (legacy 참고 / 별도 지정 시에만 기존 판정 사용)

아래 영문 시트 및 판정 규칙은 `data/harness_parts_db_legacy.xlsx`를 `HARNESS_PARTS_DB`로 명시 지정한 경우에만 적용되는 기존 모드입니다. 기본 v2 검도에는 이 규칙을 적용하지 않습니다.

| 시트 | 내용 |
|---|---|
| `Inserts` / `Connectors` / `Contacts` / `Hoods_Housings` / `Glands` / `Others` | 부품 (1행 열 이름, 2행 한글 설명, 3행부터 데이터). 조회 키는 `pn_norm` (공백 제거·대문자) |
| `Size_Map` | 후드 크기별로 들어가는 인서트 크기 |
| `Compat_Pairs` | 조합표: `pn_a`, `pn_b`, `verdict`(OK / NG / 확인 필요), `reason`. 사내에서 확인한 조합을 행으로 추가하면 그대로 판정에 쓰임 |
| `Rules` | 조합표에 없을 때 쓰는 비교 규칙 R01~R16 설명 |
| `Wire_Styles` / `Wires` | 전선 형식별 정격, 그리고 일산전선(ILSAN) 카탈로그 품번 약 2,850개(UL1007·1015·1061·1185·1283·1284·MTW·2095·2463·2464·2516·2517·2547·2586·2725·2835·2919·4325·20155·20276·20811·21932·SVT·STO·TFR-CVV·VCT)의 도체 구성·단면적·심수·완성 외경. 제조사 표기가 없을 때 쓰는 UL 규격 공통값 |

- 판정 순서: 조합표 → 규칙(인서트·커넥터 짝, 커넥터↔쐐기, 인서트↔후드 크기, 인서트↔컨택트 계열·성별, 후드↔하우징 크기·잠금 방식, 후드↔글랜드 나사, 컨택트↔전선 굵기, 글랜드↔케이블 외경) → DB에 없으면 Digi-Key
- 전선은 Specification의 `1.5 SQ` 같은 표기, 케이블 외경은 `Ø12`, `OD 12mm`, `외경 12` 표기를 읽습니다.
- 전선은 일산 카탈로그 품번(`A2404C-026044`)이나 `ILSAN UL2464 AWG24 4C`, `UL1007 AWG22`, `ILSAN TFR-CVV 2.5SQ 4C` 처럼 적으면
  `Wires` 시트에서 도체 단면적과 완성 외경을 찾아 컨택트 적용 범위(R04)와 글랜드 고정 범위(R09)에 씁니다.
  품번이 아니라 형식으로 적어서 맞는 제품이 여럿(차폐 유무 등)이면 외경 범위로 판정하고, 범위가 걸치면 '판정 불가'로 둡니다.
  제조사 표기가 없거나 KDC처럼 DB에 없는 업체면 UL 규격 공통값을 쓰고, 다심 케이블은 외경을 쓰지 않으니 `Ø7.5` 처럼 외경을 함께 적으세요.
- 전선 하나만 확인: `python partsdb.py "ILSAN UL1283 8AWG"`
- 품번 하나만 확인: `python partsdb.py "09 33 016 2602" "09 33 000 6104"`
- 다른 엑셀 파일을 쓰려면 환경 변수 `HARNESS_PARTS_DB` 에 경로를 넣으세요.
- 현재 내용(품번 약 1,760개 + 전선 약 2,920줄): HARTING Han(인서트·후드·하우징·컨택트), ILME CNE, Amphenol C146 인서트, LAPP SKINTOP·HARTING 글랜드,
  전선 대 전선 커넥터(`Connectors` 시트) Molex Mini-Fit Jr.·Micro-Fit 3.0·KK 254, TE DEUTSCH DT·DTM·DTP·MATE-N-LOK, Amphenol AT, JST XH·PH·EH·VH·ZH·SH·GH·PA(하우징·헤더)와 각 컨택트·쐐기(웨지록).
  각 행에 출처와 신뢰도(A 제품 페이지 확인 / B 카탈로그 추출 / C 추론 / D 제3자)가 있습니다.
- 품번 찾기는 공백·`-`·`.` 차이와 Molex 10자리 표기 앞의 0을 무시합니다 (`39-01-2040` = `0039012040`).

### Digi-Key API 키 설정 (구 DB 모드에서만 사용, v2는 오프라인)

1. https://developer.digikey.com 무료 가입 → Organization/App 생성 (Production)
2. App에서 **ProductInformation V4** API 구독
3. 발급된 키를 PC 환경 변수에 등록 (명령 프롬프트에서 한 번, 이후 창을 새로 열기)
   ```
   setx DIGIKEY_CLIENT_ID "발급받은 Client ID"
   setx DIGIKEY_CLIENT_SECRET "발급받은 Client Secret"
   ```
키를 코드나 저장소에 넣지 마세요. 키가 없으면 이 항목은 "확인 필요"로 표시되고 나머지 검토는 그대로 동작합니다.
Digi-Key에 없는 부품(국내 업체/사내 코드)은 "판정 불가"로 표시됩니다.

### 검토 항목 추가하기

`review.py`의 "다음 검토 항목은 여기 아래에" 부분에 함수를 추가하면 화면에도 자동으로 나타납니다.

```python
@check("REVISION 표시 확인")
def check_revision(ctx):
    page, rect = ctx.region("REVISION")             # coordinates.py 이름
    part_list = ctx.results[PART_LIST].data          # 앞 항목 결과도 사용 가능
    ...
    return CheckResult("ok", "한 줄 요약", details=[...],
                       overlays=[Overlay(page.number, rect, "#1971c2", 2, "REVISION")])
```

Part list는 PDF의 벡터 선으로 찾고, 선이 이미지뿐인 스캔 도면이면 렌더링한 그림의 검은 픽셀 줄로 찾습니다
(스캔 도면은 글자 레이어가 없어 칸 내용은 비어 나옵니다). 감지 기준값은 `partlist.py` 맨 위 상수로 조정합니다.

### HMN assembly patch (2026-12-24)
H6B-TG-M20, HMN-DM and DLX-20-M exact catalogue evidence and their frame/hood/gland interfaces are recorded in the workbook. Existing conventional HMN 004/012/017 modules and verified HD frames are linked by TE's compatibility note. A verified single-frame HMN group uses only documented direct interfaces, includes dummy slots, and preserves all unresolved or ambiguous interfaces. The displayed slot count is not a substitute for actual BOM quantities, mating layout or cable clearance. Mechanical OK is not electrical/process approval. Research closure remains OPEN.

### Part List 검색 제외 및 묶음 선택 표시

- `Part list 읽기`와 번호 대조에는 모든 품목을 그대로 유지합니다. 부품 DB 품번·사양 확인 표에서만 명판/라벨·케이블/전선·수축튜브·넘버링·케이블타이 등 지정 TYPE 및 MAKER 공란(하이픈 포함)을 조회 전에 제외합니다. `CABLE GLAND`, `CABLE CONNECTOR` 등은 TYPE 전체 비교로 제외하지 않습니다. 조립 및 전선 규격 판정은 기존과 동일합니다.
- 조립/체결 사양 표에서 묶음을 선택하면 기존 도면 묶음과 해당 No.의 Part List 전체 행을 주황색으로 강조합니다. 같은 품번이라도 다른 No.는 함께 선택하지 않습니다. 다른 묶음을 선택하면 강조를 교체합니다.
