# -*- coding: utf-8 -*-
# 이 파일은 pdf_coord_picker.py 가 자동 생성합니다.
# 직접 수정해도 되지만, 형식(파이썬 딕셔너리)은 유지해 주세요.
# 마지막 저장: 2026-12-21 13:37:12
#
# 좌표계: PDF 포인트(pt), 페이지 왼쪽 위 원점, 오른쪽 +x / 아래 +y (PyMuPDF 기준)
#   회전된 페이지도 '회전 전 원본' 좌표로 저장되므로 get_text(clip=...)에 그대로 쓸 수 있음
#   type 'rect'  -> rect  = (x0, y0, x1, y1)
#   type 'point' -> point = (x, y)
#   norm         -> 페이지 크기 대비 0~1 비율
#   page         -> 1부터 시작하는 페이지 번호
#
# 사용 예:
#   from coordinates import COORDINATES
#   import pymupdf
#   c = COORDINATES['표제란']
#   page = pymupdf.open('도면.pdf')[c['page'] - 1]
#   text = page.get_text('text', clip=pymupdf.Rect(c['rect']))

COORDINATES = {   'part list': {   'type': 'rect',
                     'page': 1,
                     'rect': (431.04, 497.44, 808.21, 506.69),
                     'norm': (0.51199, 0.83565, 0.95999, 0.85119),
                     'page_size': (841.89, 595.28),
                     'source': 'D201-72468A_001_CABLE-CRF-1A-1_PM1 DRY PUMP SIGNAL.pdf',
                     'memo': "No., Type, Specification, Maker, Q'ty, Remark"},
    'REVISION': {   'type': 'rect',
                    'page': 1,
                    'rect': (34.12, 519.65, 371.77, 574.72),
                    'norm': (0.04053, 0.87296, 0.44159, 0.96547),
                    'page_size': (841.89, 595.28),
                    'source': 'D201-72468A_001_CABLE-CRF-1A-1_PM1 DRY PUMP SIGNAL.pdf',
                    'memo': '세모 표시 도면에 존재하는지'},
    'designation': {   'type': 'rect',
                       'page': 1,
                       'rect': (34.26, 496.43, 405.59, 506.78),
                       'norm': (0.04069, 0.83395, 0.48176, 0.85134),
                       'page_size': (841.89, 595.28),
                       'source': 'D203-92386A-000-HARNESS-ECAT CHILLER OUT TO TMF IN.pdf'},
    '도면 경계선': {   'type': 'rect',
                  'page': 1,
                  'rect': (408.32, 20.15, 808.16, 298.02),
                  'norm': (0.485, 0.03385, 0.95994, 0.50064),
                  'page_size': (841.89, 595.28),
                  'source': 'D203-92386A-000-HARNESS-ECAT CHILLER OUT TO TMF IN.pdf',
                  'memo': '위쪽 / 오른쪽 모서리만 적용'}}
