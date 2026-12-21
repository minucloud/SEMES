"""
coordinates.py 읽기/쓰기 (화면 없이 쓰는 부분)
- 좌표 수집기(pdf_coord_picker.py)가 저장하고, 검토 엔진(review.py)이 읽는다.
"""
import ast
import os
import pprint
from datetime import datetime

import apppaths

COORD_FILE = apppaths.user_file("coordinates.py")      # 저장 위치 (exe 로 실행하면 exe 옆)


def load_coordinates(path=None):
    """coordinates.py 안의 COORDINATES 딕셔너리를 읽어온다 (코드를 실행하지 않고 안전하게 파싱)."""
    path = path or apppaths.find_file("coordinates.py")
    if not os.path.exists(path):
        return {}
    with open(path, encoding="utf-8") as f:
        tree = ast.parse(f.read(), filename=path)
    for node in tree.body:
        if isinstance(node, ast.Assign) and any(
            isinstance(t, ast.Name) and t.id == "COORDINATES" for t in node.targets
        ):
            return ast.literal_eval(node.value)
    return {}


def save_coordinates(coords, path=None):
    """COORDINATES 딕셔너리를 파이썬 코드 형태로 저장한다."""
    path = path or COORD_FILE
    body = pprint.pformat(coords, indent=4, width=100, sort_dicts=False)
    text = (
        "# -*- coding: utf-8 -*-\n"
        "# 이 파일은 pdf_coord_picker.py 가 자동 생성합니다.\n"
        "# 직접 수정해도 되지만, 형식(파이썬 딕셔너리)은 유지해 주세요.\n"
        f"# 마지막 저장: {datetime.now():%Y-%m-%d %H:%M:%S}\n"
        "#\n"
        "# 좌표계: PDF 포인트(pt), 페이지 왼쪽 위 원점, 오른쪽 +x / 아래 +y (PyMuPDF 기준)\n"
        "#   회전된 페이지도 '회전 전 원본' 좌표로 저장되므로 get_text(clip=...)에 그대로 쓸 수 있음\n"
        "#   type 'rect'  -> rect  = (x0, y0, x1, y1)\n"
        "#   type 'point' -> point = (x, y)\n"
        "#   norm         -> 페이지 크기 대비 0~1 비율\n"
        "#   page         -> 1부터 시작하는 페이지 번호\n"
        "#\n"
        "# 사용 예:\n"
        "#   from coordinates import COORDINATES\n"
        "#   import pymupdf\n"
        "#   c = COORDINATES['표제란']\n"
        "#   page = pymupdf.open('도면.pdf')[c['page'] - 1]\n"
        "#   text = page.get_text('text', clip=pymupdf.Rect(c['rect']))\n"
        "\n"
        f"COORDINATES = {body}\n"
    )
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(text)
    os.replace(tmp, path)  # 저장 도중 끊겨도 기존 파일이 깨지지 않도록
