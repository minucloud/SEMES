"""
Part list 표 찾기
-----------------
coordinates.py 에 저장한 'part list' 영역(= 표의 제목 줄: No., Type, Specification ...)을
시작점으로, 위쪽으로 쌓이는 품목 행들을 스캔해서 "네모칸(표)이 끝나는 곳"을 찾는다.

동작 원리
  1. PDF 안의 선(벡터 그림)을 전부 모아 가로선 / 세로선으로 나눈다.
     - CAD에서 뽑은 PDF는 대부분 선이 벡터로 들어 있다.
     - 스캔 도면처럼 선이 이미지뿐이면, 페이지를 그림으로 렌더링해서 검은 픽셀 줄로 선을 찾는다(raster 방식).
  2. 제목 줄을 감싸는 세로선으로 표의 왼쪽/오른쪽 끝(x)과 열 구분선을 정한다.
     실제 표가 coordinates.py 기준 영역보다 짧아도(오른쪽 끝이 기준 안쪽) 그 세로선을 끝으로 잡는다.
  3. 제목 줄 윗변에서 출발해, 바로 위의 '표 폭 전체를 가로지르는 가로선'으로 한 칸씩 올라간다.
     두 가로선 사이를 표의 왼쪽·오른쪽 세로 테두리가 이어주고 있으면 같은 표의 한 행으로 인정한다.
  4. 테두리가 끊기거나 위에 가로선이 더 없으면, 거기가 표의 맨 위다.
  5. 찾은 행/열 칸마다 PDF 텍스트를 읽어 제목 줄 이름을 키로 하는 딕셔너리로 만든다.

좌표는 모두 PyMuPDF 기준(pt, 회전 전 원본 페이지, 왼쪽 위 원점, 아래로 +y).
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

import pymupdf

# ---- 조정 가능한 값 (도면 양식에 맞게 바꿔도 됨) ---------------------------------
LINE_TOL = 1.5          # 같은 선으로 볼 위치 오차 (pt)
LINE_THICKNESS = 2.0    # 이보다 얇은 채움 사각형은 '선'으로 본다 (pt)
H_COVERAGE = 0.9        # 표 폭의 이 비율 이상을 가로질러야 행 구분선으로 인정
HEADER_MARGIN = 15.0    # 표시한 제목 줄 영역보다 이만큼 넓게 테두리를 찾는다 (pt)
HEADER_MIN_WIDTH = 0.3  # 실제 표가 기준 영역보다 짧을 수 있음: 제목 줄 선이 기준 폭의 왼쪽 이 비율만 덮어도 후보로 본다
MAX_ROW_HEIGHT = 60.0   # 한 행 높이가 이보다 크면 표가 끝난 것으로 본다 (pt)
RASTER_ZOOM = 4.0       # raster 방식 렌더링 배율 (4 = 288 dpi)
RASTER_MIN_LEN = 12.0   # raster 방식에서 이보다 짧은 검은 줄은 선으로 보지 않음 (pt)


@dataclass
class PartListTable:
    rect: pymupdf.Rect                    # 표 전체 (제목 줄 포함)
    header_rect: pymupdf.Rect             # 감지된 제목 줄 칸
    col_xs: list[float]                   # 열 경계 x (왼쪽 → 오른쪽)
    row_ys: list[float]                   # 행 경계 y (위 → 아래, 마지막 두 개가 제목 줄)
    header: list[str]                     # 제목 줄 각 칸 글자
    rows: list[dict] = field(default_factory=list)  # 품목 행: 제목 줄에 가까운 것부터(아래 → 위)
    row_rects: list[pymupdf.Rect] = field(default_factory=list)  # rows 와 같은 순서의 행 영역
    method: str = "vector"                # 'vector' 또는 'raster'

    @property
    def row_count(self) -> int:
        return len(self.rows)


class PartListNotFound(Exception):
    pass


# =====================================================================
# 1. 선 모으기
# =====================================================================
def _add_line(p, q, H, V):
    """두 점을 잇는 선을 가로(H) / 세로(V) 목록에 넣는다. 대각선은 무시."""
    if abs(p.y - q.y) <= LINE_TOL:
        H.append(((p.y + q.y) / 2, min(p.x, q.x), max(p.x, q.x)))
    elif abs(p.x - q.x) <= LINE_TOL:
        V.append(((p.x + q.x) / 2, min(p.y, q.y), max(p.y, q.y)))


def vector_segments(page: pymupdf.Page):
    """PDF 벡터 그림에서 가로선 (y, x0, x1) / 세로선 (x, y0, y1) 목록을 뽑는다."""
    H, V = [], []
    for d in page.get_drawings():
        stroked = "s" in (d.get("type") or "")
        for it in d["items"]:
            op = it[0]
            if op == "l":
                _add_line(it[1], it[2], H, V)
            elif op == "re":
                r = pymupdf.Rect(it[1])
                if r.height <= LINE_THICKNESS and r.width > LINE_THICKNESS:      # 얇은 사각형 = 가로선
                    H.append(((r.y0 + r.y1) / 2, r.x0, r.x1))
                elif r.width <= LINE_THICKNESS and r.height > LINE_THICKNESS:    # 얇은 사각형 = 세로선
                    V.append(((r.x0 + r.x1) / 2, r.y0, r.y1))
                elif stroked:                                                    # 테두리 있는 사각형 = 4변
                    for a, b in ((r.tl, r.tr), (r.bl, r.br), (r.tl, r.bl), (r.tr, r.br)):
                        _add_line(a, b, H, V)
            elif op == "qu" and stroked:
                q = it[1]
                for a, b in ((q.ul, q.ur), (q.ur, q.lr), (q.lr, q.ll), (q.ll, q.ul)):
                    _add_line(a, b, H, V)
    return H, V


def raster_segments(page: pymupdf.Page, search: pymupdf.Rect):
    """선이 벡터가 아닐 때: search 영역을 그림으로 렌더링해서 검은 픽셀 줄로 선을 찾는다."""
    rot, derot = page.rotation_matrix, page.derotation_matrix
    clip = (search * rot).normalize() & page.rect      # 렌더링은 화면(회전 적용) 좌표 기준
    z = RASTER_ZOOM
    pix = page.get_pixmap(matrix=pymupdf.Matrix(z, z), clip=clip, colorspace=pymupdf.csGRAY, alpha=False)
    w, h, stride, s = pix.width, pix.height, pix.stride, pix.samples
    dark_run = re.compile(rb"[\x00-\x7f]{%d,}" % max(2, int(RASTER_MIN_LEN * z)))

    def to_page(px, py):
        return pymupdf.Point(clip.x0 + px / z, clip.y0 + py / z) * derot

    H, V = [], []
    for y in range(h):                                   # 가로 방향 검은 줄
        row = s[y * stride: y * stride + w]
        for m in dark_run.finditer(row):
            _add_line(to_page(m.start(), y + 0.5), to_page(m.end(), y + 0.5), H, V)
    for x in range(w):                                   # 세로 방향 검은 줄
        col = s[x: h * stride: stride]
        for m in dark_run.finditer(col):
            _add_line(to_page(x + 0.5, m.start()), to_page(x + 0.5, m.end()), H, V)
    return H, V


def _merge(segs):
    """같은 위치(±LINE_TOL)의 선들을 묶고, 이어진 구간을 합친다 -> [(위치, [(a, b), ...]), ...]"""
    groups = []
    for pos, a, b in sorted(segs):
        if groups and pos - groups[-1]["last"] <= LINE_TOL:
            g = groups[-1]
            g["last"] = pos
            g["sum"] += pos
            g["n"] += 1
            g["iv"].append((a, b))
        else:
            groups.append({"last": pos, "sum": pos, "n": 1, "iv": [(a, b)]})
    out = []
    for g in groups:
        ivs = []
        for a, b in sorted(g["iv"]):
            if ivs and a <= ivs[-1][1] + LINE_TOL:
                ivs[-1][1] = max(ivs[-1][1], b)
            else:
                ivs.append([a, b])
        out.append((g["sum"] / g["n"], [tuple(i) for i in ivs]))
    return out


def _coverage(ivs, a, b):
    """구간 [a, b] 중 선이 덮고 있는 비율 (0~1)."""
    if b <= a:
        return 0.0
    covered = sum(max(0.0, min(y, b) - max(x, a)) for x, y in ivs)
    return covered / (b - a)


def _spans(ivs, a, b):
    """선 하나가 [a, b] 전체를 (오차 범위 내에서) 끊김 없이 잇고 있는가."""
    return any(x <= a + LINE_TOL and y >= b - LINE_TOL for x, y in ivs)


# =====================================================================
# 2. 표 찾기
# =====================================================================
def _detect(H, V, header: pymupdf.Rect):
    Hg, Vg = _merge(H), _merge(V)
    hc = (header.y0 + header.y1) / 2

    # (1) 제목 줄 윗변 / 아랫변: 제목 줄 영역 가까이에서 제목 줄 폭을 대부분 덮는 가로선
    def wide_lines(x0, x1):
        return [y for y, ivs in Hg if _coverage(ivs, x0, x1) >= H_COVERAGE]

    # 실제 표의 오른쪽 끝은 기준 영역 안쪽에 있을 수 있으므로(기준보다 짧은 표),
    # 기준 폭 전체가 아니라 왼쪽 HEADER_MIN_WIDTH 만큼만 덮어도 제목 줄 선 후보로 본다.
    # 실제 오른쪽 끝은 아래 (2)에서 제목 줄을 잇는 세로선으로 정한다.
    win = header.height + HEADER_MARGIN
    left_part = header.x0 + header.width * HEADER_MIN_WIDTH
    near = [y for y in wide_lines(header.x0, left_part) if header.y0 - win <= y <= header.y1 + win]
    tops = [y for y in near if y <= hc]
    bots = [y for y in near if y >= hc]
    if not tops or not bots:
        raise PartListNotFound("제목 줄 위/아래 가로선을 찾지 못했습니다.")
    h_top, h_bot = max(tops), min(bots)

    # (2) 표 왼쪽/오른쪽 끝과 열 경계: 제목 줄 칸을 위아래로 잇는 세로선.
    #     단, 제목 줄 윗선·아랫선이 실제로 그어진 범위 안의 세로선만 (바깥의 도면 프레임 선 제외)
    def line_extent(y):
        ivs = dict(Hg)[y]
        return max(ivs, key=lambda iv: max(0.0, min(iv[1], header.x1) - max(iv[0], header.x0)))

    (a0, a1), (b0, b1) = line_extent(h_top), line_extent(h_bot)
    lo = max(a0, b0, header.x0 - HEADER_MARGIN) - LINE_TOL
    hi = min(a1, b1, header.x1 + HEADER_MARGIN) + LINE_TOL
    xs = sorted(x for x, ivs in Vg if lo <= x <= hi and _spans(ivs, h_top, h_bot))
    if len(xs) < 2:
        raise PartListNotFound("제목 줄 좌우 세로 테두리를 찾지 못했습니다.")
    tx0, tx1 = xs[0], xs[-1]
    if not all(_coverage(dict(Hg)[y], tx0, tx1) >= H_COVERAGE for y in (h_top, h_bot)):
        raise PartListNotFound("제목 줄 위/아래 가로선이 표 폭을 덮지 않습니다.")
    v_by_x = dict(Vg)

    def border_spans(x, a, b):
        return any(abs(gx - x) <= LINE_TOL and _spans(ivs, a, b) for gx, ivs in v_by_x.items())

    # (3) 위로 한 칸씩 올라가기
    row_ys = [h_bot, h_top]
    cur = h_top
    for y in sorted((y for y in wide_lines(tx0, tx1) if y < cur - LINE_TOL), reverse=True):
        if cur - y > MAX_ROW_HEIGHT:
            break
        if not (border_spans(tx0, y, cur) and border_spans(tx1, y, cur)):
            break                       # 좌우 테두리가 끊김 -> 표 끝
        row_ys.append(y)
        cur = y
    row_ys.sort()
    return row_ys, xs


def _cell_texts(page, row_ys, col_xs):
    """행/열 칸마다 글자를 모은다 -> [[칸 글자, ...], ...] (위 행부터)."""
    words = page.get_text("words")
    grid = [[[] for _ in range(len(col_xs) - 1)] for _ in range(len(row_ys) - 1)]
    for w in words:
        cx, cy = (w[0] + w[2]) / 2, (w[1] + w[3]) / 2
        r = next((i for i in range(len(row_ys) - 1) if row_ys[i] <= cy < row_ys[i + 1]), None)
        c = next((j for j in range(len(col_xs) - 1) if col_xs[j] <= cx < col_xs[j + 1]), None)
        if r is not None and c is not None:
            grid[r][c].append(w)
    return [[" ".join(w[4] for w in sorted(cell, key=lambda w: (round(w[1]), w[0]))) for cell in row]
            for row in grid]


def find_part_list(page: pymupdf.Page, header_rect, *, allow_raster=True, what: str = "Part list") -> PartListTable:
    """
    header_rect : coordinates.py 의 'part list' rect (제목 줄). designation 처럼 같은 모양의 표에도 쓴다.
    what        : 오류 문구에 쓸 표 이름
    반환        : PartListTable  (못 찾으면 PartListNotFound 예외)
    """
    header = pymupdf.Rect(header_rect)
    errors = []
    methods = [("vector", lambda: vector_segments(page))]
    if allow_raster:
        # 제목 줄부터 페이지 맨 위까지만 렌더링 (표는 위로 쌓이므로)
        search = pymupdf.Rect(header.x0 - HEADER_MARGIN, 0,
                              header.x1 + HEADER_MARGIN, header.y1 + header.height + HEADER_MARGIN)
        methods.append(("raster", lambda: raster_segments(page, search)))

    for name, get in methods:
        H, V = get()
        try:
            row_ys, col_xs = _detect(H, V, header)
        except PartListNotFound as e:
            errors.append(f"[{name}] {e}")
            continue
        texts = _cell_texts(page, row_ys, col_xs)
        head = texts[-1]
        keys = [h or f"col{i + 1}" for i, h in enumerate(head)]
        rows = [dict(zip(keys, r)) for r in reversed(texts[:-1])]   # 제목 줄 바로 위 행부터
        row_rects = [pymupdf.Rect(col_xs[0], row_ys[i], col_xs[-1], row_ys[i + 1])
                     for i in reversed(range(len(row_ys) - 2))]
        return PartListTable(
            rect=pymupdf.Rect(col_xs[0], row_ys[0], col_xs[-1], row_ys[-1]),
            header_rect=pymupdf.Rect(col_xs[0], row_ys[-2], col_xs[-1], row_ys[-1]),
            col_xs=col_xs, row_ys=row_ys, header=head, rows=rows, row_rects=row_rects,
            method=name,
        )
    raise PartListNotFound(f"{what} 표를 찾지 못했습니다.\n  " + "\n  ".join(errors))


# =====================================================================
# 3. 확인용 그림 저장
# =====================================================================
def save_debug_image(page: pymupdf.Page, table: PartListTable, path: str, zoom: float = 2.0):
    """찾은 표를 도면 위에 색칠해서 PNG로 저장 (빨강: 표 전체, 파랑: 행/열 경계, 초록: 제목 줄)."""
    doc = pymupdf.open()
    doc.insert_pdf(page.parent, from_page=page.number, to_page=page.number)
    p = doc[0]
    rot = p.rotation_matrix  # 그리기는 원본 좌표, 잘라내기(clip)는 화면(회전 적용) 좌표

    def r_(x0, y0, x1, y1):
        return pymupdf.Rect(x0, y0, x1, y1)

    sh = p.new_shape()
    for y in table.row_ys:
        sh.draw_rect(r_(table.rect.x0, y, table.rect.x1, y))
    for x in table.col_xs:
        sh.draw_rect(r_(x, table.rect.y0, x, table.rect.y1))
    sh.finish(color=(0, 0.35, 1), width=0.8)
    sh.draw_rect(r_(*table.header_rect))
    sh.finish(color=(0, 0.7, 0), width=1.5)
    sh.draw_rect(r_(*table.rect))
    sh.finish(color=(1, 0, 0), width=2)
    sh.commit()

    clip = (pymupdf.Rect(table.rect) * rot).normalize() + (-40, -40, 40, 40)
    p.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip & p.rect).save(path)
    doc.close()
