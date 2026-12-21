"""
도면 영역 찾기 (하네스 도면)
=============================

  designation    : coordinates.py 의 'designation' 영역(= 표의 제목 줄)에서 시작해
                   part list 와 같은 방식으로 위로 쌓인 행을 스캔한 표.
  circuit diagram: designation 표의 맨 위 모서리(윗변 가운데)에서 곧장 위로 올라가다가
                   처음 만나는 가로 직선 → 그 직선을 밑변으로 하는 닫힌 네모.
                   (그 직선 위로, 올라간 지점에서 가장 가까운 왼쪽·오른쪽 세로선과
                    두 세로선이 끊김 없이 이어지는 윗선으로 닫힌 네모)

좌표는 PyMuPDF 기준(pt, 회전 전 원본 페이지, 왼쪽 위 원점, 아래로 +y).
"""
from __future__ import annotations

from dataclasses import dataclass

import pymupdf

from partlist import LINE_TOL, _coverage, _merge, _spans, vector_segments

EDGE_COVER = 0.9          # 네모의 밑변이 이 비율 이상 그려져 있어야 인정 (윗변은 끊김 없이 이어져야 함)
MIN_SIDE = 5.0            # 이보다 작은 네모는 영역으로 보지 않음 (pt)


class RegionNotFound(Exception):
    pass


@dataclass
class BoxAbove:
    rect: pymupdf.Rect          # 찾은 네모
    hit_y: float                # 처음 만난 가로선 위치
    start: pymupdf.Point        # 올라가기 시작한 점


def box_above(page: pymupdf.Page, start: pymupdf.Point, segments=None) -> BoxAbove:
    """
    start 점에서 위로 올라가 처음 만나는 가로선을 찾고, 그 선을 밑변으로 하는 닫힌 네모를 돌려준다.
    """
    H, V = segments if segments else vector_segments(page)
    Hg, Vg = _merge(H), _merge(V)
    x, y0 = start.x, start.y

    # (1) 위로 올라가며 x 를 지나는 첫 가로선 (출발한 선 자체는 제외)
    above = [(y, ivs) for y, ivs in Hg
             if y < y0 - LINE_TOL and any(a - LINE_TOL <= x <= b + LINE_TOL for a, b in ivs)]
    if not above:
        raise RegionNotFound("위로 올라가도 만나는 가로선이 없습니다.")
    hit_y, hit_ivs = max(above, key=lambda t: t[0])

    # (2) 그 선 바로 위로 이어지는 세로선 중 x 에서 가장 가까운 왼쪽/오른쪽
    def rising(gx_ivs):
        _gx, ivs = gx_ivs
        return any(a <= hit_y + LINE_TOL and b >= hit_y - LINE_TOL and b - a > LINE_TOL and a < hit_y - LINE_TOL
                   for a, b in ivs)

    lefts = sorted((g for g in Vg if g[0] < x - LINE_TOL and rising(g)), key=lambda g: x - g[0])
    rights = sorted((g for g in Vg if g[0] > x + LINE_TOL and rising(g)), key=lambda g: g[0] - x)

    # (3) 왼쪽·오른쪽 세로선을 가까운 순으로 짝지어, 위쪽을 닫는 가로선이 있는 첫 네모
    for lx, livs in lefts[:8]:
        for rx, rivs in rights[:8]:
            if _coverage(hit_ivs, lx, rx) < EDGE_COVER:
                continue                                    # 밑변이 두 세로선 사이를 덮지 않음
            # 윗변은 완전히 막힌 선이어야 한다: 왼쪽 세로선부터 오른쪽 세로선까지 끊김 없이 이어진 선.
            # 중간이 끊어진 선(안쪽 전선, 점선 등)은 건너뛰고 계속 위로 올라간다.
            tops = sorted((y for y, ivs in Hg if y < hit_y - MIN_SIDE and _spans(ivs, lx, rx)), reverse=True)
            for ty in tops:
                if _spans(livs, ty, hit_y) and _spans(rivs, ty, hit_y):
                    r = pymupdf.Rect(lx, ty, rx, hit_y)
                    if r.width >= MIN_SIDE:
                        return BoxAbove(r, hit_y, pymupdf.Point(x, y0))
                    break
    raise RegionNotFound(f"y={hit_y:.1f} pt 가로선 위로 닫힌 네모를 찾지 못했습니다 (세로 테두리나 윗선이 끊겨 있음).")
