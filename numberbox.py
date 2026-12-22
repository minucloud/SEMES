"""
도면 안의 '숫자가 들어 있는 네모 칸' 찾기
-------------------------------------------
도면에 part list 번호를 표시하는 네모 칸(□ 안에 1, 2, 3 ...)을 찾는다.

동작 원리 (숫자 글자를 기준으로 찾음)
  1. 검색 영역 안에서 숫자로 읽히는 글자를 모두 찾는다.
  2. 각 숫자 글자에서 위/아래/왼쪽/오른쪽으로 그 숫자를 가로지르는 선들을 가까운 순서로 찾는다.
  3. 그 선들로 만들 수 있는 네모 중 끊김 없이 닫히고, 안에 그 숫자 하나만 들어 있는
     가장 작은 네모를 '번호 네모'로 인정한다.
  - 네모 크기·모양(가로세로 비율)은 따지지 않는다. 작은 칸이든 큰 칸이든, 길쭉한 칸이든 숫자 하나만 들어 있으면 인정.
  - 숫자에 딱 붙어 글자 칸보다 작은 네모도 찾는다 (선을 글자 칸 바깥이 아니라 숫자 가운데에서부터 찾음).
  - 네모가 사각형 하나로 그려졌든, 선 4개로 따로 그려졌든 모두 찾는다.
  - 'NOTE 1. ...' 처럼 다른 글자와 같이 들어 있는 칸, 숫자가 둘 이상 든 칸은 제외된다.
"""

from __future__ import annotations

from dataclasses import dataclass

import pymupdf

from partlist import LINE_THICKNESS, LINE_TOL, _coverage, _merge, vector_segments

# ---- 조정 가능한 값 -------------------------------------------------------
BOX_MIN = 2.0        # 네모 한 변 최소 길이 (pt) — 선 겹침을 네모로 잘못 보지 않게
EDGE_COVER = 0.9     # 네모의 각 변이 이 비율 이상 그려져 있어야 닫힌 네모로 인정
CANDIDATES = 6       # 방향마다 살펴볼 선 수 (가까운 순). 숫자와 네모 사이에 다른 선이 지나가도 찾도록
GLYPH_KEEP = 0.25    # 글자 가운데에서 글자 칸 크기의 이 비율 안쪽의 선은 숫자를 지나는 선으로 보고 무시

_CIRCLED = {chr(0x2460 + i): str(i + 1) for i in range(20)}          # ①~⑳ → 1~20
_STRIP = "()[]{}<>.,:;'\"#*-_ "


def norm_no(text: str) -> str:
    """번호 표기를 비교하기 쉽게: '(3)', '3.', '03', '③' → '3' / 숫자가 아니면 대문자 그대로"""
    t = "".join(_CIRCLED.get(ch, ch) for ch in text.strip()).strip(_STRIP)
    return str(int(t)) if t.isdigit() else t.upper()


@dataclass
class NumberBox:
    number: str            # 정규화된 번호 ('3')
    text: str              # 도면에 적힌 그대로 ('03')
    rect: pymupdf.Rect     # 네모 칸
    text_rect: pymupdf.Rect


def _lines_toward(groups, pos, cross, direction, min_gap):
    """
    pos(숫자 글자 가운데)에서 direction(-1: 작은 쪽, +1: 큰 쪽)으로 min_gap 이상 떨어진,
    cross 지점을 지나는 선들을 가까운 순서로 최대 CANDIDATES 개 [(위치, 구간 목록), ...].
    글자 칸(글꼴 높이만큼 잡힌 상자)보다 안쪽에 있는 선도 찾으므로, 숫자에 딱 붙은 작은 네모도 찾는다.
    """
    found = []
    for p, ivs in groups:
        d = (p - pos) * direction
        if d >= min_gap and any(a - LINE_TOL <= cross <= b + LINE_TOL for a, b in ivs):
            found.append((d, p, ivs))
    found.sort(key=lambda t: t[0])
    return [(p, ivs) for _d, p, ivs in found[:CANDIDATES]]


def _closed(top, bot, left, right, r) -> bool:
    return (_coverage(top[1], r.x0, r.x1) >= EDGE_COVER and _coverage(bot[1], r.x0, r.x1) >= EDGE_COVER
            and _coverage(left[1], r.y0, r.y1) >= EDGE_COVER and _coverage(right[1], r.y0, r.y1) >= EDGE_COVER)


SIDE_NAMES = ("위", "아래", "왼쪽", "오른쪽")          # 네모 변 이름
SIDE_DIRS = ("위쪽", "아래쪽", "왼쪽", "오른쪽")        # 숫자에서 본 방향


def display_side_names(rotation: int) -> tuple[str, str, str, str]:
    """원본 위/아래/왼쪽/오른쪽을 화면에 보이는 방향 이름으로 바꾼다."""
    return {
        0: SIDE_NAMES,
        90: ("오른쪽", "왼쪽", "위", "아래"),
        180: ("아래", "위", "오른쪽", "왼쪽"),
        270: ("왼쪽", "오른쪽", "아래", "위"),
    }[rotation % 360]


def _side_cover(t, b, l, rt, r):
    return (_coverage(t[1], r.x0, r.x1), _coverage(b[1], r.x0, r.x1),
            _coverage(l[1], r.y0, r.y1), _coverage(rt[1], r.y0, r.y1))


def _gaps(ivs, a, b):
    """병합된 선에서 실제로 덮이지 않은 구간 (coverage 계산과 같은 기준)."""
    out, cur = [], a
    for x, y in sorted(ivs):
        if y <= cur or x >= b:
            continue
        if x > cur:
            out.append((cur, min(x, b)))
        cur = max(cur, y)
    if cur < b:
        out.append((cur, b))
    return out


def _shapes_near(page):
    """숫자 주변에 있을 수 있는 '네모로 읽지 못하는 모양': 곡선 도형, 테두리 없는 채운 도형, 그림."""
    curves, fills = [], []
    for d in page.get_drawings():
        r = pymupdf.Rect(d["rect"])
        typ = d.get("type") or ""
        ops = {it[0] for it in d["items"]}
        if "c" in ops:
            curves.append(r)
        if "s" not in typ and "f" in typ and r.width > LINE_THICKNESS and r.height > LINE_THICKNESS:
            fills.append(r)
    images = []
    try:
        images = [pymupdf.Rect(i["bbox"]) for i in page.get_image_info()]
    except Exception:
        pass
    return curves, fills, images


def _neighbors(w, tr, all_words):
    """같은 줄에서 숫자 바로 옆에 붙은 글자 (치수·핀 번호·노트 번호인지 짐작용)."""
    out = []
    for o in all_words:
        if o is w:
            continue
        orc = pymupdf.Rect(o[:4])
        overlap = min(orc.y1, tr.y1) - max(orc.y0, tr.y0)
        gap = max(orc.x0 - tr.x1, tr.x0 - orc.x1, 0)
        if overlap > 0.5 * min(orc.height, tr.height) and gap <= 2 * tr.height:
            out.append((orc.x0, o[4]))
    return [t for _x, t in sorted(out)]


def _diagnose(w, tr, cx, cy, dirs, combos, other_box, shapes, all_words, *,
              gap_lines=None, side_names=SIDE_NAMES):
    """네모로 인정되지 않은 숫자 하나의 자세한 사유 → (종류, 사유 문장 목록)"""
    reasons = []
    if other_box is not None:
        r, others = other_box
        shown = ", ".join(f"'{t}'" for t in others[:6]) + (f" 외 {len(others) - 6}개" if len(others) > 6 else "")
        reasons.append(f"숫자를 둘러싼 가장 작은 닫힌 네모 안에 다른 글자 {len(others)}개({shown})가 같이 있어서, "
                       "숫자 하나만 든 번호 네모가 아님")
        kind = "다른 글자와 같은 네모"
    else:
        kind = "닫힌 네모 없음"
        empty = [side_names[i] for i, d in enumerate(dirs) if not d]
        best = None
        if empty:
            reasons.append(f"숫자 기준 {'·'.join(empty)}에 조건을 충족하는 선 후보가 없음 → 네모가 닫힐 수 없음")
        else:
            # 가장 닫힌 것에 가까운 후보: 90% 넘게 그려진 변이 많은 것 → 덜 그려진 변의 비율이 큰 것 → 작은 것
            def closeness(c):
                cov = _side_cover(*c[2:], c[1])
                return (sum(v >= EDGE_COVER for v in cov), min(cov), -c[0])
            best = max(combos, key=closeness, default=None)
            if best is None:
                reasons.append("네 방향 선은 있지만 그 선들로 크기 있는 네모를 만들 수 없음")
            else:
                _a, r, t, b, l, rt = best
                cov = _side_cover(t, b, l, rt, r)
                parts = ", ".join(f"{n} {c * 100:.1f}%" for n, c in zip(side_names, cov))
                spans = ((t[0], t[1], r.x0, r.x1, "x"), (b[0], b[1], r.x0, r.x1, "x"),
                         (l[0], l[1], r.y0, r.y1, "y"), (rt[0], rt[1], r.y0, r.y1, "y"))
                weak = []
                for n, c, (pos, ivs, a, z, ax) in zip(side_names, cov, spans):
                    if c < EDGE_COVER:
                        weak.append(f"{n} 변({c * 100:.1f}% 연결)")
                        if gap_lines is not None:
                            for p, q in _gaps(ivs, a, z):
                                gap_lines.append((p, pos, q, pos) if ax == "x" else (pos, p, pos, q))
                reasons.append(f"가장 닫힌 모양에 가까운 후보의 연결 비율: {parts}")
                reasons.append(f"실패 원인: {', '.join(weak)}의 선이 부족함. "
                               f"네 변이 각각 {EDGE_COVER * 100:.0f}% 이상 연결되어야 함.")
                if gap_lines:
                    reasons.append("선이 부족한 실제 구간은 번호 선택 시 자주색 점선으로 표시됨.")
        many = [side_names[i] for i, d in enumerate(dirs) if len(d) >= CANDIDATES]
        nearly = best is not None and closeness(best)[0] >= 3 if not empty else False
        if many and not empty and not nearly:
            reasons.append(f"{'·'.join(many)}에 숫자를 지나는 선이 {CANDIDATES}개 이상 있어서 가까운 {CANDIDATES}개까지만 살펴봄 "
                           "(전선·빗금 등이 많으면 그 너머의 네모는 보지 못함)")
    curves, fills, images = shapes
    big = 20 * max(tr.height, 1.0)

    def around(rs):
        return [r for r in rs if r.contains(pymupdf.Point(cx, cy)) and r.width <= big and r.height <= big]

    if around(curves):
        reasons.append("숫자를 곡선 도형이 둘러싸고 있음 — 동그라미·둥근 모서리는 네모 선으로 읽지 않음")
    if around(fills):
        reasons.append("숫자가 테두리 없이 채운 도형 위에 있음 — 채운 면은 네모 선으로 읽지 않음")
    if [r for r in images if r.contains(pymupdf.Point(cx, cy))]:
        reasons.append("숫자가 그림(이미지) 위에 있음 — 그림 속에 그려진 네모 선은 읽지 못함")
    nb = _neighbors(w, tr, all_words)
    if nb:
        shown = ", ".join(f"'{t}'" for t in nb[:6]) + (f" 외 {len(nb) - 6}개" if len(nb) > 6 else "")
        reasons.append(f"같은 줄 바로 옆 글자: {shown} — 치수·핀 번호·노트 번호 등 번호 네모가 아닌 숫자일 수 있음")
    else:
        reasons.append("같은 줄 바로 옆에 다른 글자 없음")
    return kind, reasons


def find_number_boxes(page: pymupdf.Page, region: pymupdf.Rect, segments=None, *,
                      debug_lines: list[tuple[float, float, float, float]] | None = None,
                      candidate_debug: dict[str, list[dict]] | None = None
                      ) -> tuple[list[NumberBox], list[dict]]:
    """
    region 안에서 숫자 하나만 든 네모 칸을 크기와 상관없이 모두 찾는다.
    반환: (네모 칸 목록, 번호 네모로 인정되지 않은 숫자 목록
           [{'number','text','rect','kind','reasons'}])  — reasons 는 왜 인정되지 않았는지 자세한 사유
    debug_lines: 지정하면 병합 전 선의 양 끝 좌표 (x0, y0, x1, y1)를 목록에 추가한다.
    candidate_debug: 번호별 실제 탐색 후보(병합 후, 방향별 최대 CANDIDATES 그룹)와 판정 사유.
                     같은 번호가 여러 곳에 있거나 인식 실패한 경우도 모두 저장한다.
    """
    H, V = segments if segments else vector_segments(page)
    # 디버그 표시: 병합 전 추출된 모든 가로선/세로선을 원본 페이지 좌표로 전달.
    # 박스 판정에는 영향을 주지 않으며, 이미지 픽셀이나 글자 영역은 포함하지 않는다.
    if debug_lines is not None:
        debug_lines.extend((x0, y, x1, y) for y, x0, x1 in H)
        debug_lines.extend((x, y0, x, y1) for x, y0, y1 in V)
    Hg, Vg = _merge(H), _merge(V)
    all_words = page.get_text("words")
    centers = [((o[0] + o[2]) / 2, (o[1] + o[3]) / 2, o) for o in all_words]
    words = [w for w in all_words if pymupdf.Point((w[0] + w[2]) / 2, (w[1] + w[3]) / 2) in region]
    shapes = None
    side_names = display_side_names(page.rotation)

    boxes, loose = [], []
    for w in words:
        n = norm_no(w[4])
        if not n.isdigit():
            continue
        tr = pymupdf.Rect(w[:4])
        cx, cy = (tr.x0 + tr.x1) / 2, (tr.y0 + tr.y1) / 2
        # 글자 칸(tr)은 글꼴 기준이라 실제 숫자 모양보다 위아래로 크다. 숫자에 딱 붙은 작은 네모는
        # 선이 글자 칸 안쪽에 있으므로, 글자 가운데에서 출발해 숫자 모양 안쪽(가운데 부근)만 피한다.
        gy, gx = tr.height * GLYPH_KEEP, tr.width * GLYPH_KEEP
        tops = _lines_toward(Hg, cy, cx, -1, gy)
        bots = _lines_toward(Hg, cy, cx, +1, gy)
        lefts = _lines_toward(Vg, cx, cy, -1, gx)
        rights = _lines_toward(Vg, cx, cy, +1, gx)
        dirs = (tops, bots, lefts, rights)
        trace = None
        if candidate_debug is not None:
            trace = {"text": w[4], "rect": tr, "directions": dirs, "side_names": side_names,
                     "kind": "", "reasons": [], "gaps": []}
            candidate_debug.setdefault(n, []).append(trace)
        combos = []
        for t in tops:
            for b in bots:
                for l in lefts:
                    for rt in rights:
                        r = pymupdf.Rect(l[0], t[0], rt[0], b[0])
                        if r.width >= BOX_MIN and r.height >= BOX_MIN:
                            combos.append((r.width * r.height, r, t, b, l, rt))
        combos.sort(key=lambda c: c[0])
        box, other_box = None, None
        for _area, r, t, b, l, rt in combos:            # 작은 네모부터
            if not _closed(t, b, l, rt, r):
                continue
            # 네모 안에 이 숫자 말고 다른 글자가 있으면 번호 네모가 아님 (예: 'NOTE 1.', '9 10')
            # 기존 판정 방식: 가장 작은 닫힌 후보에 다른 글자가 있으면 여기서 멈춘다.
            others = [o[4] for x, y, o in centers if o is not w and r.x0 <= x <= r.x1 and r.y0 <= y <= r.y1]
            if others:
                other_box = (r, others)
                break
            box = r
            break
        if box is not None:
            boxes.append(NumberBox(n, w[4], box, tr))
            if trace is not None:
                cov = _side_cover(t, b, l, rt, box)
                parts = ", ".join(f"{name} {c * 100:.1f}%" for name, c in zip(side_names, cov))
                trace.update(box=box, kind="번호 네모 인식 성공",
                             reasons=[f"채택된 네모의 연결 비율: {parts}",
                                      f"각 변이 {EDGE_COVER * 100:.0f}% 이상 연결되고 안에 다른 글자가 없음."])
        else:
            if shapes is None:
                shapes = _shapes_near(page)
            kind, reasons = _diagnose(w, tr, cx, cy, dirs, combos, other_box, shapes, all_words,
                                      gap_lines=trace["gaps"] if trace is not None else None, side_names=side_names)
            if trace is not None:
                trace.update(kind=kind, reasons=reasons)
            loose.append({"number": n, "text": w[4], "rect": tr, "kind": kind, "reasons": reasons})
    return boxes, loose
