"""
도면 검토 엔진 (화면 없이도 동작)

    python review.py 도면.pdf            # 검토 결과를 글자로 출력
    python review.py 도면.pdf --debug    # + part list 확인용 PNG 저장
    python review.py 도면폴더            # 폴더 안 PDF 전부 (엑셀 안 PDF 개체 포함)
    python review.py 도면.xlsx           # 엑셀에 '개체 삽입'으로 넣은 PDF 전부
    python review.py 도면.pdf --type 특주  # 도면 종류: 하네스(기본) / 특주 / 공수

화면 프로그램(review_app.py)도 이 파일의 검토 항목을 그대로 불러다 씁니다.

────────────────────────────────────────────────────────────────
새 검토 항목 추가하는 법
────────────────────────────────────────────────────────────────
    @check("항목 이름")                       # 하네스 도면에만 적용 (기본)
    @check("항목 이름", types=("special",))   # 특주 도면용 / ("manhour",) 공수 도면용 / 여러 종류도 가능
    def check_xxx(ctx: ReviewContext) -> CheckResult:
        page, rect = ctx.region("coordinates.py 에 저장한 이름")
        ...
        return CheckResult("ok", "한 줄 요약", details=[...], overlays=[...], table=...)

  - 도면 종류(DRAWING_TYPES: 하네스 / 특주 / 공수)마다 그 종류로 등록된 항목만 실행됩니다.
  - 위에서부터 등록된 순서대로 실행됩니다.
  - 앞 항목의 결과는 ctx.results["항목 이름"] 으로 꺼내 쓸 수 있습니다.
    (예: part list 품목 목록 → ctx.results[PART_LIST].data)
  - status: "ok"(통과) / "warn"(확인 필요) / "fail"(실패)
  - overlays: 화면에서 도면 위에 표시할 사각형 또는 번호 검사용 벡터선
  - table   : 화면 아래쪽 표에 보여줄 내용 (행을 누르면 도면에서 그 위치 강조)
  - 함수 안에서 예외가 나도 프로그램은 멈추지 않고 그 항목만 "fail" 로 표시됩니다.
"""

from __future__ import annotations

import argparse
import glob
import os
import sys
import traceback
from dataclasses import dataclass, field
from typing import Any, Callable

import pymupdf

import apppaths
import digikey
import excel_pdf
import partsdb
from coordio import load_coordinates
from assembly import PartRef, adjacent_pairs, check_pair, groups_from_pairs, union_rect
from numberbox import CANDIDATES, find_number_boxes, norm_no
from partlist import PartListNotFound, _coverage, _merge, find_part_list, save_debug_image, vector_segments
from regions import RegionNotFound, box_above

# 기준 좌표 (coordinates.py — 좌표 수집기로 다시 찍으면 다음 검토부터 반영)
COORDINATES: dict = {}
_coord_mtime = None


def reload_coordinates() -> dict:
    global _coord_mtime
    path = apppaths.find_file("coordinates.py")
    try:
        mtime = os.path.getmtime(path)
    except OSError:
        mtime = None
    if mtime != _coord_mtime:
        COORDINATES.clear()
        COORDINATES.update(load_coordinates(path))
        _coord_mtime = mtime
    return COORDINATES


reload_coordinates()


# =====================================================================
# 결과 형식
# =====================================================================
@dataclass
class Overlay:
    """도면 위에 표시할 사각형/벡터선. 좌표는 PyMuPDF 원본 페이지 좌표(pt)."""
    page: int                      # 0부터 시작하는 페이지 번호
    rect: pymupdf.Rect
    color: str = "#e03131"
    width: int = 2
    label: str = ""
    kind: str = "rect"             # rect / vector_line / candidate_line / candidate_gap / candidate_target


@dataclass
class TableData:
    columns: list[str]
    rows: list[list[str]]
    row_overlays: list[Overlay | None] = field(default_factory=list)   # rows 와 같은 순서


@dataclass
class CheckResult:
    status: str                    # "ok" | "warn" | "fail"
    summary: str
    details: list[str] = field(default_factory=list)
    overlays: list[Overlay] = field(default_factory=list)
    table: TableData | None = None
    data: Any = None               # 다음 검토 항목에서 쓸 원본 데이터
    name: str = ""                 # check() 가 채움


STATUS_TEXT = {"ok": "통과", "warn": "확인 필요", "fail": "실패"}


# =====================================================================
# 검토 상황(열린 도면 + 앞선 결과)
# =====================================================================
@dataclass
class ReviewContext:
    doc: pymupdf.Document
    pdf_path: str
    results: dict[str, CheckResult] = field(default_factory=dict)

    def page(self, key: str) -> pymupdf.Page:
        n = COORDINATES[key]["page"]
        return self.doc[min(n, self.doc.page_count) - 1]

    def region(self, key: str) -> tuple[pymupdf.Page, pymupdf.Rect]:
        """
        coordinates.py 의 영역을 지금 도면에 맞춰 (페이지, Rect)로 돌려준다.
        좌표를 찍은 도면과 용지 크기가 같으면 pt 좌표 그대로, 다르면 비율(norm)로 환산.
        """
        c = COORDINATES[key]
        page = self.page(key)
        r = page.rect * page.derotation_matrix          # 회전 전 원본 페이지 크기
        w, h = abs(r.width), abs(r.height)
        sw, sh = c["page_size"]
        if c["type"] == "point":
            x, y = c["point"] if (abs(w - sw) < 1 and abs(h - sh) < 1) else (c["norm"][0] * w, c["norm"][1] * h)
            return page, pymupdf.Rect(x, y, x, y)
        if abs(w - sw) < 1 and abs(h - sh) < 1:
            return page, pymupdf.Rect(c["rect"])
        nx0, ny0, nx1, ny1 = c["norm"]
        return page, pymupdf.Rect(nx0 * w, ny0 * h, nx1 * w, ny1 * h)


# =====================================================================
# 검토 항목 등록
# =====================================================================
# 도면 종류. 지금까지 만든 검토 항목(part list, 번호 네모, 조립/체결·부품/전선 DB)은 하네스 도면 전용.
DRAWING_TYPES = {"harness": "하네스", "special": "특주", "manhour": "공수"}
DEFAULT_TYPE = "harness"

CHECKS: list[tuple[str, Callable[[ReviewContext], CheckResult], tuple[str, ...]]] = []


def drawing_type_key(value: str | None) -> str:
    """'하네스' / 'harness' / '특주' / 'special' … → 'harness' / 'special' / 'manhour'."""
    v = (value or DEFAULT_TYPE).strip()
    for key, label in DRAWING_TYPES.items():
        if v.lower() == key or v == label:
            return key
    raise ValueError(f"도면 종류는 {', '.join(DRAWING_TYPES.values())} 중 하나입니다: {value!r}")


def check(name: str, types: tuple[str, ...] = ("harness",)):
    def deco(fn):
        CHECKS.append((name, fn, tuple(types)))
        return fn
    return deco


def checks_for(drawing_type: str = DEFAULT_TYPE) -> list[str]:
    key = drawing_type_key(drawing_type)
    return [name for name, _fn, types in CHECKS if key in types]


# ---------------------------------------------------------------------
# 1. Part list 읽기
# ---------------------------------------------------------------------
PART_LIST = "Part list 읽기"
PART_LIST_KEY = "part list"        # coordinates.py 에 저장한 이름


@check(PART_LIST)
def check_part_list(ctx: ReviewContext) -> CheckResult:
    page, header = ctx.region(PART_LIST_KEY)
    try:
        table = find_part_list(page, header)
    except PartListNotFound as e:
        return CheckResult("fail", "part list 표를 찾지 못했습니다.", details=str(e).splitlines(),
                           overlays=[Overlay(page.number, header, "#e03131", 2, "part list 기준 위치")])

    pn = page.number
    overlays = [Overlay(pn, table.rect, "#e03131", 2, f"part list ({table.row_count}행)"),
                Overlay(pn, table.header_rect, "#2f9e44", 2, "")]
    rows = [list(r.values()) for r in table.rows]
    row_overlays = [Overlay(pn, rr, "#f08c00", 3, f"{i}행") for i, rr in enumerate(table.row_rects, 1)]

    details = [
        f"페이지 {pn + 1}, 표 영역 {tuple(round(v, 1) for v in table.rect)} pt",
        f"찾은 방식: {'PDF 선(벡터)' if table.method == 'vector' else '이미지 픽셀(raster)'}",
        f"열: {table.header}",
        f"품목 행 수: {table.row_count} (제목 줄 바로 위 행부터 1, 2, 3 ...)",
    ]
    status, summary = "ok", f"품목 {table.row_count}행을 읽었습니다."
    if table.row_count == 0:
        status, summary = "warn", "제목 줄은 찾았지만 품목 행이 없습니다."
    elif table.method == "raster":
        status = "warn"
        summary += " (선이 이미지라 글자는 읽지 못함 — OCR 필요)"
    elif any(not any(r) for r in rows):
        status = "warn"
        empty = [i for i, r in enumerate(rows, 1) if not any(r)]
        details.append(f"글자가 하나도 없는 행: {empty}")
        summary += f" 빈 행 {len(empty)}개 확인 필요."

    return CheckResult(status, summary, details=details, overlays=overlays,
                       table=TableData(table.header, rows, row_overlays), data=table)


# ---------------------------------------------------------------------
# 1-2. 도면 영역 찾기: designation 표, circuit diagram 네모
# ---------------------------------------------------------------------
REGIONS = "도면 영역 찾기"
DESIGNATION_KEY = "designation"    # coordinates.py 에 저장한 이름 (designation 표의 제목 줄)
BORDER_KEY = "도면 경계선"          # coordinates.py 에 저장한 이름 (위쪽 / 오른쪽 모서리만 사용)
BORDER_SNAP = 6.0                  # 찍은 좌표 근처(pt)에 실제 경계선이 있으면 그 선에 맞춤


@check(REGIONS)
def check_regions(ctx: ReviewContext) -> CheckResult:
    """
    designation    : part list 와 같은 방식 — coordinates.py 'designation'(제목 줄)부터 위로 표 스캔
    circuit diagram: designation 표 윗변 가운데에서 곧장 위로 올라가 처음 만나는 가로선이 밑변인 닫힌 네모
    도면           : 세로는 part list 윗변 ~ 도면 경계선 윗변, 가로는 circuit diagram 네모 오른쪽 변 ~ 도면 경계선 오른쪽 변
                     (번호 네모는 이 영역 안에서 찾는다)
    """
    out = {"designation": None, "circuit_diagram": None, "drawing": None, "border": None}
    overlays, details, problems = [], [], []
    page = ctx.page(PART_LIST_KEY)
    pn = page.number
    des = None
    if DESIGNATION_KEY not in COORDINATES:
        problems.append("coordinates.py 에 'designation' 영역이 없음")
    else:
        dpage, header = ctx.region(DESIGNATION_KEY)
        try:
            des = find_part_list(dpage, header, what="designation")
        except PartListNotFound as e:
            problems.append("designation 표를 찾지 못함")
            details += str(e).splitlines()
            overlays.append(Overlay(pn, header, "#e03131", 2, "designation 기준 위치"))
    if des is None:
        _drawing_area(ctx, page, None, out, overlays, details, problems)
        return CheckResult("warn", " / ".join(problems), details=details, overlays=overlays, data=out)
    out["designation"] = des
    overlays.append(Overlay(pn, des.rect, "#7048e8", 2, f"designation ({des.row_count}행)"))
    details.append(f"designation 표: {tuple(round(v, 1) for v in des.rect)} pt, 행 {des.row_count}개, "
                   f"찾은 방식 {'PDF 선(벡터)' if des.method == 'vector' else '이미지 픽셀(raster)'}")
    details.append(f"  열: {des.header}")

    start = pymupdf.Point((des.rect.x0 + des.rect.x1) / 2, des.rect.y0)
    cd = None
    try:
        box = box_above(page, start)
        cd = box.rect
        out["circuit_diagram"] = cd
        overlays.append(Overlay(pn, cd, "#1098ad", 2, "circuit diagram"))
        details.append(f"circuit diagram: {tuple(round(v, 1) for v in cd)} pt "
                       f"(designation 윗변 가운데 x={start.x:.1f} 에서 위로 올라가 y={box.hit_y:.1f} 선을 만남)")
    except RegionNotFound as e:
        problems.append("circuit diagram 영역을 찾지 못함")
        details.append(f"circuit diagram: {e}")
        overlays.append(Overlay(pn, pymupdf.Rect(start.x - 3, 0, start.x + 3, start.y), "#e03131", 1, "위로 찾은 길"))
    _drawing_area(ctx, page, cd, out, overlays, details, problems)
    if problems:
        return CheckResult("warn", " / ".join(problems), details=details, overlays=overlays, data=out)
    return CheckResult("ok", "designation 표, circuit diagram, 도면 영역을 찾았습니다.",
                       details=details, overlays=overlays, data=out)


def _snap(groups, value, cross_lo, cross_hi):
    """찍은 좌표 근처(BORDER_SNAP)에 있고 [cross_lo, cross_hi] 를 대부분 덮는 실제 선이 있으면 그 위치."""
    best = None
    for pos, ivs in groups:
        if abs(pos - value) <= BORDER_SNAP and _coverage(ivs, cross_lo, cross_hi) >= 0.5:
            if best is None or abs(pos - value) < abs(best - value):
                best = pos
    return best


def _drawing_area(ctx, page, cd, out, overlays, details, problems):
    """도면 영역 = part list 윗변 ~ 도면 경계선 윗변 (세로), circuit diagram 오른쪽 변 ~ 도면 경계선 오른쪽 변 (가로)."""
    pl = ctx.results.get(PART_LIST)
    if not pl or not pl.data:
        problems.append("part list 가 없어 도면 영역을 정하지 못함")
        return
    table = pl.data
    pn = page.number
    bottom = table.rect.y0 - DRAWING_GAP
    if BORDER_KEY in COORDINATES:
        _bp, b = ctx.region(BORDER_KEY)
        H, V = vector_segments(page)
        Hg, Vg = _merge(H), _merge(V)
        left_guess = cd.x1 if cd else table.rect.x0
        top = _snap(Hg, b.y0, left_guess, b.x1)
        right = _snap(Vg, b.x1, b.y0, bottom)
        details.append(f"도면 경계선: 윗변 y={top if top is not None else b.y0:.1f}"
                       f"{'' if top is not None else ' (찍은 좌표 그대로)'}, 오른쪽 변 x={right if right is not None else b.x1:.1f}"
                       f"{'' if right is not None else ' (찍은 좌표 그대로)'} pt")
        top = b.y0 if top is None else top
        right = b.x1 if right is None else right
        out["border"] = pymupdf.Rect(left_guess, top, right, bottom)
    else:
        problems.append("coordinates.py 에 '도면 경계선' 영역이 없음 → 페이지 위쪽·part list 오른쪽 끝을 대신 사용")
        top = (page.rect * page.derotation_matrix).normalize().y0
        right = table.rect.x1
    if cd is not None:
        left = cd.x1
    else:
        left = table.rect.x0
        problems.append("circuit diagram 을 못 찾아 도면 영역 왼쪽은 part list 왼쪽 끝을 사용")
    area = pymupdf.Rect(left, top, right, bottom)
    if area.is_empty or area.width < 5 or area.height < 5:
        problems.append("도면 영역이 비어 있음 (경계선·circuit diagram·part list 위치 확인 필요)")
        return
    out["drawing"] = area
    overlays.append(Overlay(pn, area, "#1971c2", 2, "도면"))
    details.append(f"도면 영역: {tuple(round(v, 1) for v in area)} pt")


# ---------------------------------------------------------------------
# 2. Part list 번호 ↔ 도면 번호 네모 대조
# ---------------------------------------------------------------------
PART_NUMBERS = "Part list 번호 ↔ 도면 번호 네모"
DRAWING_GAP = 1.0      # part list 윗선과 도면 영역 사이 여백 (pt)


def drawing_region(page: pymupdf.Page, table) -> pymupdf.Rect:
    """
    도면 영역 = part list 바로 위 ~ 페이지 맨 위, 가로는 part list 폭.
    (part list 가 위로 쌓이면 도면 영역은 그만큼 자동으로 줄어든다)
    """
    top = (page.rect * page.derotation_matrix).normalize().y0
    return pymupdf.Rect(table.rect.x0, top, table.rect.x1, table.rect.y0 - DRAWING_GAP)


LOOSE_SHOW = 20   # 번호 하나당 사유를 글로 보여줄 위치 수 (그림 표시는 전부)


def _no_column(header: list[str]) -> int:
    for i, h in enumerate(header):
        if norm_no(h).replace(" ", "") in ("NO", "NO.", "번호", "품번", "ITEM"):
            return i
    return 0


@check(PART_NUMBERS)
def check_part_numbers(ctx: ReviewContext) -> CheckResult:
    pl = ctx.results.get(PART_LIST)
    if not pl or not pl.data:
        return CheckResult("fail", "part list를 읽지 못해서 검토할 수 없습니다.")
    table = pl.data
    page = ctx.page(PART_LIST_KEY)
    pn = page.number
    reg = ctx.results.get(REGIONS)
    region = reg.data.get("drawing") if reg and isinstance(reg.data, dict) else None
    region_note = "도면 영역 (도면 영역 찾기 결과)"
    if region is None:                               # 도면 영역을 못 찾으면 예전 방식: part list 위쪽, part list 폭
        region = drawing_region(page, table)
        region_note = "도면 영역 (part list 위쪽 — 도면 영역 찾기 실패로 예전 방식)"
    debug_lines, candidate_debug = [], {}
    boxes, loose = find_number_boxes(page, region, debug_lines=debug_lines, candidate_debug=candidate_debug)

    by_no: dict[str, list] = {}
    for b in boxes:
        by_no.setdefault(b.number, []).append(b)
    loose_by_no: dict[str, list] = {}
    for l in loose:
        loose_by_no.setdefault(l["number"], []).append(l)

    col = _no_column(table.header)
    rows, row_ovs, extra_loose_ovs = [], [], []
    outside_by_no = {}
    pl_numbers, missing, text_only, blank, absent = set(), [], [], [], []
    for i, row in enumerate(table.rows):
        cells = list(row.values())
        raw = cells[col] if col < len(cells) else ""
        no = norm_no(raw)
        desc = " / ".join(c for j, c in enumerate(cells) if j != col and c)[:60]
        if not no:
            blank.append(i + 1)
            rows.append([raw, desc, "-", "번호 칸 비어 있음"])
            row_ovs.append(Overlay(pn, table.row_rects[i], "#e67700", 3, "번호 없음"))
            continue
        pl_numbers.add(no)
        hits = by_no.get(no, [])
        if hits:
            rows.append([raw, desc, str(len(hits)), "있음"])
            row_ovs.append(Overlay(pn, hits[0].rect + (-3, -3, 3, 3), "#2f9e44", 3, f"No.{raw}"))
        elif loose_by_no.get(no):
            text_only.append(raw)
            absent.append(raw)
            found = sorted(loose_by_no[no], key=lambda l: (l["rect"].y0, l["rect"].x0))
            kinds = sorted({l["kind"] for l in found})
            rows.append([raw, desc, "0", f"없음 (숫자 '{no}' {len(found)}곳 있지만 번호 네모 아님: {', '.join(kinds)})"])
            found_ovs = [Overlay(pn, l["rect"] + (-3, -3, 3, 3), "#e03131", 3, f"No.{raw}({k})")
                         for k, l in enumerate(found, 1)]
            # 표 행과 강조 위치는 1:1로 유지한다. 같은 번호의 나머지 위치는 별도로 표시.
            row_ovs.append(found_ovs[0])
            extra_loose_ovs.extend(found_ovs[1:])
        else:
            missing.append(raw)
            absent.append(raw)
            rows.append([raw, desc, "0", "없음"])
            row_ovs.append(Overlay(pn, table.row_rects[i], "#e03131", 3, f"No.{raw} 도면에 없음"))

    # 도면에는 있는데 part list 에 없는 번호
    extra = sorted((n for n in by_no if n not in pl_numbers), key=lambda s: (len(s), s))
    for n in extra:
        rows.append([n, "(part list에 없음)", str(len(by_no[n])), "도면에만 있음"])
        row_ovs.append(Overlay(pn, by_no[n][0].rect + (-3, -3, 3, 3), "#e03131", 3, f"No.{n} part list에 없음"))

    details = [
        region_note,
        f"상세 표에서 번호를 누르면 최초 추출 선분 중 방향별 최대 {CANDIDATES}개가 굵은 파란색으로 표시됩니다 (병합 없음).",
        "자주색 점선은 닫히지 않은 후보에서 선이 부족한 구간입니다 (실제 벡터선 아님).",
        "사유의 위/아래/왼쪽/오른쪽은 화면에 보이는 방향 기준입니다.",
        f"추출된 벡터선 {len(debug_lines)}개 (주황색, 최초 추출, 페이지 전체)",
        f"찾은 번호 네모 {len(boxes)}개 (크기와 상관없이 숫자 하나만 든 네모): "
        f"{', '.join(b.text for b in sorted(boxes, key=lambda b: (b.rect.y0, b.rect.x0))) or '없음'}",
        f"part list 번호 {len(pl_numbers)}개: {', '.join(sorted(pl_numbers, key=lambda s: (len(s), s))) or '없음'}",
    ]
    if missing or text_only:
        details.append(f"도면 네모에 없는 part list 번호: {', '.join(absent)}")
    if text_only:
        details.append(f"  └ 이 중 숫자는 있지만 네모가 없거나, 다른 글자와 같은 칸에 있는 번호: {', '.join(text_only)}")
    # part list 와 맞지 않는 번호마다 자세한 사유
    for raw in absent:
        no = norm_no(raw)
        found = loose_by_no.get(no, [])
        if found:
            details.append(f"[No.{raw} 사유] 도면 영역에서 숫자 '{no}' 글자를 {len(found)}곳 찾았지만, 모두 번호 네모로 인정되지 않음:")
            for k, l in enumerate(sorted(found, key=lambda l: (l["rect"].y0, l["rect"].x0)), 1):
                if k > LOOSE_SHOW:
                    details.append(f"    … 외 {len(found) - LOOSE_SHOW}곳 (그림에는 모두 표시)")
                    break
                details.append(f"    ({k}) [그림의 No.{raw}({k})] 숫자 '{l['text']}' — {l['kind']}")
                for reason in l["reasons"]:
                    details.append(f"        · {reason}")
        else:
            details.append(f"[No.{raw} 사유] 도면 영역 안에 숫자 '{no}' 글자가 하나도 없음")
            outside = [w for w in page.get_text("words")
                       if norm_no(w[4]) == no
                       and pymupdf.Point((w[0] + w[2]) / 2, (w[1] + w[3]) / 2) not in region
                       and pymupdf.Point((w[0] + w[2]) / 2, (w[1] + w[3]) / 2) not in table.rect]
            if outside:
                outside_by_no[no] = [pymupdf.Rect(w[:4]) for w in outside]
                details.append(f"        · 도면 검색 영역 밖(part list 표 제외)에 같은 숫자가 {len(outside)}곳 있음. "
                               "상세 표에서 번호를 누르면 해당 위치를 표시합니다. 검색 영역의 경계를 확인하세요.")
            else:
                details.append("        · 페이지 전체(part list 표 제외)에도 이 숫자 글자가 없음 — 번호 네모가 빠졌거나, "
                               "숫자가 글자가 아닌 선(외곽선)으로 그려졌을 수 있음")
    if extra:
        details.append(f"part list에 없는 도면 번호: {', '.join(extra)}")
    if blank:
        details.append(f"번호 칸이 비어 있는 part list 행: {blank}")
    if not page.get_text("words", clip=region):
        details.append("도면 영역에서 글자를 하나도 읽지 못했습니다. 글자가 선으로 그려진(외곽선화된) 도면일 수 있습니다.")

    problems = []
    if missing or text_only:
        problems.append(f"도면에 없음 {', '.join(absent)}")
    if extra:
        problems.append(f"part list에 없음 {', '.join(extra)}")
    if problems:
        status, summary = "fail", "번호 불일치 — " + " / ".join(problems)
    elif blank:
        status, summary = "warn", f"번호는 모두 맞지만 번호 칸이 빈 행이 {len(blank)}개 있습니다."
    else:
        status, summary = "ok", f"part list 번호 {len(pl_numbers)}개와 도면 번호 네모가 모두 일치합니다."

    overlays = [Overlay(pn, region, "#1971c2", 2, "도면 영역")]
    overlays += [Overlay(pn, pymupdf.Rect(*line), "#ff8800", 1, kind="vector_line") for line in debug_lines]
    overlays += [Overlay(pn, b.rect + (-1.5, -1.5, 1.5, 1.5),
                         "#2f9e44" if b.number in pl_numbers else "#e03131", 2, "") for b in boxes]
    overlays += [o for o, r in zip(row_ovs, rows) if r[3] != "있음"]
    overlays += extra_loose_ovs
    return CheckResult(status, summary, details=details, overlays=overlays,
                       table=TableData(["No.", "품목", "도면 네모 수", "결과"], rows, row_ovs),
                       data={"region": region, "boxes": boxes, "page": pn,
                             "candidate_debug": candidate_debug, "outside_by_no": outside_by_no})


def number_row_selection(result: CheckResult, indices: list[int]) -> tuple[list[Overlay], list[str]]:
    """선택 번호의 후보선과 좌표 대신 읽기 쉬운 사유를 반환. 인식 계산을 다시 하지 않는다."""
    if not result.table or not isinstance(result.data, dict):
        return [], []
    table = result.table
    page = result.data.get("page", 0)
    debug = result.data.get("candidate_debug", {})
    outside_by_no = result.data.get("outside_by_no", {})
    focus, blue, gaps, details = [], [], [], []
    seen_numbers, seen_lines = set(), set()

    def add_line(dst, coords, color, width, kind):
        key = (kind, *coords)
        if key not in seen_lines:
            seen_lines.add(key)
            dst.append(Overlay(page, pymupdf.Rect(*coords), color, width, kind=kind))

    for i in sorted(set(indices)):
        if not 0 <= i < len(table.rows):
            continue
        raw, _, _, outcome = table.rows[i]
        no = norm_no(raw)
        if no in seen_numbers:
            continue
        seen_numbers.add(no)
        primary = table.row_overlays[i] if i < len(table.row_overlays) else None
        details.append(f"[No.{raw or '(빈 칸)'}] {outcome}")
        traces = sorted(debug.get(no, []), key=lambda t: (t["rect"].y0, t["rect"].x0)) if no else []
        if traces:
            for k, trace in enumerate(traces, 1):
                label = f"No.{raw}({k})"
                # 숫자 위치 표시는 빨간 박스 표시 옵션과 독립적이다.
                focus.append(Overlay(page, trace["rect"] + (-3, -3, 3, 3),
                                     "#7048e8", 2, label, kind="candidate_target"))
                dirs = trace["directions"]
                counts = " / ".join(f"{name} {len(groups)}개"
                                    for name, groups in zip(trace["side_names"], dirs))
                details.append(f"  {label}: {trace['kind']}")
                details.append(f"    후보: {counts} (방향별 최대 {CANDIDATES}개)")
                details.extend(f"    · {reason}" for reason in trace["reasons"])
                for direction, groups in enumerate(dirs):
                    for pos, intervals in groups:
                        for a, b in intervals:
                            coords = (a, pos, b, pos) if direction < 2 else (pos, a, pos, b)
                            add_line(blue, coords, "#0066ff", 4, "candidate_line")
                for coords in trace["gaps"]:
                    add_line(gaps, coords, "#c026d3", 3, "candidate_gap")
        elif no and outside_by_no.get(no):
            outside = outside_by_no[no]
            for k, rect in enumerate(outside, 1):
                focus.append(Overlay(page, rect + (-3, -3, 3, 3), "#7048e8", 2,
                                     f"No.{raw} 영역 밖({k})", kind="candidate_target"))
            details.append(f"도면 검색 영역 밖에서 같은 숫자 {len(outside)}곳 발견. 영역 밖이라 후보를 탐색하지 않음.")
            details.append("강조된 숫자와 도면 검색 영역의 경계를 확인하세요.")
        else:
            if primary is not None:
                focus.append(primary)
            if not no:
                details.append("Part list의 번호 칸이 비어 있어 후보를 탐색하지 않음.")
            else:
                details.append("도면 검색 영역에 숫자 글자가 없어 후보를 탐색하지 못함.")
                details.append("번호가 누락됐거나 텍스트가 아닌 도형/이미지로 저장됐는지 확인하세요.")
        details.append("")
    if blue:
        details.append("굵은 파란색: 주황색 원본 선분 중 실제 박스 판정 후보로 선택한 선분.")
        details.append("선분을 합치거나 좌표를 이동하지 않습니다. 숫자 하나당 방향별 최대 6개입니다.")
    if gaps:
        details.append("자주색 점선: 가장 닫힌 모양에 가까운 후보에서 연결이 부족한 빈 구간.")
    if details:
        details.append("위/아래/왼쪽/오른쪽은 현재 화면 기준입니다.")
    return focus + blue + gaps, details


# ---------------------------------------------------------------------
# 3. 붙어 있는 번호 네모(조립 부품) 체결 사양 확인
# ---------------------------------------------------------------------
ASSEMBLY = "부품 조립/체결 사양"


def _spec_column(header: list[str]) -> int | None:
    for i, h in enumerate(header):
        if "SPEC" in h.upper() or "사양" in h or "규격" in h:
            return i
    return None


@check(ASSEMBLY)
def check_assembly(ctx: ReviewContext) -> CheckResult:
    pl, nb = ctx.results.get(PART_LIST), ctx.results.get(PART_NUMBERS)
    if not pl or not pl.data or not nb or not nb.data:
        return CheckResult("fail", "part list / 번호 네모를 읽지 못해서 검토할 수 없습니다.")
    table = pl.data
    boxes = nb.data["boxes"]
    pn = ctx.page(PART_LIST_KEY).number

    dk = digikey.client()
    pdb = partsdb.db()
    pdb.load()                                          # 엑셀이 바뀌었으면 다시 읽음

    # 번호 → Specification
    no_col, spec_col = _no_column(table.header), _spec_column(table.header)
    spec_by_no = {}
    for row in table.rows:
        cells = list(row.values())
        no = norm_no(cells[no_col]) if no_col < len(cells) else ""
        if no:
            spec_by_no[no] = cells[spec_col] if spec_col is not None and spec_col < len(cells) else " ".join(cells)

    pairs = adjacent_pairs(boxes)
    groups = groups_from_pairs(len(boxes), pairs)
    group_of = {i: gi for gi, g in enumerate(groups, 1) for i in g}
    if not groups:
        return CheckResult("ok", "서로 붙어 있는 번호 네모가 없습니다 (조립 묶음 없음).")

    # 묶음에 들어 있는 부품만: 내장 부품 DB에서 먼저 찾고, 없으면 Digi-Key 에서 조회
    refs, dk_error = [], ""
    for i, b in enumerate(boxes):
        spec = spec_by_no.get(b.number, "")
        ref = PartRef(b.number, spec, None)
        if i in group_of and spec:
            ref.db = pdb.find(spec)
            if not ref.db:
                ref.wire = pdb.find_wire(spec)          # 'UL1007 AWG22' 같은 전선 표기
        if ref.db or ref.wire or i not in group_of or not spec:
            pass
        elif dk.configured and not dk_error:
            try:
                ref.part = dk.find_part(spec)
            except digikey.DigiKeyError as e:
                dk_error = ref.error = str(e)
        elif dk_error:
            ref.error = "이전 조회 오류로 건너뜀"
        else:
            ref.error = "내장 DB에 없고 Digi-Key API 키 없음"
        refs.append(ref)

    rows, row_ovs, overlays = [], [], []
    counts = {"ok": 0, "ng": 0, "unknown": 0}
    label = {"ok": "체결 가능", "ng": "체결 불가", "unknown": "판정 불가"}
    color = {"ok": "#2f9e44", "ng": "#e03131", "unknown": "#e67700"}
    group_status = {}
    for i, j in sorted(pairs, key=lambda p: (group_of[p[0]], p)):
        a, b = refs[i], refs[j]
        if a.no not in spec_by_no or b.no not in spec_by_no:
            st, why = "unknown", ["part list에 없는 번호라 사양을 알 수 없음"]
        else:
            st, why = check_pair(a, b)
        counts[st] += 1
        g = group_of[i]
        prev = group_status.get(g, "ok")
        group_status[g] = "ng" if "ng" in (prev, st) else ("unknown" if "unknown" in (prev, st) else "ok")
        rows.append([f"묶음 {g}", a.label, b.label, label[st], " / ".join(why)])
        row_ovs.append(Overlay(pn, union_rect([boxes[i].rect, boxes[j].rect]) + (-3, -3, 3, 3),
                               color[st], 3, f"{label[st]}"))

    for g, members in enumerate(groups, 1):
        r = union_rect([boxes[i].rect for i in members]) + (-4, -4, 4, 4)
        overlays.append(Overlay(pn, r, color[group_status.get(g, "ok")], 2, f"묶음 {g}"))

    not_found = sorted({r.no for i, r in enumerate(refs) if i in group_of and r.part is None and r.db is None and r.wire is None and not r.error},
                       key=lambda s: (len(s), s))
    in_db = [r for i, r in enumerate(refs) if i in group_of and r.db]
    in_wire = [r for i, r in enumerate(refs) if i in group_of and r.wire]
    need_dk = [r for i, r in enumerate(refs) if i in group_of and not r.db and not r.wire and r.spec]
    details = [
        f"붙어 있는 네모 묶음 {len(groups)}개, 맞닿은 부품 쌍 {len(pairs)}개",
        f"체결 가능 {counts['ok']} / 체결 불가 {counts['ng']} / 판정 불가 {counts['unknown']}",
    ]
    if pdb.error:
        details.append(pdb.error)
    else:
        details.append(f"내장 부품 DB({os.path.basename(pdb.path)}, 부품 {len(pdb.parts)}개·전선 {sum(len(v) for v in pdb.wires.values())}개)에서 "
                       f"찾은 부품 {len(in_db)}개, 전선 {len(in_wire)}개, 없어서 Digi-Key 로 넘긴 부품 {len(need_dk)}개")
    if need_dk and not dk.configured and counts["unknown"]:
        details.append("내장 DB에 없는 부품은 Digi-Key API 키가 없어 조회하지 않았습니다. "
                       "DIGIKEY_CLIENT_ID / DIGIKEY_CLIENT_SECRET 환경 변수를 설정하세요 (digikey.py 설명 참고).")
    if dk_error:
        details.append(f"Digi-Key 조회 오류: {dk_error}")
    if spec_col is None:
        details.append("part list에서 Specification 열을 찾지 못해 행 전체 글자로 부품을 검색했습니다.")
    if not_found:
        details.append(f"내장 DB·Digi-Key에서 찾지 못한 번호: {', '.join(not_found)} (국내/사내 코드일 수 있음 → 엑셀에 추가하면 판정됨)")
    for gi, g in enumerate(groups, 1):
        details.append(f"묶음 {gi}: " + " + ".join(refs[i].label for i in g))
    for i, r in enumerate(refs):
        if i in group_of and r.db:
            details.append(f"  No.{r.no}: [내장 DB] {r.db.label} — {r.db.summary}")
        elif i in group_of and r.wire:
            details.append(f"  No.{r.no}: [내장 전선 DB] {r.wire.label} — {r.wire.summary}")
        elif i in group_of and r.part:
            p = r.part
            details.append(f"  No.{r.no}: {p.manufacturer} {p.mpn} — {p.category} — {p.description}  {p.url}")

    if counts["ng"]:
        status, summary = "fail", f"체결 불가 {counts['ng']}쌍이 있습니다."
    elif need_dk and not dk.configured and counts["unknown"]:
        status, summary = "warn", f"조립 묶음 {len(groups)}개 — 내장 DB에 없는 부품이 있고 Digi-Key API 키가 없어 일부 확인 못 함"
    elif dk_error:
        status, summary = "warn", "Digi-Key 조회 오류로 사양 확인을 마치지 못했습니다."
    elif counts["unknown"]:
        status, summary = "warn", f"판정 불가 {counts['unknown']}쌍 — 직접 확인 필요"
    else:
        status, summary = "ok", f"조립 묶음 {len(groups)}개, 부품 {counts['ok']}쌍 모두 체결 가능합니다."

    return CheckResult(status, summary, details=details, overlays=overlays,
                       table=TableData(["묶음", "부품 A", "부품 B", "판정", "사유"], rows, row_ovs),
                       data={"groups": groups, "pairs": pairs, "refs": refs})


# ---------------------------------------------------------------------
# 다음 검토 항목은 여기 아래에 @check(...) 로 추가
# ---------------------------------------------------------------------


# =====================================================================
# 실행
# =====================================================================
def run_review(doc: pymupdf.Document, pdf_path: str = "", drawing_type: str = DEFAULT_TYPE) -> list[CheckResult]:
    key = drawing_type_key(drawing_type)
    reload_coordinates()
    ctx = ReviewContext(doc, pdf_path)
    out = []
    for name, fn, types in CHECKS:
        if key not in types:
            continue
        try:
            res = fn(ctx)
        except Exception as e:   # 한 항목이 실패해도 나머지는 계속
            res = CheckResult("fail", f"오류: {e}", details=traceback.format_exc().splitlines())
        res.name = name
        ctx.results[name] = res
        out.append(res)
    if not out:
        res = CheckResult("warn", f"{DRAWING_TYPES[key]} 도면에는 아직 등록된 검토 항목이 없습니다.",
                          details=["지금까지 만든 검토 항목(part list 읽기, 번호 네모 대조, 조립/체결·부품/전선 DB)은 하네스 도면 전용입니다.",
                                   f"{DRAWING_TYPES[key]} 도면 검토 항목은 review.py 에 @check(..., types=(\"{key}\",)) 로 추가하면 여기에 나타납니다."])
        res.name = "검토 항목 없음"
        out.append(res)
    return out


def reference_overlays(doc: pymupdf.Document, drawing_type: str = DEFAULT_TYPE) -> list[Overlay]:
    """coordinates.py 에 저장된 기준 영역 전부 (화면에서 회색 점선으로 표시). 기준 좌표는 하네스 도면용."""
    if drawing_type_key(drawing_type) != "harness":
        return []
    reload_coordinates()
    ctx = ReviewContext(doc, "")
    out = []
    for key in COORDINATES:
        try:
            page, rect = ctx.region(key)
        except Exception:
            continue
        out.append(Overlay(page.number, rect, "#868e96", 1, key))
    return out


def _print(results, pdf_path, debug, dtype=DEFAULT_TYPE, doc=None):
    print(f"\n=== {os.path.basename(pdf_path)} ({DRAWING_TYPES[dtype]} 도면) ===")
    for r in results:
        print(f"\n[{STATUS_TEXT[r.status]}] {r.name}: {r.summary}")
        for d in r.details:
            print(f"    {d}")
        if r.table:
            for i, row in enumerate(r.table.rows, 1):
                print(f"    {i:>3}. " + " | ".join(f"{c}={v}" for c, v in zip(r.table.columns, row)))
    pl = next((r for r in results if r.name == PART_LIST and r.data), None)
    if debug and pl and doc is not None:
        out = os.path.splitext(pdf_path)[0] + "_partlist.png"
        page = ReviewContext(doc, pdf_path).page(PART_LIST_KEY)
        save_debug_image(page, pl.data, out)
        print(f"\n  확인용 그림 저장: {out}")


def main():
    ap = argparse.ArgumentParser(description="도면 PDF 검토 (글자 출력)")
    ap.add_argument("path", help="PDF 파일, PDF 가 든 엑셀, 또는 그런 파일이 들어 있는 폴더")
    ap.add_argument("--debug", action="store_true", help="part list 확인용 PNG 저장")
    ap.add_argument("--type", default=DRAWING_TYPES[DEFAULT_TYPE],
                    help="도면 종류: " + " / ".join(DRAWING_TYPES.values()) + f" (기본 {DRAWING_TYPES[DEFAULT_TYPE]})")
    args = ap.parse_args()
    try:
        dtype = drawing_type_key(args.type)
    except ValueError as e:
        sys.exit(str(e))

    if os.path.isdir(args.path):
        files = sorted(f for f in glob.glob(os.path.join(args.path, "*"))
                       if (f.lower().endswith(".pdf") or excel_pdf.is_excel(f))
                       and not os.path.basename(f).startswith("~$"))      # 엑셀이 열려 있을 때 생기는 잠금 파일 제외
    else:
        files = [args.path]
    if not files:
        sys.exit("PDF 파일이 없습니다.")
    for f in files:
        if excel_pdf.is_excel(f):
            try:
                items = excel_pdf.extract_pdfs(f)
            except Exception as e:                       # noqa: BLE001
                print(f"\n=== {os.path.basename(f)} === 엑셀을 읽지 못함: {e}")
                continue
            if not items:
                print(f"\n=== {os.path.basename(f)} === PDF 개체 없음")
            for it in items:
                where = f" › {it.sheet}" if it.sheet else ""
                name = f"{os.path.basename(f)}{where} › {it.name}"
                pdf_path = os.path.join(os.path.dirname(f), os.path.splitext(it.name)[0] + ".pdf")
                with pymupdf.open(stream=it.data, filetype="pdf") as doc:
                    results = run_review(doc, pdf_path, dtype)
                    _print(results, name, args.debug, dtype, doc)
            continue
        with pymupdf.open(f) as doc:
            results = run_review(doc, f, dtype)
            _print(results, f, args.debug, dtype, doc)

if __name__ == "__main__":
    main()
