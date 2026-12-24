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
  - overlays: 화면에서 도면 위에 표시할 사각형
  - table   : 화면 아래쪽 표에 보여줄 내용 (행을 누르면 도면에서 그 위치 강조)
  - 함수 안에서 예외가 나도 프로그램은 멈추지 않고 그 항목만 "fail" 로 표시됩니다.
"""

from __future__ import annotations

import argparse
import glob
import os
import sys
import traceback
import unicodedata
from dataclasses import dataclass, field
from typing import Any, Callable

import pymupdf

import apppaths
import digikey
import excel_pdf
import partsdb
from coordio import load_coordinates
from assembly import PartRef, adjacent_pairs, check_pair, groups_from_pairs, union_rect
from numberbox import find_number_boxes, norm_no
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
    """도면 위에 표시할 사각형. 좌표는 PyMuPDF 원본 페이지 좌표(pt)."""
    page: int                      # 0부터 시작하는 페이지 번호
    rect: pymupdf.Rect
    color: str = "#e03131"
    width: int = 2
    label: str = ""


@dataclass
class TableData:
    columns: list[str]
    rows: list[list[str]]
    row_overlays: list[Overlay | None] = field(default_factory=list)   # rows 와 같은 순서
    row_details: list[list[str]] = field(default_factory=list)        # 선택한 행의 전체 판정 근거 (선택 사항)
    row_extra_overlays: list[list[Overlay]] = field(default_factory=list)  # 행 선택 시 함께 강조할 Part List 행들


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
    boxes, loose = find_number_boxes(page, region)

    by_no: dict[str, list] = {}
    for b in boxes:
        by_no.setdefault(b.number, []).append(b)
    loose_by_no: dict[str, list] = {}
    for l in loose:
        loose_by_no.setdefault(l["number"], []).append(l)

    col = _no_column(table.header)
    rows, row_ovs = [], []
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
            for k, l in enumerate(found, 1):
                row_ovs.append(Overlay(pn, l["rect"] + (-3, -3, 3, 3), "#e03131", 3, f"No.{raw}({k})"))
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
        f"{region_note}: {tuple(round(v, 1) for v in region)} pt",
        f"찾은 번호 네모 {len(boxes)}개 (크기와 상관없이 숫자 하나만 든 네모): "
        f"{', '.join(b.text for b in sorted(boxes, key=lambda b: (b.rect.y0, b.rect.x0))) or '없음'}",
        f"part list 번호 {len(pl_numbers)}개: {', '.join(sorted(pl_numbers, key=lambda s: (len(s), s))) or '없음'}",
    ]
    if missing or text_only:
        details.append(f"도면 네모에 없는 part list 번호: {', '.join(absent)}")
    if text_only:
        details.append(f"  └ 이 중 숫자는 있지만 네모가 없거나, 다른 글자와 같은 칸에 있는 번호: {', '.join(text_only)}")
    # part list 와 맞지 않는 번호마다 자세한 사유
    hs = sorted(b.text_rect.height for b in boxes)
    box_h = hs[len(hs) // 2] if hs else None
    for raw in absent:
        no = norm_no(raw)
        found = loose_by_no.get(no, [])
        if found:
            details.append(f"[No.{raw} 사유] 도면 영역에서 숫자 '{no}' 글자를 {len(found)}곳 찾았지만, 모두 번호 네모로 인정되지 않음:")
            for k, l in enumerate(sorted(found, key=lambda l: (l["rect"].y0, l["rect"].x0)), 1):
                if k > LOOSE_SHOW:
                    details.append(f"    … 외 {len(found) - LOOSE_SHOW}곳 (그림에는 모두 표시)")
                    break
                details.append(f"    ({k}) [그림의 No.{raw}({k})] '{l['text']}' 위치 {tuple(round(v, 1) for v in l['rect'])} pt — {l['kind']}")
                for reason in l["reasons"]:
                    details.append(f"        · {reason}")
                details.append(f"        · 글자 칸 높이 {l['rect'].height:.1f}pt" + (
                    f" (찾은 번호 네모 숫자들은 보통 {box_h:.1f}pt)" if box_h else ""))
        else:
            details.append(f"[No.{raw} 사유] 도면 영역 안에 숫자 '{no}' 글자가 하나도 없음")
            outside = [w for w in page.get_text("words")
                       if norm_no(w[4]) == no
                       and pymupdf.Point((w[0] + w[2]) / 2, (w[1] + w[3]) / 2) not in region
                       and pymupdf.Point((w[0] + w[2]) / 2, (w[1] + w[3]) / 2) not in table.rect]
            if outside:
                locs = ", ".join(str(tuple(round(v, 1) for v in w[:4])) for w in outside[:LOOSE_SHOW])
                more = f" 외 {len(outside) - LOOSE_SHOW}곳" if len(outside) > LOOSE_SHOW else ""
                details.append(f"        · 도면 영역 밖(part list 표 제외)에는 같은 숫자가 {len(outside)}곳 있음: {locs}{more} "
                               "— 번호 네모가 도면 영역 밖에 있거나, 도면 영역이 잘못 잡혔을 수 있음")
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
    overlays += [Overlay(pn, b.rect + (-1.5, -1.5, 1.5, 1.5),
                         "#2f9e44" if b.number in pl_numbers else "#e03131", 2, "") for b in boxes]
    overlays += [o for o, r in zip(row_ovs, rows) if r[3] != "있음"]
    return CheckResult(status, summary, details=details, overlays=overlays,
                       table=TableData(["No.", "품목", "도면 네모 수", "결과"], rows, row_ovs),
                       data={"region": region, "boxes": boxes})


# ---------------------------------------------------------------------
# 3. 붙어 있는 번호 네모(조립 부품) 체결 사양 확인
# ---------------------------------------------------------------------
ASSEMBLY = "부품 조립/체결 사양"


def _spec_column(header: list[str]) -> int | None:
    for i, h in enumerate(header):
        if "SPEC" in h.upper() or "사양" in h or "규격" in h:
            return i
    return None


def _assembly_part_name(ref: PartRef) -> str:
    """표시용 품번만 반환한다. 도면 번호는 내부 매핑/오류 진단에 계속 사용한다."""
    if ref.db:
        return str(ref.db.part_number)
    if ref.wire:
        return str(ref.wire.label)
    if ref.part:
        return str(ref.part.mpn)
    return str(ref.spec or "품번 미확인").strip() or "품번 미확인"


def _assembly_column_name(index: int) -> str:
    """0부터 A, B, ..., Z, AA, AB ..."""
    result = ""
    n = index + 1
    while n:
        n, digit = divmod(n - 1, 26)
        result = chr(ord("A") + digit) + result
    return result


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
    spec_by_no, maker_by_no, type_by_no = {}, {}, {}
    maker_col = next((i for i, name in enumerate(table.header) if name.strip().upper() in ("MAKER", "MANUFACTURER", "제조사")), None)
    type_col = next((i for i, name in enumerate(table.header) if name.strip().upper() in ("TYPE", "종류")), None)
    # 같은 품번이 여러 번호에 있어도 실제 No.와 대응하는 표 행만 강조한다.
    partlist_rows = []
    partlist_rects = getattr(table, "row_rects", ())
    for row_index, row in enumerate(table.rows):
        cells = list(row.values())
        no = norm_no(cells[no_col]) if no_col < len(cells) else ""
        if no:
            if row_index < len(partlist_rects) and partlist_rects[row_index] is not None:
                partlist_rows.append((no, partlist_rects[row_index]))
            spec_by_no[no] = cells[spec_col] if spec_col is not None and spec_col < len(cells) else " ".join(cells)
            maker_by_no[no] = cells[maker_col] if maker_col is not None and maker_col < len(cells) else ""
            type_by_no[no] = cells[type_col] if type_col is not None and type_col < len(cells) else ""

    pairs = adjacent_pairs(boxes)
    groups = groups_from_pairs(len(boxes), pairs)
    group_of = {i: gi for gi, g in enumerate(groups, 1) for i in g}
    if not groups:
        if pdb.schema == "etch_v2" or pdb.error:
            return CheckResult("warn", "조립 묶음 없음 — 체결 검도 미실행", details=[pdb.error or "맞닿은 번호 네모가 없으므로 부품 호환을 판정하지 않았습니다."])
        return CheckResult("ok", "서로 붙어 있는 번호 네모가 없습니다 (조립 묶음 없음).")

    # 묶음에 들어 있는 부품만: 내장 부품 DB에서 먼저 찾고, 없으면 Digi-Key 에서 조회
    refs, dk_error = [], ""
    for i, b in enumerate(boxes):
        spec = spec_by_no.get(b.number, "")
        ref = PartRef(b.number, spec, None, maker=maker_by_no.get(b.number, ""), part_type=type_by_no.get(b.number, ""))
        if i in group_of and spec:
            ref.db = pdb.find(spec, ref.maker)
            if not ref.db:
                if getattr(pdb, "etch", None) is not None:
                    state, reason = pdb.lookup_issue(spec, ref.maker)
                    if state != "미등록 / 확인 필요":
                        ref.error = reason
                    else:
                        ref.wire = pdb.find_wire(spec, ref.part_type)
                else:
                    ref.wire = pdb.find_wire(spec, ref.part_type)
        if ref.db or ref.wire or i not in group_of or not spec:
            pass
        elif pdb.schema == "etch_v2" or pdb.error:
            ref.error = (pdb.error or ref.error or (pdb.lookup_issue(spec, ref.maker)[1]
                         if getattr(pdb, "etch", None) is not None else "정확한 품번·제조사 확인 필요"))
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

    rows, row_ovs, overlays, row_details, row_extra_overlays = [], [], [], [], []
    counts = {"ok": 0, "ng": 0, "unknown": 0}
    group_counts = {"ok": 0, "ng": 0, "unknown": 0}
    label = {"ok": "기구호환 OK", "ng": "체결 불가", "unknown": "확인 필요"}
    color = {"ok": "#2f9e44", "ng": "#e03131", "unknown": "#e67700"}
    severity = {"ok": 0, "unknown": 1, "ng": 2}

    # 도면 묶음은 기존 그대로 유지한다. 묶음 내부의 인접 관계 및
    # 검증된 제조사 지정 접속 관계를 확인한다 (전이 호환 추정 금지).
    pair_results = {g: [] for g in range(1, len(groups) + 1)}
    from assembly_catalog_graph import select_pairs, hmn_topology
    evaluated_pairs = select_pairs(getattr(pdb, "etch", None), refs, groups, pairs)
    for i, j in sorted(evaluated_pairs, key=lambda p: (group_of[p[0]], p)):
        a, b = refs[i], refs[j]
        if a.no not in spec_by_no or b.no not in spec_by_no:
            st, why = "unknown", ["part list에 없는 번호라 사양을 알 수 없음"]
        else:
            st, why = check_pair(a, b)
        counts[st] += 1
        pair_results[group_of[i]].append((i, j, st, why))

    max_parts = max(map(len, groups))
    columns = ["묶음"] + [f"부품 {_assembly_column_name(i)}" for i in range(max_parts)] + ["판정", "사유"]
    for g, members in enumerate(groups, 1):
        checks = pair_results[g]
        st = max((x[2] for x in checks), key=severity.get, default="unknown")
        topology = hmn_topology(getattr(pdb, "etch", None), refs, members)
        if topology:
            st = max((st, topology[1]), key=severity.get)
        group_counts[st] += 1
        names = [_assembly_part_name(refs[i]) for i in members]
        slots = {i: _assembly_column_name(k) for k, i in enumerate(members)}
        group_details = [f"묶음 {g} — {len(members)}개 부품 / {len(checks)}개 체결 쌍",
                         f"묶음 판정: {label[st]}", "", "부품 목록"]
        for i, name in zip(members, names):
            ref = refs[i]
            info = (ref.db.summary if ref.db else ref.wire.summary if ref.wire else
                    f"{ref.part.manufacturer} — {ref.part.description}" if ref.part else
                    ref.error or "DB 등록/품번 확인 필요")
            group_details.append(f"부품 {slots[i]}: {name} — {info}")
        group_details.extend(["", "제조사 지정 관계 및 인접 부품 판정 근거"])
        short_reasons = []
        for i, j, pair_st, why in checks:
            title = f"{slots[i]} ↔ {slots[j]}: {_assembly_part_name(refs[i])} ↔ {_assembly_part_name(refs[j])} — {label[pair_st]}"
            group_details.append(title)
            group_details.extend(f"  - {reason}" for reason in why)
            short_reasons.append(f"{slots[i]}↔{slots[j]} {label[pair_st]}: " + " / ".join(why))
        if topology:
            group_details.extend(["", "모듈 슬롯 확인", topology[2]])
            short_reasons.append(topology[2])
        rows.append([f"묶음 {g}"] + names + [""] * (max_parts - len(names))
                    + [label[st], " | ".join(short_reasons)])
        row_details.append(group_details)
        rect = union_rect([boxes[i].rect for i in members]) + (-4, -4, 4, 4)
        overlays.append(Overlay(pn, rect, color[st], 2, f"묶음 {g}"))
        row_ovs.append(Overlay(pn, rect, color[st], 3, f"묶음 {g}: {label[st]}"))
        member_numbers = {refs[i].no for i in members}
        row_extra_overlays.append([
            Overlay(pn, rr, "#f08c00", 2)
            for no, rr in partlist_rows if no in member_numbers
        ])

    not_found = sorted({r.no for i, r in enumerate(refs) if i in group_of and r.part is None and r.db is None and r.wire is None},
                       key=lambda s: (len(s), s))
    in_db = [r for i, r in enumerate(refs) if i in group_of and r.db]
    in_wire = [r for i, r in enumerate(refs) if i in group_of and r.wire]
    need_dk = [r for i, r in enumerate(refs) if i in group_of and not r.db and not r.wire and r.spec]
    details = [
        f"붙어 있는 네모 묶음 {len(groups)}개, 도면 인접 쌍 {len(pairs)}개, 실제 평가 관계 {len(evaluated_pairs)}개",
        f"묶음 판정: 체결 가능 {group_counts['ok']} / 체결 불가 {group_counts['ng']} / 확인 필요 {group_counts['unknown']}",
        f"쌍별 판정: 체결 가능 {counts['ok']} / 체결 불가 {counts['ng']} / 확인 필요 {counts['unknown']}",
        "묶음 행을 선택하면 도면의 묶음과 Part List의 해당 No. 행들을 주황색으로 강조하고 판정 근거를 표시합니다.",
    ]
    if pdb.error:
        details.append(pdb.error)
    else:
        details.append(f"내장 부품 DB({os.path.basename(pdb.path)}, {pdb.schema}, 부품 {len(pdb.parts)}개·전선 {sum(len(v) for v in pdb.wires.values())}개)에서 "
                       f"찾은 부품 {len(in_db)}개, 전선 참고 {len(in_wire)}개, 미등록 {len(need_dk)}개")
    if pdb.schema == "etch_v2":
        if getattr(pdb, "etch", None) is not None:
            details.append("활성 DB: " + pdb.dataset_summary)
            details.append("활성 DB 파일: " + pdb.path)
        details.append("Etch DB: 검증된 제조사 조합은 해당 기구 접속부에 한해 OK; 금지는 NG; 누락 조건은 확인 필요. 전선/압착, 전기 부하, 핀맵과 사내 승인은 별도 검토입니다.")
    elif need_dk and not dk.configured and counts["unknown"]:
        details.append("내장 DB에 없는 부품은 Digi-Key API 키가 없어 조회하지 않았습니다. "
                       "DIGIKEY_CLIENT_ID / DIGIKEY_CLIENT_SECRET 환경 변수를 설정하세요 (digikey.py 설명 참고).")
    if dk_error:
        details.append(f"Digi-Key 조회 오류: {dk_error}")
    if spec_col is None:
        details.append("part list에서 Specification 열을 찾지 못해 행 전체 글자로 부품을 검색했습니다.")
    if not_found:
        details.append(f"내장 DB·Digi-Key에서 찾지 못한 번호: {', '.join(not_found)} (국내/사내 코드일 수 있음 → 엑셀에 추가하면 판정됨)")
    for group_detail in row_details:
        details.extend(["", *group_detail])

    if group_counts["ng"]:
        status, summary = "fail", f"체결 불가 묶음 {group_counts['ng']}개 (불가 {counts['ng']}쌍)"
    elif pdb.schema != "etch_v2" and need_dk and not dk.configured and counts["unknown"]:
        status, summary = "warn", f"조립 묶음 {len(groups)}개 — 내장 DB에 없는 부품이 있고 Digi-Key API 키가 없어 일부 확인 못 함"
    elif dk_error:
        status, summary = "warn", "Digi-Key 조회 오류로 사양 확인을 마치지 못했습니다."
    elif group_counts["unknown"]:
        status, summary = "warn", f"확인 필요 묶음 {group_counts['unknown']}개 ({counts['unknown']}쌍) — 직접 확인 필요"
    else:
        status, summary = "ok", f"조립 묶음 {len(groups)}개, 평가한 접속부 {counts['ok']}쌍 기구호환 OK (전기/공정 별도)."

    return CheckResult(status, summary, details=details, overlays=overlays,
                       table=TableData(columns, rows, row_ovs, row_details, row_extra_overlays),
                       data={"groups": groups, "pairs": pairs, "refs": refs, "pair_results": pair_results, "evaluated_pairs": evaluated_pairs})


# DB 품번 검색 화면에서만 제외할 품목. TYPE 전체를 정규화해 비교하고
# 품번에 CABLE 글자가 있다는 이유로 커넥터/글랜드까지 제외하지 않는다.
_DB_SKIP_TYPES = {
    "NAMEPLATE", "IDENTIFICATIONPLATE", "명판", "네임플레이트",
    "LABEL", "IDENTIFICATIONLABEL", "WIRELABEL", "CABLELABEL", "라벨", "레이블",
    "TAG", "NAMETAG", "CABLETAG", "WIRETAG", "태그",
    "CABLE", "WIRE", "LANCABLE", "RFCABLE", "COAXCABLE", "COAXIALCABLE",
    "POWERCABLE", "SIGNALCABLE", "CONTROLCABLE", "SHIELDEDCABLE",
    "FLATCABLE", "RIBBONCABLE", "ETHERNETCABLE", "OPTICALCABLE",
    "FIBEROPTICCABLE", "MULTICORECABLE", "SINGLECORECABLE",
    "GROUNDWIRE", "LEADWIRE", "케이블", "전선", "동축케이블",
    "전원케이블", "신호케이블", "통신케이블", "접지선",
    "SHRINKTUBE", "SHRINKTUBING", "SHRINKAGETUBE",
    "HEATSHRINKTUBE", "HEATSHRINKTUBING", "HEATSHRINKABLETUBE",
    "HEATSHRINKABLETUBING", "HEATSHRINK", "HEATSHRINKSLEEVE",
    "THERMALSHRINKTUBE", "수축튜브", "수축튜빙", "열수축튜브", "열수축튜빙",
    "NUMBERING", "NUMBERINGTUBE", "NUMBERINGTUBING", "NUMBERINGLABEL",
    "NUMBERINGMARKER", "NUMBERINGTAG", "MARKINGTUBE", "MARKERTUBE",
    "MARKER", "WIREMARKER", "CABLEMARKER", "WIRENUMBERING", "CABLENUMBERING",
    "넘버링", "넘버링튜브", "넘버링라벨", "넘버링태그", "넘버링마커",
    "번호표", "번호튜브", "마킹튜브", "마커튜브",
    "CABLETIE", "TIEWRAP", "WIRETIE", "케이블타이", "타이랩",
}


def _catalog_skip_reason(kind, maker):
    """Return exclusion reason for the DB listing only (not assembly checks)."""
    maker_text = unicodedata.normalize("NFKC", str(maker or "")).strip()
    # Plain blank or dash-only manufacturer cells (including PDF dash variants).
    if not maker_text or all(c.isspace() or c in "-‐‑‒–—―−" for c in maker_text):
        return "MAKER 공란"
    kind_key = "".join(c for c in unicodedata.normalize("NFKC", str(kind or "")).upper() if c.isalnum())
    if kind_key in _DB_SKIP_TYPES:
        return "TYPE 제외"
    return ""


@check("부품 DB 품번·사양 확인")
def check_catalog_parts(ctx: ReviewContext) -> CheckResult:
    """Part List 중 지정 TYPE 및 제조사 공란을 제외한 부품을 조회한다."""
    pdb = partsdb.db()
    pdb.load()
    if pdb.error:
        return CheckResult("warn", "부품 DB 읽기 실패", details=[pdb.error])
    if pdb.schema != "etch_v2":
        return CheckResult("warn", "구 DB 사용 중 — Etch DB v2 품목 검토 미실행",
                           details=["활성 DB 파일: " + pdb.path])
    pl = ctx.results.get(PART_LIST)
    if not pl or not pl.data:
        return CheckResult("warn", "Part List를 읽지 못해 DB 품목 확인 불가")
    table = pl.data
    spec_col = _spec_column(table.header)
    if spec_col is None:
        return CheckResult("warn", "Specification 열을 찾지 못했습니다.")
    no_col = _no_column(table.header)
    maker_col = next((i for i, name in enumerate(table.header)
                      if name.strip().upper() in ("MAKER", "MANUFACTURER", "제조사")), None)
    type_col = next((i for i, name in enumerate(table.header)
                     if name.strip().upper() in ("TYPE", "종류")), None)
    if maker_col is None:
        return CheckResult("warn", "MAKER 열을 찾지 못해 부품 DB 검색을 실행하지 않았습니다.",
                           details=["제조사 공란 제외 조건을 확인할 수 없습니다. Part List 읽기 결과는 유지합니다."])
    rows, overlays, row_details = [], [], []
    page = ctx.page(PART_LIST_KEY).number
    found, complete, candidates, wires, unresolved, conflicts = 0, 0, 0, 0, 0, 0
    excluded = {"TYPE 제외": 0, "MAKER 공란": 0}
    for index, row in enumerate(table.rows):
        cells = list(row.values())
        get = lambda i: str(cells[i] or "") if i is not None and i < len(cells) else ""
        code, maker, kind, no = get(spec_col), get(maker_col), get(type_col), get(no_col)
        if not any(v.strip() for v in (no, kind, code, maker)):
            continue
        skip = _catalog_skip_reason(kind, maker)
        if skip:
            excluded[skip] += 1
            continue
        part = pdb.find(code, maker)
        prefix = [f"도면 No.{no}: {code} / {maker}", "활성 DB: " + pdb.dataset_summary, ""]
        if part:
            found += 1
            conflict = pdb.etch.check_thread_annotation(part, code)
            state = "표기 충돌" if conflict else pdb.etch.part_status(part)
            reason = (conflict + " / " if conflict else "") + part.summary
            if conflict or part.get("research_state_v4") == "CONFLICT_REVIEW":
                conflicts += 1
            if state == "등록 / 필수 사양 확인":
                complete += 1
            detail = prefix + ([conflict] if conflict else []) + pdb.etch.part_details(part)
        else:
            state, reason = pdb.lookup_issue(code, maker)
            # A known unverified candidate or manufacturer mismatch must not
            # be hidden by a legacy wire-reference lookup.
            wire = pdb.find_wire(code, kind) if code and state == "미등록 / 확인 필요" else None
            if wire:
                wires += 1
                state, reason = "전선 참고", wire.summary
            elif state == "조사 후보 / 사양 미확인":
                candidates += 1
            else:
                unresolved += 1
            detail = prefix + [state, reason]
        rows.append([no, kind, code, maker, state, reason])
        row_details.append(detail)
        color = "#2f9e44" if state == "등록 / 필수 사양 확인" else "#e67700"
        overlays.append(Overlay(page, table.row_rects[index], color, 1, state)
                        if index < len(table.row_rects) else None)
    status = "ok" if rows and complete == len(rows) else "warn"
    excluded_count = sum(excluded.values())
    summary = (f"DB 등록 {found}/{len(rows)}행 · 필수 사양 확인 {complete} · 사양/표기 충돌 {conflicts} · 조사 후보 {candidates} · 전선 참고 {wires} · 기타 미확인 {unresolved}"
               if rows else "DB 검색 대상 없음")
    summary += f" · 검색 제외 {excluded_count}행"
    return CheckResult(status, summary,
                       details=["활성 DB: " + pdb.dataset_summary, "활성 DB 파일: " + pdb.path,
                                f"검색 제외 {excluded_count}행 (TYPE {excluded['TYPE 제외']}행 / MAKER 공란 {excluded['MAKER 공란']}행). Part List 원본 및 조립 검토는 유지합니다.",
                                "명판·라벨, 케이블·전선, 수축튜브, 넘버링 및 케이블타이 등 지정 TYPE과 제조사 공란/하이픈은 DB 검색 대상에서 제외합니다.",
                                "품목 등록 및 필수 사양 확인은 최종 체결/전기적 합격 판정이나 사내 승인이 아닙니다.",
                                "조사 후보는 검도 DB에 미등록된 품목입니다. 임의 승인하지 않습니다.",
                                "상세 표에서 품목을 선택하면 제조사 원문 사양값·출처·상충 근거를 확인할 수 있습니다."],
                       table=TableData(["No.", "TYPE", "SPECIFICATION", "MAKER", "상태", "사양/근거"], rows, overlays, row_details))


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
