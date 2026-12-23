"""
조립 / 체결 사양 확인
---------------------
도면에서 서로 붙어 있는 번호 네모들 = 함께 조립되는 부품들.
맞닿은 네모 두 개(부품 A, B)마다 part list Specification 으로 Digi-Key 에서 부품을 찾아
조립/체결될 수 있는 사양인지 판정한다.

판정 순서
  0. 내장 부품 DB (data/harness_parts_db.xlsx, partsdb.py) — 인터넷 없이 판정.
     두 부품이 모두 DB에 있으면 조합표/규칙으로 판정하고, 한쪽이 전선·케이블이면 적용 전선 범위/글랜드 고정 범위로 판정.
     전선이 'UL1007 AWG22', 'ILSAN UL1283 8AWG' 처럼 형식으로 적혀 있으면 Wires 시트에서 도체 단면적·완성 외경을 찾아 쓴다 (R16).
  1. DB에 없으면 아래 Digi-Key 규칙.

Digi-Key 판정 규칙 (근거가 확실한 것만 NG)
  OK  - Digi-Key 의 체결/연관 부품 목록(MatingProducts, AssociatedProducts, ForUseWithProducts)에 상대 품번이 있음
  OK  - 같은 제조사 + 같은 시리즈 (참고 수준 근거)
  OK/NG - 전선 규격: 단자·커넥터의 적용 전선 범위(Wire Gauge, AWG 또는 mm²) 안에 상대 전선 규격이 들어가는지
          (전선 규격은 Specification 의 '1.5 SQ', '1.5mm2' 표기 또는 Digi-Key 케이블 사양의 AWG)
  NG  - 피치(Pitch)가 서로 다름 (둘 다 값이 있을 때, 0.05 mm 초과 차이)
  NG  - 핀 수(Number of Positions)가 서로 다름 (둘 다 값이 있을 때)
  판정 불가 - Digi-Key 에서 찾지 못한 부품(국내/사내 코드 등), 또는 적용할 근거가 없음
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass

import pymupdf

import partsdb
from digikey import DkPart, norm_code
from partsdb import DbPart

ADJ_GAP = 2.0          # 이 거리(pt) 이내로 붙어 있는 네모는 맞닿은 것으로 본다
WIRE_TOL = 0.10        # 전선 규격 비교 여유 (10%) — AWG ↔ sq 환산 오차 흡수
PITCH_TOL = 0.05       # 피치 비교 여유 (mm)


# =====================================================================
# 붙어 있는 네모 묶기
# =====================================================================
def adjacent_pairs(boxes) -> list[tuple[int, int]]:
    """서로 맞닿은 네모 쌍 (인덱스)."""
    pairs = []
    for i in range(len(boxes)):
        ri = boxes[i].rect + (-ADJ_GAP, -ADJ_GAP, ADJ_GAP, ADJ_GAP)
        for j in range(i + 1, len(boxes)):
            if ri.intersects(boxes[j].rect):
                pairs.append((i, j))
    return pairs


def groups_from_pairs(n: int, pairs) -> list[list[int]]:
    """맞닿은 쌍으로 이어진 묶음 (2개 이상인 것만)."""
    parent = list(range(n))

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    for a, b in pairs:
        parent[find(a)] = find(b)
    g: dict[int, list[int]] = {}
    for i in range(n):
        g.setdefault(find(i), []).append(i)
    return [sorted(v) for v in g.values() if len(v) >= 2]


def union_rect(rects) -> pymupdf.Rect:
    r = pymupdf.Rect(rects[0])
    for x in rects[1:]:
        r |= x
    return r


# =====================================================================
# 사양 값 읽기
# =====================================================================
def awg_to_sq(awg: float) -> float:
    d = 0.127 * 92 ** ((36 - awg) / 39)      # mm
    return math.pi / 4 * d * d               # mm²


_SQ = re.compile(r"(\d+(?:\.\d+)?)\s*(?:SQ|MM2|MM²|㎟)", re.IGNORECASE)
_NUM = r"(\d+(?:\.\d+)?)"


def _find_param(part: DkPart, *names) -> str:
    for k, v in part.params.items():
        if any(n.lower() in k.lower() for n in names) and v and v != "-":
            return v
    return ""


def wire_range(part: DkPart | None) -> tuple[float, float] | None:
    """단자/커넥터의 적용 전선 범위 (mm²). 'Wire Gauge': '22-26 AWG', '0.5-1.5 mm²', '22 AWG' ..."""
    if not part or is_cable(part, ""):
        return None
    v = _find_param(part, "Wire Gauge", "Wire Size")
    if not v:
        return None
    nums = [float(x) for x in re.findall(_NUM, v)]
    if not nums:
        return None
    if "AWG" in v.upper():
        sqs = [awg_to_sq(n) for n in nums[:2]]
    elif "MM" in v.upper() or "㎟" in v:
        sqs = nums[:2]
    else:
        return None
    return min(sqs), max(sqs)


def is_cable(part: DkPart | None, spec: str) -> bool:
    text = " ".join((part.categories if part else [])) + " " + (spec or "")
    return bool(re.search(r"\bCABLE|\bWIRE\b|케이블|전선", text, re.IGNORECASE)) and \
        not re.search(r"wire to board|connector", " ".join(part.categories if part else []), re.IGNORECASE)


def wire_size(part: DkPart | None, spec: str) -> tuple[float, str] | None:
    """전선/케이블의 규격 (mm², 근거 설명)."""
    m = _SQ.search(spec or "")
    if m:
        return float(m.group(1)), f"Specification '{m.group(0)}'"
    w = partsdb.db().find_wire(spec)                       # 'UL1007 AWG22' → 내장 전선 DB
    if w:
        conf = str(w.row.get("confidence") or "")[:1]
        return w.mm2, f"내장 전선 DB {w.label}" + (f", 신뢰도 {conf}" if conf else "") + (f", {w.note}" if w.note else "")
    pw = partsdb.parse_wire(spec)                          # 형식 없이 'AWG22' 만 적힌 경우
    if pw and (part is None or is_cable(part, spec)) and re.search(r"AWG|전선|케이블|WIRE|CABLE", spec or "", re.IGNORECASE):
        mm2 = partsdb.awg_to_mm2(pw["awg"])
        if mm2:
            return mm2, f"Specification '{pw['awg']} AWG' 환산"
    if part and is_cable(part, spec):
        v = _find_param(part, "Wire Gauge", "Conductor Size")
        n = re.search(_NUM + r"\s*AWG", v, re.IGNORECASE)
        if n:
            return awg_to_sq(float(n.group(1))), f"Digi-Key {v}"
    return None


def pitch_mm(part: DkPart | None) -> float | None:
    if not part:
        return None
    v = _find_param(part, "Pitch")
    m = re.search(_NUM + r"\s*mm", v, re.IGNORECASE)
    return float(m.group(1)) if m else None


def positions(part: DkPart | None) -> int | None:
    if not part:
        return None
    v = _find_param(part, "Number of Positions")
    m = re.match(r"\s*(\d+)", v)
    return int(m.group(1)) if m else None


# =====================================================================
# 두 부품 판정
# =====================================================================
@dataclass
class PartRef:
    no: str
    spec: str
    part: DkPart | None
    error: str = ""            # Digi-Key 조회 오류
    db: DbPart | None = None   # 내장 부품 DB(data/harness_parts_db.xlsx)에서 찾은 부품
    wire: partsdb.Wire | None = None   # 내장 전선 DB(Wires 시트)에서 찾은 전선
    maker: str = ""                  # Part List MAKER
    part_type: str = ""              # Part List TYPE (전선과 핀의 AWG 주석 구분)

    @property
    def label(self) -> str:
        if self.db:
            return f"No.{self.no} {self.db.part_number}"
        if self.wire:
            return f"No.{self.no} {self.wire.label}"
        return f"No.{self.no} {self.part.mpn if self.part else self.spec[:30]}"


def check_pair_offline(a: PartRef, b: PartRef) -> tuple[str, list[str]] | None:
    """내장 부품 DB로 판정. 판정 근거가 없으면 None (→ Digi-Key 규칙으로 넘어감)."""
    d = partsdb.db()
    d.load()
    if d.error:
        return "unknown", [d.error]
    if d.etch is not None:
        from etch_db import wire_inputs
        rejected = d.etch.exclusions(a.db, b.db, a.spec, b.spec, a.maker, b.maker)
        if rejected:
            return rejected
        if a.db and b.db:
            return d.check_pair(a.db, b.db)
        for x, y in ((a, b), (b, a)):
            if x.db is None:
                continue
            values = wire_inputs(y.spec, y.part_type)
            if values is None:
                continue
            if x.db.kind == "글랜드":
                od = values["cable_od"]
                if od is not None:
                    return d.etch.check_cable_od(x.db, od)
                return "unknown", ["글랜드는 실제 케이블 완성 외경이 필요합니다. AWG·도체 단면적·개별 피복 외경과 다릅니다."]
            if any(values[k] is not None for k in ("awg", "sq", "insulation")):
                result = d.etch.check_wire(x.db, awg=values["awg"], sq=values["sq"],
                                           insulation=values["insulation"], source=y.spec)
                if result:
                    return result
        return "unknown", ["Etch DB에 정확한 품번 또는 판정 근거 없음. Digi-Key 자동 추정/같은 시리즈 OK 사용 안 함."]
    if a.db and b.db:
        return d.check_pair(a.db, b.db)
    for x, y in ((a, b), (b, a)):
        if not x.db or y.db:
            continue
        size = wire_size(y.part, y.spec)                 # 상대가 전선/케이블 (예: '1.5 SQ')
        if size:
            r = d.check_wire(x.db, size[0], size[1])
            if r:
                return r
        od = partsdb.cable_od(y.spec)                    # 상대가 케이블 외경 표기 (예: 'Ø12')
        if not od and y.wire and y.wire.od:              # 없으면 내장 전선 DB의 완성 외경
            od = (y.wire.od, f"내장 전선 DB {y.wire.label} 완성 외경")
        if od:
            r = d.check_cable_od(x.db, od[0], od[1])
            if r:
                return r
        elif y.wire and y.wire.od_range:                 # 맞는 제품이 여럿이면 외경 범위로
            lo, hi = y.wire.od_range
            r = d.check_cable_od(x.db, lo, f"내장 전선 DB {y.wire.label} 맞는 제품들의 외경", hi)
            if r:
                return r
    return None


def check_pair(a: PartRef, b: PartRef) -> tuple[str, list[str]]:
    """반환: ('ok' | 'ng' | 'unknown', [사유, ...])"""
    offline = check_pair_offline(a, b)                    # 0. 내장 부품 DB 먼저
    if offline:
        return offline
    verdicts, reasons = [], []
    pa, pb = a.part, b.part

    # 1. Digi-Key 체결/연관 부품 목록
    if pa and pb and ((pa.mates & pb.codes) or (pb.mates & pa.codes)):
        verdicts.append("ok")
        reasons.append("Digi-Key 체결/연관 부품 목록에 있음")

    # 2. 같은 제조사 + 같은 시리즈
    if pa and pb and pa.series and pa.series == pb.series and pa.manufacturer == pb.manufacturer:
        verdicts.append("ok")
        reasons.append(f"같은 시리즈 ({pa.manufacturer} {pa.series})")

    # 3. 전선 규격 ↔ 적용 전선 범위
    for x, y in ((a, b), (b, a)):
        rng = wire_range(x.part)
        size = wire_size(y.part, y.spec)
        if rng and size:
            lo, hi = rng
            sq, src = size
            txt = f"전선 {sq:.2f} sq ({src}) / {x.part.mpn} 적용 범위 {lo:.2f}~{hi:.2f} sq"
            if lo * (1 - WIRE_TOL) <= sq <= hi * (1 + WIRE_TOL):
                verdicts.append("ok")
                reasons.append(txt + " → 범위 안")
            else:
                verdicts.append("ng")
                reasons.append(txt + " → 범위 밖")

    # 4. 피치
    p1, p2 = pitch_mm(pa), pitch_mm(pb)
    if p1 and p2 and abs(p1 - p2) > PITCH_TOL:
        verdicts.append("ng")
        reasons.append(f"피치가 다름 ({p1} mm ↔ {p2} mm)")

    # 5. 핀 수
    n1, n2 = positions(pa), positions(pb)
    if n1 and n2 and n1 != n2:
        verdicts.append("ng")
        reasons.append(f"핀 수가 다름 ({n1} ↔ {n2})")

    if "ng" in verdicts:
        return "ng", reasons
    if verdicts:
        return "ok", reasons
    errs = [f"{r.label}: {r.error}" for r in (a, b) if r.error]
    missing = [r.label for r in (a, b) if r.part is None and r.db is None and r.wire is None and not r.error]
    for x, y in ((a, b), (b, a)):
        if y.wire and x.db and x.db.kind == "글랜드" and not y.wire.od and not y.wire.od_range:
            reasons.append(f"{y.label}: 내장 전선 DB로 외경을 정할 수 없음 ({y.wire.note or '다심 케이블'}) → "
                           f"카탈로그 품번이나 'Ø7.5' 같은 외경을 Specification에 적으면 판정됨 [R09]")
        elif y.wire and x.db:
            reasons.append(f"{x.label}: 전선 적용 범위 또는 케이블 고정 범위 값이 DB에 없음")
    if errs:
        reasons.append("조회 오류 — " + " / ".join(errs))
    if missing:
        reasons.append("내장 DB·Digi-Key 모두에서 찾지 못함 (국내/사내 코드일 수 있음): " + ", ".join(missing))
    if not errs and not missing and not reasons:
        reasons.append("판정 근거 없음 (체결 목록·시리즈·전선/피치/핀 수 정보가 없거나 맞지 않음)")
    return "unknown", reasons


__all__ = ["PartRef", "adjacent_pairs", "groups_from_pairs", "union_rect", "check_pair", "check_pair_offline", "norm_code"]
