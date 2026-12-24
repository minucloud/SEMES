"""
내장 부품 데이터베이스 (오프라인)
--------------------------------
data/harness_parts_db.xlsx 를 읽어서, 인터넷 없이 부품 조립/체결 가능 여부를 판정한다.
(커넥터 하우징·후드, 인서트, 컨택트(핀), 케이블 글랜드 — HARTING Han 계열 중심)

  - 엑셀이 원본입니다. 부품을 추가하거나 고치려면 엑셀 시트에 행을 넣고 저장하면 됩니다.
    (프로그램을 다시 켜거나 F5 로 다시 검토하면 바뀐 내용이 반영됩니다.)
  - 다른 위치의 엑셀을 쓰려면 환경 변수 HARNESS_PARTS_DB 에 파일 경로를 넣으세요.
  - Etch DB v2: 02_품목마스터, 04~08 사양, 09_호환관계, 19_원문매핑, 22_Molex품번대조.
  - 아래 구 DB 규칙은 legacy 스키마에서만 사용한다.
  - 구 DB 읽는 시트: Inserts, Connectors, Contacts, Hoods_Housings, Glands, Others, Size_Map, Compat_Pairs, Wires
    (1행 = 열 이름(영문), 2행 = 한글 설명, 3행부터 데이터)

판정 순서 (두 부품 A, B)
  1. Compat_Pairs 시트에 (A, B) 또는 (B, A) 행이 있으면 그 판정(OK / NG / 확인 필요)을 쓴다.
     → 사내에서 확인한 조합은 이 시트에 행을 추가하면 그대로 반영된다.
  2. 없으면 부품 종류에 맞는 규칙(Rules 시트 R01~R13)으로 비교한다.
       인서트+인서트 : 같은 극 배열(mate_key) + 성별 반대
       인서트+후드/하우징 : 크기(size) — Size_Map 의 '들어가는 인서트 크기'
       인서트+컨택트 : 컨택트 계열(contact_series) + 성별 같음
       후드+하우징 : 크기 + 계열군 + 잠금 방식(단일/이중 레버)
       후드/하우징+글랜드 : 입구 나사(M20, M25, Pg16 …)
       컨택트/인서트+전선 : 적용 전선 범위(mm²)
       글랜드+케이블 : 케이블 외경 고정 범위(mm)

전선 (Wires 시트, 규칙 R16)
  Specification 의 일산 카탈로그 품번('A2404C-026044'), 또는 'UL1007 AWG22', 'ILSAN UL2464 24AWG 4C',
  'KDC UL1015 18AWG' 같은 표기에서 제조사·형식(UL Style)·굵기(AWG)·심수를 읽어 Wires 행을 찾는다 (find_wire).
  찾은 전선의 도체 단면적(mm²)은 컨택트 적용 범위(R04)에, 완성 외경(mm)은 글랜드 고정 범위(R09)에 쓴다.
  제조사 행이 없으면 같은 형식·굵기의 'UL 규격 공통' 행을 쓴다.
"""

from __future__ import annotations

import math
import os
import re
from dataclasses import dataclass, field, replace

import apppaths

DEFAULT_PATH = apppaths.find_file(os.path.join("data", "harness_parts_db.xlsx"))   # exe 로 실행하면 exe 옆 data 폴더
SHEETS = {"Inserts": "인서트", "Connectors": "커넥터", "Contacts": "컨택트", "Hoods_Housings": None, "Glands": "글랜드", "Others": None}
WIRE_TOL = 0.10            # 전선 규격 비교 여유 (10%)

B_GROUP = {"Han B": "B", "Han M": "B", "Han EMC/B": "B", "Han B HMC": "B",
           "Han A": "A", "Han EMC/A": "A", "Han HPR": "HPR", "Han-Compact": "Compact"}


class PartsDbError(Exception):
    pass


@dataclass
class Wire:
    """Wires 시트의 전선 한 줄 (형식 + 굵기)."""
    wire_id: str
    manufacturer: str
    style: str
    awg: str
    mm2: float                 # 도체 단면적 (판정에 사용)
    od: float | None           # 완성 외경 (mm, 다심 케이블은 대개 비어 있음)
    row: dict = field(default_factory=dict)
    note: str = ""             # 찾은 방식 설명 (예: 'KDC 행이 없어 UL 규격 공통값')
    od_range: tuple[float, float] | None = None   # 같은 표기에 맞는 제품이 여럿일 때 외경 범위
    cores: str = ""            # '4C', '2P' …

    @property
    def label(self) -> str:
        return self.wire_id

    @property
    def summary(self) -> str:
        r = self.row
        bits = [f"도체 {self.mm2:g} mm²"]
        if self.cores and self.cores != "1C":
            bits.insert(0, self.cores)
        if self.od:
            bits.append(f"외경 {self.od:g} mm")
        elif self.od_range:
            bits.append(f"외경 {self.od_range[0]:g}~{self.od_range[1]:g} mm")
        if r.get("rated_voltage_V"):
            bits.append(f"{r.get('rated_voltage_V')} V")
        if r.get("temp_C"):
            bits.append(f"{r.get('temp_C')} ℃")
        conf = str(r.get("confidence") or "")[:1]
        if conf:
            bits.append(f"신뢰도 {conf}")
        return ", ".join(bits) + (f" ({self.note})" if self.note else "")


# 전선 표기 읽기
_MAKERS = [("ILSAN", r"ILSAN|일산|ISCABLE"), ("KDC", r"\bKDC\b|케이디씨|광도")]
_STYLE = re.compile(r"(?:\bUL|\bAWM|STYLE)\s*[-#.]?\s*(\d{4,5})(?!\d)", re.IGNORECASE)
_AWG = re.compile(r"(?:AWG\s*#?\s*([1-4]/0|\d{1,2})(?![\d/])|(?<![\d/.])([1-4]/0|\d{1,2})\s*(?:AWG|GA\b))", re.IGNORECASE)


_CORES = re.compile(r"(?<![\d.])(\d{1,2})\s*(C|CORE|CORES|심|P|PAIR|PR|쌍)(?![A-Z0-9])", re.IGNORECASE)
_TYPES = re.compile(r"(?<![A-Z0-9])(MTW|STO/TC|STO|SVT|SJT|TFR-CVV|VCT)(?![A-Z0-9])", re.IGNORECASE)


def parse_wire(spec: str) -> dict | None:
    """Specification 에서 전선 표기를 읽는다. 반환: {maker, style, awg} (없는 값은 None). AWG 가 없으면 None."""
    text = str(spec or "")
    m = _AWG.search(text)
    if m:
        awg = (m.group(1) or m.group(2)).upper()
    else:
        q = re.search(r"(?<![\d.])(\d+(?:\.\d+)?)\s*(?:SQ|MM2|MM²|㎟)", text, re.IGNORECASE)   # 'TFR-CVV 2.5SQ 4C'
        if not q:
            return None
        awg = f"{float(q.group(1)):g}SQ"
    st = _STYLE.search(text)
    maker = next((name for name, pat in _MAKERS if re.search(pat, text, re.IGNORECASE)), None)
    c = _CORES.search(text)
    cores = None
    if c:
        cores = str(int(c.group(1))) + ("P" if c.group(2).upper() in ("P", "PAIR", "PR", "쌍") else "C")
    style = f"UL{st.group(1)}" if st else None
    if not style:
        t = _TYPES.search(text)
        style = t.group(1).upper() if t else None
    return {"maker": maker, "style": style, "awg": awg, "cores": cores}


def awg_to_mm2(awg: str) -> float | None:
    """AWG → mm² (공식 환산). '1/0' ~ '4/0' 지원."""
    a = str(awg).strip()
    if "/" in a:
        n = -(int(a.split("/")[0]) - 1)       # 1/0 → 0, 2/0 → -1 …
    else:
        try:
            n = int(a)
        except ValueError:
            return None
    d = 0.127 * 92 ** ((36 - n) / 39)
    return math.pi / 4 * d * d


def norm_code(s: str) -> str:
    """조회 키: 공백 제거 + 대문자 (digikey.norm_code 와 같은 방식, '*' 표시 제거)"""
    return re.sub(r"\s+", "", str(s or "")).upper().replace("*", "")


@dataclass
class DbPart:
    pn: str                 # 조회 키 (pn_norm)
    part_number: str        # 표기 품번
    sheet: str
    kind: str               # 인서트 / 컨택트 / 후드 / 하우징 / 글랜드 / 기타
    row: dict = field(default_factory=dict)

    def get(self, key, default=None):
        v = self.row.get(key)
        return default if v in (None, "") else v

    @property
    def manufacturer(self) -> str:
        return self.get("manufacturer", "")

    @property
    def series(self) -> str:
        return self.get("series", "")

    @property
    def label(self) -> str:
        return f"{self.manufacturer} {self.part_number}".strip()

    @property
    def summary(self) -> str:
        r, bits = self.row, [self.kind, self.series]
        if r.get("_etch_v2"):
            bits.extend(f"{label}={r[k]}" for k, label in (
                ("positions", "극수"), ("pitch_mm", "피치 mm"), ("contact_gender", "접점"),
                ("shell_size", "셸 크기"), ("contact_size", "접점 크기 코드"),
                ("contact_size_mm", "접점 mm"), ("keying", "키"), ("module_capacity", "모듈 수"),
                ("wire_awg_set", "AWG"), ("wire_min_mm2", "최소 mm²"), ("wire_max_mm2", "최대 mm²"),
                ("insulation_min_mm", "최소 피복 OD mm"), ("insulation_max_mm", "최대 피복 OD mm"),
                ("thread", "나사"), ("thread_nominal", "나사 호칭"), ("rear_thread", "후면 나사"),
                ("rear_thread_gender", "후면 나사 암수"), ("clamp_min_mm", "최소 케이블 OD mm"), ("clamp_max_mm", "최대 케이블 OD mm"),
                ("conductor_mm2", "실제 도체 mm²"), ("cable_od_mm", "완성 외경 mm"),
                ("catalog_current_A", "카탈로그 전류 A"), ("catalog_voltage_V", "카탈로그 전압 V"),
                ("temp_max_C", "온도 상한 ℃"), ("plating", "도금"), ("evidence_status", "근거"),
                ("catalog_current_conditions", "전류 조건"), ("catalog_awg_conditions", "AWG 참고 조건"),
                ("manufacturer_mating_note", "제조사 상대품 표기"),
                ("engineering_approval", "사내 승인"), ("catalog_url", "제조사 자료"),
                ("application_catalog_url", "적용 카탈로그"), ("mandatory_missing", "미확인 사양"),
                ("remarks", "주의")) if r.get(k) not in (None, ""))
            if r.get("_conflicting_fields"):
                bits.append("상충 사양(판정값 미선택)=" + ", ".join(r["_conflicting_fields"]))
            if r.get("_unverified_fields"):
                bits.append("정확한 근거 미확인=" + ", ".join(r["_unverified_fields"]))
            if "_exact_field_count" in r:
                bits.append(f"확인된 사양 필드 {r['_exact_field_count']}개")
            return ", ".join(str(v) for v in bits if v)
        for k in ("name", "size", "gender", "contact_series", "thread", "locking_system", "description"):
            if r.get(k):
                bits.append(f"{k}={r[k]}")
        if r.get("confidence"):
            bits.append(f"신뢰도 {str(r['confidence'])[:1]}")
        return ", ".join(str(b) for b in bits if b)


def _kind(sheet: str, row: dict) -> str:
    if sheet == "Hoods_Housings":
        return "후드" if row.get("type") == "후드" else "하우징"
    if sheet == "Others" and "쐐기" in str(row.get("type") or ""):
        return "쐐기"
    return SHEETS.get(sheet) or "기타"


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


class PartsDb:
    def __init__(self, path: str | None = None):
        self.path = path or os.environ.get("HARNESS_PARTS_DB") or DEFAULT_PATH
        self.parts: dict[str, DbPart] = {}
        self.pairs: dict[tuple[str, str], tuple[str, str, str]] = {}
        self.size_accept: dict[str, set[str]] = {}
        self.wires: dict[tuple[str, str, str], list[Wire]] = {}   # (제조사, 형식, AWG) → 전선들
        self.wire_parts: dict[str, Wire] = {}                      # 카탈로그 품번(pn_norm) → 전선
        self._wire_patterns: list[tuple[str, re.Pattern]] = []
        self.error = ""
        self._mtime = None
        self._patterns: list[tuple[str, re.Pattern]] = []
        self.schema = "legacy"
        self.etch = None
        self._legacy_reference = None

    def _clear(self):
        self.parts, self.pairs, self.size_accept = {}, {}, {}
        self.wires, self.wire_parts = {}, {}
        self._patterns, self._wire_patterns = [], []
        self.etch = None
        self.schema = "unknown"
        self._mtime = None

    # ---------------- 읽기 ----------------
    @property
    def available(self) -> bool:
        self.load()
        return bool(self.parts)

    def load(self, force=False):
        try:
            mtime = os.path.getmtime(self.path)
        except OSError:
            self.error = f"내장 부품 DB 파일이 없습니다: {self.path}"
            self._clear()
            return
        if not force and self._mtime == mtime:
            return
        try:
            from openpyxl import load_workbook
        except ImportError:
            self.error = "openpyxl 이 설치되어 있지 않아 내장 부품 DB를 읽지 못했습니다 (pip install openpyxl)."
            return
        try:
            wb = load_workbook(self.path, read_only=True, data_only=True)
        except Exception as e:                       # noqa: BLE001
            self._clear()
            self.error = f"내장 부품 DB를 열지 못했습니다: {e}"
            return
        parts, pairs, accept, wires, wparts = {}, {}, {}, {}, {}
        self._clear()
        try:
            from etch_db import MASTER, EtchCatalog
            if MASTER in wb.sheetnames:
                self.etch = EtchCatalog(wb, DbPart)
                self.parts = self.etch.parts
                self.schema = "etch_v2"
                self._mtime, self.error = mtime, ""
                return
            if not any(s in wb.sheetnames for s in SHEETS):
                raise PartsDbError("지원하지 않는 DB 시트 구조입니다.")
            for sheet in SHEETS:
                if sheet not in wb.sheetnames:
                    continue
                for row in _rows(wb[sheet]):
                    key = norm_code(row.get("pn_norm") or row.get("part_number"))
                    if key:
                        parts[key] = DbPart(key, str(row.get("part_number") or key), sheet, _kind(sheet, row), row)
            if "Compat_Pairs" in wb.sheetnames:
                for row in _rows(wb["Compat_Pairs"]):
                    a, b = norm_code(row.get("pn_a")), norm_code(row.get("pn_b"))
                    if a and b:
                        v = (str(row.get("verdict") or "").strip(), str(row.get("reason") or ""), str(row.get("rule_id") or ""))
                        pairs[(a, b)] = v
                        pairs.setdefault((b, a), v)
            if "Size_Map" in wb.sheetnames:
                for row in _rows(wb["Size_Map"]):
                    hs = str(row.get("hood_size") or "").strip()
                    acc = str(row.get("accepts_insert_sizes") or "")
                    if hs:
                        accept[hs] = {s.strip() for s in acc.split("+") if s.strip()}
            if "Wires" in wb.sheetnames:
                for row in _rows(wb["Wires"]):
                    st = norm_code(row.get("style"))
                    mm2 = _num(row.get("conductor_mm2")) or _num(row.get("size_mm2"))
                    awg = norm_code(row.get("awg")) or (f"{_num(row.get('size_mm2')):g}SQ" if _num(row.get("size_mm2")) else "")
                    if not st or not awg or not mm2:
                        continue
                    mfr = norm_code(row.get("manufacturer")) or "UL규격공통"
                    w = Wire(str(row.get("wire_id") or f"{st} {awg}AWG"), str(row.get("manufacturer") or ""),
                             st, awg, mm2, _num(row.get("od_mm")), row, cores=str(row.get("cores") or ""))
                    wires.setdefault((mfr, st, awg), []).append(w)
                    pn = norm_code(row.get("pn_norm"))
                    if pn:
                        wparts[pn] = w
        except Exception as e:
            self._clear()
            self.error = f"DB 구조/데이터 오류: {e}"
            return
        finally:
            wb.close()
        self.schema = "legacy"
        self.parts, self.pairs, self.size_accept, self.wires, self.wire_parts = parts, pairs, accept, wires, wparts
        self._wire_patterns = [(k, _key_pattern(k)) for k in sorted(wparts, key=len, reverse=True)]
        self._patterns = [(k, _key_pattern(k)) for k in sorted(parts, key=lambda k: len(re.sub(r"[^0-9A-Z]", "", k)), reverse=True)
                          if len(re.sub(r"[^0-9A-Z]", "", k)) >= 3]
        self._mtime, self.error = mtime, ""

    @property
    def dataset_summary(self):
        return self.etch.dataset_summary if self.etch is not None else f"{self.schema} | 부품 {len(self.parts)}개"

    def lookup_issue(self, spec, manufacturer=""):
        return self.etch.lookup_issue(spec, manufacturer) if self.etch is not None else ("미등록 / 확인 필요", self.error or "정확한 품번 확인 필요")

    # ---------------- 부품 찾기 ----------------
    def find(self, spec: str, manufacturer: str = "") -> DbPart | None:
        """
        Specification 글자에서 DB 품번을 찾는다.
          1) 글자 전체(공백 제거·대문자)가 품번과 같으면 그 부품
          2) 아니면 글자 안에 들어 있는 DB 품번 중 가장 긴 것
             - 품번 글자 사이의 공백·'-'·'.' 차이는 무시 ('09 33 016 2602' = '09330162602', '39-01-2040' = '39012040')
             - 숫자 품번 앞의 0 은 무시 (Molex 10자리 표기 '0039012040' = '39-01-2040')
             - 품번 앞뒤가 다른 글자/숫자에 붙어 있으면 인정하지 않음
        """
        self.load()
        if self.etch is not None:
            return self.etch.find(spec, manufacturer)
        key = norm_code(spec)
        if not key or not self.parts:
            return None
        if key in self.parts:
            return self.parts[key]
        text = re.sub(r"\s+", " ", str(spec)).upper()
        for k, pat in self._patterns:
            if pat.search(text):
                return self.parts[k]
        return None

    def find_wire(self, spec: str, part_type: str = "") -> Wire | None:
        """
        Specification 의 전선 표기로 Wires 시트의 전선을 찾는다.
          1) 카탈로그 품번 (예: 일산 'A2404C-026044') → 그 제품 (외경까지 정확)
          2) 제조사 + 형식 + AWG (+ 심수 '4C'/'2P') 가 맞는 업체 행
             - 맞는 제품이 여럿(차폐 유무 등)이면 도체 단면적은 공통값, 외경은 범위로
          3) 없으면 'UL 규격 공통' 의 같은 형식 + AWG 행
          4) 그래도 없으면 다른 업체 행의 도체 단면적(외경은 쓰지 않음), 끝으로 AWG 환산값
        형식 표기(UL1007, MTW …)도 품번도 없으면 None (AWG 만 있는 표기는 assembly.wire_size 가 처리).
        """
        self.load()
        if self.schema == "etch_v2":
            # 구 DB는 조회용으로만 보존한다. v2 판정에는 이 추정값을 사용하지 않는다.
            from etch_db import wire_inputs
            path = os.path.join(os.path.dirname(os.path.abspath(self.path)), "harness_parts_db_legacy.xlsx")
            if not os.path.isfile(path):
                return None
            if self._legacy_reference is None or self._legacy_reference.path != path:
                self._legacy_reference = PartsDb(path)
            old = self._legacy_reference
            old.load()
            if old.error or old.schema != "legacy":
                return None
            if wire_inputs(spec, part_type) is None and norm_code(spec) not in old.wire_parts:
                return None
            hit = old.find_wire(spec)
            if hit:
                return replace(hit, note="구 DB 참고값 (v2 자동 판정 미사용); " + hit.note)
            return None
        key = norm_code(spec)
        if key in self.wire_parts:
            return self.wire_parts[key]
        if self.wire_parts:
            text = re.sub(r"\s+", " ", str(spec)).upper()
            for k, pat in self._wire_patterns:
                if pat.search(text):
                    return self.wire_parts[k]
        w = parse_wire(spec)
        if not w or not w["style"]:
            return None
        st, awg, cores = norm_code(w["style"]), norm_code(w["awg"]), w["cores"]
        size = w["awg"] if w["awg"].endswith("SQ") else f"{w['awg']}AWG"
        label = f"{(w['maker'] + ' ') if w['maker'] else ''}{w['style']} {size}" + (f" {cores}" if cores else "")

        def merge(cands: list[Wire], note: str) -> Wire | None:
            if cores:
                cands = [c for c in cands if c.cores.upper() == cores.upper()] or \
                        ([] if any(c.cores and c.cores != "1C" for c in cands) else cands)
            if not cands:
                return None
            if len(cands) == 1:
                c = cands[0]
                return Wire(c.wire_id, c.manufacturer, c.style, c.awg, c.mm2, c.od, c.row, note, cores=c.cores)
            mm2 = min(c.mm2 for c in cands)
            ods = [c.od for c in cands if c.od]
            od = ods[0] if ods and len(ods) == len(cands) and max(ods) - min(ods) < 0.05 else None
            rng = (min(ods), max(ods)) if ods and od is None and len(ods) == len(cands) else None
            ids = ", ".join(c.wire_id for c in cands[:4]) + (" …" if len(cands) > 4 else "")
            extra = f"맞는 제품 {len(cands)}개({ids})"
            if rng:
                extra += " — 외경은 범위로 판정, 정확히 하려면 카탈로그 품번을 적으세요"
            elif not cores and any(c.cores and c.cores != "1C" for c in cands):
                extra += " — 심수(예: 4C)를 적으면 외경도 판정"
            return Wire(label, cands[0].manufacturer, cands[0].style, cands[0].awg, mm2, od, cands[0].row,
                        "; ".join(x for x in (note, extra) if x), od_range=rng, cores=cores or "")

        if w["maker"]:
            hit = merge(self.wires.get((norm_code(w["maker"]), st, awg), []), f"{w['maker']} 카탈로그 값")
            if hit:
                return hit
        gen = self.wires.get(("UL규격공통", st, awg))
        if gen:
            g = gen[0]
            note = f"{w['maker']} 업체 값이 DB에 없어 UL 규격 공통값" if w["maker"] else "UL 규격 공통값"
            od = g.od if (not cores or cores == "1C") else None
            return Wire(label if cores else g.wire_id, g.manufacturer, g.style, g.awg, g.mm2, od, g.row, note, cores=cores or "")
        others = [x for (m2, s2, a2), lst in self.wires.items() if s2 == st and a2 == awg for x in lst]
        if others:
            o = others[0]
            return Wire(label, o.manufacturer, o.style, o.awg, min(x.mm2 for x in others), None, o.row,
                        f"제조사 표기가 없어 {o.manufacturer} 카탈로그의 도체 단면적만 사용, 외경은 쓰지 않음", cores=cores or "")
        mm2 = float(awg[:-2]) if awg.endswith("SQ") else awg_to_mm2(awg)
        if mm2 is None:
            return None
        return Wire(label, w["maker"] or "", st, awg, round(mm2, 3), None, {}, "Wires 시트에 없는 형식·굵기라 표기 굵기(AWG 환산)만, 외경 없음",
                    cores=cores or "")

    # ---------------- 판정 ----------------
    def accepts(self, hood_size: str, insert_size: str) -> bool:
        if not hood_size or not insert_size:
            return False
        if hood_size == insert_size:
            return True
        if hood_size.endswith("HPR"):
            return insert_size == hood_size.replace("HPR", "B")
        if hood_size == "3 M":
            return insert_size == "3 A"
        return insert_size in self.size_accept.get(hood_size, set())

    def check_pair(self, a: DbPart, b: DbPart) -> tuple[str, list[str]]:
        """반환: ('ok' | 'ng' | 'unknown', [사유])"""
        if self.etch is not None:
            return self.etch.check_pair(a, b)
        v = self.pairs.get((a.pn, b.pn))
        if v:
            verdict, why, rule = v
            vv = verdict.upper()
            tag = f" [{rule}]" if rule else ""
            if vv == "OK":
                return "ok", [f"내장 DB 조합표: {why}{tag}"]
            if vv == "NG":
                return "ng", [f"내장 DB 조합표: {why}{tag}"]
            return "unknown", [f"내장 DB 조합표 — 확인 필요: {why}{tag}"]
        return self._rules(a, b)

    def _rules(self, a: DbPart, b: DbPart) -> tuple[str, list[str]]:
        kinds = {a.kind, b.kind}
        x = {a.kind: a, b.kind: b}
        g = lambda p, k: str(p.get(k, "") or "").strip()            # noqa: E731

        if a.kind == b.kind and a.kind in ("인서트", "커넥터"):
            if g(a, "mate_key") != g(b, "mate_key"):
                return "ng", [f"{a.kind} 짝 키(극 배열)가 다름 ({g(a, 'mate_key')} ↔ {g(b, 'mate_key')}) [R01]"]
            if g(a, "gender") == g(b, "gender"):
                return "ng", [f"두 {a.kind}의 수/암이 같음 ({g(a, 'gender')}) [R01]"]
            return "unknown", ["같은 극 배열·성별 반대이나 조합표에 없음 (제조사/시리즈 확인 필요) [R01]"]

        if "인서트" in kinds and kinds & {"후드", "하우징"}:
            i = x["인서트"]; h = a if i is b else b
            if not g(i, "size") or not g(h, "size"):
                return "unknown", ["인서트 또는 후드/하우징 크기 정보 없음 [R02]"]
            if not self.accepts(g(h, "size"), g(i, "size")):
                return "ng", [f"크기가 맞지 않음 (인서트 {g(i, 'size')} ↔ {h.kind} {g(h, 'size')}) [R02]"]
            return "unknown", ["크기는 맞으나 조합표에 없음 (제조사 다름 등) [R02]"]

        if "컨택트" in kinds and kinds & {"인서트", "커넥터"} and len(kinds) == 2:
            c = x["컨택트"]; i = a if c is b else b
            if not g(i, "contact_series"):
                return "unknown", [f"{i.kind}의 사용 컨택트 계열 정보 없음 (크림프가 아니거나 미확인) [R03]"]
            if g(i, "contact_series") != g(c, "series"):
                return "ng", [f"컨택트 계열이 다름 ({i.kind}는 {g(i, 'contact_series')} 용, 컨택트는 {g(c, 'series')}) [R03]"]
            need = g(i, "contact_gender") or g(i, "gender")
            if need != "any" and g(c, "gender") and need != g(c, "gender"):
                return "ng", [f"성별이 다름 ({i.kind}에는 {need} 컨택트, 이 컨택트는 {g(c, 'gender')}) [R03]"]
            if i.manufacturer != c.manufacturer:
                return "unknown", [f"컨택트 계열은 같으나 제조사 다름({i.manufacturer} ↔ {c.manufacturer}) – 호환품 확인 필요 [R03]"]
            return "ok", [f"컨택트 계열 {g(c, 'series')}, 성별 일치 [R03]"]

        if kinds == {"커넥터", "쐐기"}:
            w, c = x["쐐기"], x["커넥터"]
            mk, ck = g(w, "mate_key"), g(c, "mate_key")
            if not (mk == ck or (mk.endswith("*") and re.fullmatch(re.escape(mk[:-1]) + r"[A-D]", ck))):
                return "ng", [f"쐐기가 다른 하우징용 ({w.part_number}: {mk} ↔ 하우징 {ck}) [R14]"]
            if g(w, "gender") != g(c, "gender"):
                return "ng", ["쐐기가 리셉터클/플러그 반대용 [R14]"]
            return "ok", [f"{ck}용 쐐기 [R14]"]

        if kinds == {"후드", "하우징"}:
            h, s = x["후드"], x["하우징"]
            if g(h, "size") != g(s, "size"):
                return "ng", [f"후드와 하우징 크기가 다름 ({g(h, 'size')} ↔ {g(s, 'size')}) [R07]"]
            if B_GROUP.get(g(h, "family")) != B_GROUP.get(g(s, "family")):
                return "ng", [f"후드와 하우징 계열이 다름 ({g(h, 'family')} ↔ {g(s, 'family')}) [R07]"]
            lh, ls = g(h, "locking_system"), g(s, "locking_system")
            if lh and ls and "확인" not in lh + ls and lh != ls:
                return "ng", [f"잠금 방식이 다름 (후드 {lh} {g(h, 'locking_part')} ↔ 하우징 {ls}) [R07]"]
            return "unknown", ["크기는 같으나 잠금 방식 확인 필요 [R07]"]

        if "글랜드" in kinds and kinds & {"후드", "하우징"}:
            gl = x["글랜드"]; h = a if gl is b else b
            th, tg = norm_code(g(h, "thread")), norm_code(g(gl, "thread"))
            if not th:
                return "unknown", [f"{h.kind}의 입구 나사 정보 없음 [R08]"]
            if th != tg:
                return "ng", [f"입구 나사가 다름 ({h.kind} {g(h, 'thread')} ↔ 글랜드 {g(gl, 'thread')}) [R08]"]
            return "ok", [f"입구 나사 {g(h, 'thread')} 일치 [R08]"]

        if a.kind == b.kind == "컨택트":
            if g(a, "series") != g(b, "series"):
                return "ng", [f"컨택트 계열이 다름 ({g(a, 'series')} ↔ {g(b, 'series')})"]
            if g(a, "gender") == g(b, "gender"):
                return "ng", ["두 컨택트 성별이 같음"]
            why = [f"같은 계열({g(a, 'series')}) 수/암 컨택트"]
            if g(a, "plating") and g(b, "plating") and g(a, "plating") != g(b, "plating"):
                why.append(f"도금이 다름({g(a, 'plating')} ↔ {g(b, 'plating')}) – 권장하지 않음 [R13]")
            return "ok", why

        return "unknown", [f"내장 DB에 이 종류 조합({a.kind}+{b.kind})의 판정 규칙이 없음"]

    def check_wire(self, part: DbPart, sq: float, src: str) -> tuple[str, list[str]] | None:
        """컨택트/인서트 적용 전선 범위 ↔ 전선 규격(mm²) [R04/R05]"""
        if self.etch is not None:
            if "AWG" in str(src).upper() or "환산" in str(src):
                return "unknown", ["Etch DB: AWG 환산값은 제조사 mm² 범위 판정에 사용하지 않습니다."]
            return self.etch.check_wire(part, sq=sq, source=src)
        if part.kind not in ("컨택트", "인서트", "커넥터"):
            return None
        lo, hi = _num(part.get("wire_min_mm2")), _num(part.get("wire_max_mm2"))
        if lo is None or hi is None:
            return None
        txt = f"전선 {sq:.2f} sq ({src}) / {part.part_number} 적용 범위 {lo:g}~{hi:g} sq"
        if lo * (1 - WIRE_TOL) <= sq <= hi * (1 + WIRE_TOL):
            return "ok", [txt + " → 범위 안 [R04]"]
        return "ng", [txt + " → 범위 밖 [R04]"]

    def check_cable_od(self, gland: DbPart, od: float, src: str, od_max: float | None = None) -> tuple[str, list[str]] | None:
        """글랜드 고정 범위 ↔ 케이블 외경(mm) [R09]. od_max 를 주면 외경 범위(od~od_max)로 판정."""
        if self.etch is not None:
            return self.etch.check_cable_od(gland, od, od_max)
        if gland.kind != "글랜드":
            return None
        lo, hi = _num(gland.get("clamp_min_mm")), _num(gland.get("clamp_max_mm"))
        if lo is None or hi is None:
            return None
        top = od_max if od_max is not None else od
        shown = f"{od:g}" if top == od else f"{od:g}~{top:g}"
        txt = f"케이블 외경 {shown} mm ({src}) / {gland.part_number} 고정 범위 {lo:g}~{hi:g} mm"
        if lo <= od and top <= hi:
            return "ok", [txt + " → 범위 안 [R09]"]
        if top < lo or od > hi:
            return "ng", [txt + " → 범위 밖 [R09]"]
        return "unknown", [txt + " → 일부만 범위 안, 정확한 제품(품번)이나 외경 Ø 표기 필요 [R09]"]


def _key_pattern(key: str) -> re.Pattern:
    chars = [c for c in key if c.isalnum()]
    body = r"[\s\-.]*".join(re.escape(c) for c in chars)
    if chars[0].isdigit():
        pre = r"(?<![0-9])(?:0[\s\-.]*)*"          # 앞쪽 0 허용, 바로 앞이 숫자면 안 됨 (글자는 허용: 'HARTING09…')
    else:
        pre = r"(?<![0-9A-Z])"
    post = r"(?![0-9])" if chars[-1].isdigit() else r"(?![0-9A-Z])"
    return re.compile(pre + body + post)


def _rows(ws):
    if hasattr(ws, "reset_dimensions"):
        ws.reset_dimensions()
    it = ws.iter_rows(values_only=True)
    try:
        header = [str(h).strip() if h is not None else "" for h in next(it)]
    except StopIteration:
        return
    for i, r in enumerate(it):
        if i == 0 and r and r[0] and re.search(r"[가-힣]", str(r[0])):
            continue                                     # 2행 = 한글 설명
        if not r or all(v in (None, "") for v in r):
            continue
        yield dict(zip(header, r))


_OD = re.compile(r"(?:Ø|ø|Φ|φ|OD|O\.D\.|외경)\s*[:=]?\s*(\d+(?:\.\d+)?)\s*(?:mm)?", re.IGNORECASE)


def cable_od(spec: str) -> tuple[float, str] | None:
    """Specification 의 케이블 외경 표기 (예: 'Ø12', 'OD 12.5mm', '외경 10')"""
    m = _OD.search(spec or "")
    return (float(m.group(1)), f"Specification '{m.group(0).strip()}'") if m else None


# 프로그램 전체에서 하나만 사용
_db: PartsDb | None = None


def db() -> PartsDb:
    global _db
    if _db is None:
        _db = PartsDb()
    return _db


if __name__ == "__main__":
    import sys
    d = db()
    d.load(force=True)
    if d.error:
        print(d.error)
        sys.exit(1)
    print(f"{d.path}: 부품 {len(d.parts)}개, 조합표 {len(d.pairs) // 2}쌍, 전선 {sum(len(v) for v in d.wires.values())}개")
    args = sys.argv[1:]
    if len(args) == 2:
        pa, pb = d.find(args[0]), d.find(args[1])
        for s, p in zip(args, (pa, pb)):
            print(f"  {s!r} → {p.label + ' — ' + p.summary if p else '내장 DB에 없음'}")
        if pa and pb:
            print(" ", d.check_pair(pa, pb))
    elif len(args) == 1:
        p = d.find(args[0])
        w = None if p else d.find_wire(args[0])
        print(f"  {args[0]!r} → {p.label + ' — ' + p.summary if p else (('[전선] ' + w.label + ' — ' + w.summary) if w else '내장 DB에 없음')}")
