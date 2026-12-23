"""Etch Harness DB v2 reader and conservative, evidence-based checks.

The workbook is the source of truth. Titles are bilingual; machine-readable
headers are on row 4. No inference of approval from a catalogue maximum.
"""
from __future__ import annotations

import math
import re
import unicodedata
from collections import defaultdict

MASTER = "02_품목마스터"
DETAILS = ("04_커넥터", "05_핀접점", "06_기구글랜드", "07_전선열전대")
EVIDENCE = "08_사양근거"
RELATIONS = "09_호환관계"
MAPPING = "19_원문매핑"
MOLEX_ALIASES = "22_Molex품번대조"
EXACT_SCOPES = {"EXACT_PRODUCT", "CATALOG_TABLE"}
KINDS = {
    "CONNECTOR": "커넥터", "INSERT": "인서트", "CONTACT": "컨택트",
    "HOOD": "후드", "HOUSING": "하우징", "FRAME": "프레임",
    "GLAND": "글랜드", "GLAND_ADAPTER": "글랜드 어댑터",
    "TERMINAL_LUG": "링단자", "FERRULE": "페룰", "CODING_PIN": "코딩핀",
    "THERMOCOUPLE_CONNECTOR": "열전대 커넥터", "THERMOCOUPLE_CONTACT": "열전대 컨택트",
    "RF_CONNECTOR": "RF 커넥터", "HV_CONNECTOR": "고전압 커넥터",
    "CABLE": "케이블", "RF_CABLE": "RF 케이블",
    "BACKSHELL": "백쉘", "TOOL": "공구", "SEAL": "실/마개",
}
CONNECTOR_KINDS = {"커넥터", "인서트"}
WIRE_TARGETS = CONNECTOR_KINDS | {"컨택트", "링단자", "페룰", "열전대 컨택트"}


def text(value):
    return unicodedata.normalize("NFKC", str(value or "")).strip()


def key(value):
    """Preserve suffixes, punctuation and leading zeros in non-Molex IDs."""
    return re.sub(r"\s+", "", text(value)).upper()


def maker_key(value):
    k = key(value).replace(".", "")
    return {
        "TE": "TECONNECTIVITY", "AMP": "TECONNECTIVITY",
        "TECONNECTIVITY": "TECONNECTIVITY",
        "PHEONIX": "PHOENIXCONTACT", "PHOENIX": "PHOENIXCONTACT",
        "전오전기": "JEONO", "전오": "JEONO", "OMEGAOMEGA": "OMEGA",
    }.get(k, k)


def number(value):
    try:
        n = float(value)
        return n if math.isfinite(n) else None
    except (ValueError, TypeError):
        return None


def read_rows(workbook, sheet, required=()):
    if sheet not in workbook.sheetnames:
        raise ValueError(f"Etch DB 시트 없음: {sheet}")
    ws = workbook[sheet]
    if hasattr(ws, "reset_dimensions"):
        ws.reset_dimensions()
    iterator = ws.iter_rows(min_row=4, values_only=True)
    headers = [text(v).split("\n")[-1].strip() for v in next(iterator, ())]
    if not set(required).issubset(headers):
        raise ValueError(f"Etch DB 열 누락 ({sheet}): {set(required) - set(headers)}")
    for values in iterator:
        if any(v not in (None, "") for v in values):
            yield {k: v for k, v in zip(headers, values) if k}


def awg_set(value):
    """Only unambiguous manufacturer sets or intervals; no inferred ranges."""
    s = text(value).replace(" ", "")
    if re.fullmatch(r"\d{1,2}(?:,\d{1,2})*", s):
        return {int(n) for n in s.split(",")}
    m = re.fullmatch(r"(\d{1,2})\.{2,3}(\d{1,2})(?:\(cataloguerange\))?", s, re.I)
    if m:
        a, b = sorted(map(int, m.groups()))
        return set(range(a, b + 1))
    return None


def number_key(value, maker):
    s = key(value)
    if maker in {"MOLEX", "HARTING"} and re.fullmatch(r"[\d-]+", s):
        s = s.replace("-", "")
        if maker == "MOLEX" and len(s) <= 10:
            s = s.zfill(10)
    return s


class EtchCatalog:
    def __init__(self, workbook, part_factory):
        self.parts = {}
        self.aliases = defaultdict(set)
        self.facts = defaultdict(list)
        self.relations = []
        self.pairs = defaultdict(list)
        self.rows = {}
        for row in read_rows(workbook, MASTER, ("part_id", "manufacturer", "part_number", "category")):
            pid = text(row.get("part_id"))
            if not pid or pid in self.rows or not row.get("part_number") or not row.get("manufacturer"):
                raise ValueError(f"Etch DB 품목 ID/품번/제조사 오류: {pid}")
            self.rows[pid] = dict(row)
        for sheet in DETAILS:
            for row in read_rows(workbook, sheet, ("part_id",)):
                pid = text(row.get("part_id"))
                if pid not in self.rows:
                    raise ValueError(f"Etch DB 참조 오류: {sheet} {pid}")
                for k, v in row.items():
                    if v not in (None, "") and k not in {"part_id", "manufacturer", "part_number", "category", "family", "origin", "evidence_status"}:
                        self.rows[pid][k] = v
        for row in read_rows(workbook, EVIDENCE, ("part_id", "field", "value", "evidence_scope", "source_url")):
            pid, name = text(row.get("part_id")), text(row.get("field"))
            if pid not in self.rows:
                raise ValueError(f"Etch DB 사양 근거 참조 오류: {pid}")
            if name and row.get("value") not in (None, ""):
                self.facts[pid, name].append(row)
                # Detail sheets do not expose every manufacturer field.
                if self.rows[pid].get(name) in (None, ""):
                    self.rows[pid][name] = row["value"]
        for pid, row in self.rows.items():
            row["series"] = row.get("family")
            row["size"] = row.get("shell_size")
            row["contact_series"] = row.get("contact_family")
            row["gender"] = row.get("contact_gender")
            row["_etch_v2"] = True
            part = part_factory(pid, text(row["part_number"]), MASTER,
                                KINDS.get(row["category"], row["category"]), row)
            self.parts[pid] = part
            self.add_alias(part, part.part_number)
        for row in read_rows(workbook, MAPPING, ("part_id", "component_text", "component_role")):
            part = self.parts.get(text(row.get("part_id")))
            if not part:
                raise ValueError("Etch DB 원문 매핑 참조 오류")
            original_maker = maker_key(row.get("manufacturer_original"))
            # A drawing manufacturer conflict must not be silently resolved.
            if original_maker and original_maker != maker_key(part.manufacturer):
                continue
            self.add_alias(part, row.get("component_text"))
            if row.get("component_role") == "SINGLE":
                self.add_alias(part, row.get("original_specification"))
        if MOLEX_ALIASES in workbook.sheetnames:
            for row in read_rows(workbook, MOLEX_ALIASES, ("part_id", "sample_alias", "identity_status")):
                if row.get("identity_status") == "CATALOG_ALIAS_CONFIRMED":
                    part = self.parts.get(text(row.get("part_id")))
                    if not part:
                        raise ValueError("Etch DB Molex 별칭 참조 오류")
                    self.add_alias(part, row.get("sample_alias"))
        for row in read_rows(workbook, RELATIONS, ("relation_id", "entity_a", "entity_b", "relation_type", "catalog_decision", "source_url")):
            self.relations.append(row)
            ia, ib = text(row.get("part_id_a")), text(row.get("part_id_b"))
            if (ia and ia not in self.parts) or (ib and ib not in self.parts):
                raise ValueError(f"Etch DB 호환 관계 참조 오류: {row.get('relation_id')}")
            if ia and ib:
                self.pairs[frozenset((ia, ib))].append(row)
        if not self.parts:
            raise ValueError("Etch DB 품목마스터가 비어 있습니다.")
        alias_sheet = "25_공식품번별칭"
        if alias_sheet in workbook.sheetnames:
            for row in read_rows(workbook, alias_sheet, ("part_id", "alias", "identity_status", "source_url")):
                if row.get("identity_status") == "CATALOG_ALIAS_CONFIRMED" and row.get("source_url"):
                    pid = text(row.get("part_id"))
                    if pid not in self.parts:
                        raise ValueError("Official alias references unknown part: " + pid)
                    self.add_alias(self.parts[pid], row.get("alias"))
        self.catalog_version = "legacy-v2"
        if "27_버전정보" in workbook.sheetnames:
            version = dict((r.get("key"), r.get("value")) for r in read_rows(workbook, "27_버전정보", ("key", "value")))
            self.catalog_version = version.get("catalog_version", "unknown")
            self.closed_loop_version = version.get("closed_loop_version", "not-installed")

    def add_alias(self, part, value):
        if value:
            m = maker_key(part.manufacturer)
            self.aliases[m, number_key(value, m)].add(part.pn)

    def find(self, spec, manufacturer=""):
        """Exact identity/known alias only. Ambiguity yields no match."""
        maker = maker_key(manufacturer)
        s = text(spec)
        if not s:
            return None
        # Permit only a plainly specified wire-size annotation after the part.
        stripped = re.sub(r"\s*\(\s*\d+(?:\.\d+)?(?:\s*[-~]\s*\d+(?:\.\d+)?)?\s*(?:AWG|SQ|MM2|MM²)\s*\)\s*$", "", s, flags=re.I)
        for value in dict.fromkeys((s, stripped)):
            ids = set()
            makers = {maker} if maker else {k[0] for k in self.aliases}
            for m in makers:
                ids.update(self.aliases.get((m, number_key(value, m)), ()))
            if len(ids) == 1:
                return self.parts[next(iter(ids))]
            if ids:
                return None
        return None

    def fact(self, part, field):
        """A field is usable for checking only when exact evidence agrees."""
        rows = [r for r in self.facts[part.pn, field]
                if r.get("evidence_scope") in EXACT_SCOPES and r.get("source_url")]
        from catalog_rules_v3 import normalized_fact
        values = {normalized_fact(r["value"], field) for r in rows}
        if len(values) != 1:
            return None
        kind, value = next(iter(values))
        return ",".join(map(str, value)) if kind == "awg" else value

    def _relation_reason(self, row):
        return (f"[{row.get('relation_id')}] {row.get('relation_type')}: "
                f"{row.get('conditions') or '조건 확인 필요'} / {row.get('source_url') or '출처 미확인'}")

    @staticmethod
    def _entity_matches(entity, spec, manufacturer):
        """Match only exact code(s) or explicit x wildcard codes in the workbook."""
        m = maker_key(manufacturer)
        s = number_key(spec, m)
        for token in text(entity).split(" / "):
            token = re.sub(r"\s*\(old generation\)$", "", token, flags=re.I)
            if re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9.\-]*", token):
                p = key(token)
                if re.search(r"X{2,}$", p) and re.fullmatch(r"[0-9-]+X+", p):
                    p = p.replace("-", "")
                    if m == "MOLEX":
                        p = p.zfill(10)
                    if re.fullmatch(p.replace("X", r"\d"), s):
                        return True
                elif number_key(token, m) == s:
                    return True
        return False

    def _endpoint(self, row, side, part, spec, manufacturer):
        pid = text(row.get("part_id_" + side))
        expected_maker = maker_key(row.get("manufacturer_" + side))
        actual_maker = maker_key(part.manufacturer if part else manufacturer)
        if pid and part:
            return part.pn == pid
        if not expected_maker or actual_maker != expected_maker:
            return False
        if pid:
            target = self.parts.get(pid)
            return bool(target and number_key(spec, actual_maker) == number_key(target.part_number, actual_maker))
        return self._entity_matches(row.get("entity_" + side), part.part_number if part else spec, actual_maker)

    def exclusions(self, a, b, spec_a="", spec_b="", maker_a="", maker_b=""):
        """Manufacturer prohibition overrides positive relations, including explicit missing-part codes."""
        reasons = []
        for row in self.relations:
            if row.get("catalog_decision") not in {"NG", "INCOMPATIBLE"} or not row.get("source_url"):
                continue
            if row.get("evidence_status") not in {"CATALOG_VERIFIED", "CATALOG_RULE"}:
                continue
            if row.get("relation_type") != "REJECTS_CONTACT":
                continue
            for x, y, sx, sy, mx, my in ((a, b, spec_a, spec_b, maker_a, maker_b),
                                         (b, a, spec_b, spec_a, maker_b, maker_a)):
                if self._endpoint(row, "a", x, sx, mx) and self._endpoint(row, "b", y, sy, my):
                    reasons.append(self._relation_reason(row))
                    break
        return ("ng", reasons) if reasons else None

    def check_pair(self, a, b, context=None):
        rejected = self.exclusions(a, b)
        if rejected:
            return rejected
        if a.kind == b.kind == "컨택트" and maker_key(a.manufacturer) == maker_key(b.manufacturer) == "MOLEX":
            if a.series == b.series and a.series in {"Mini-Fit Jr.", "Micro-Fit 3.0"}:
                finish = {text(self.fact(p, "plating")).upper() for p in (a, b)}
                genders = {self.fact(p, "contact_gender") for p in (a, b)}
                if finish == {"TIN", "GOLD"} and genders == {"PIN", "SOCKET"}:
                    rule = next((r for r in self.relations if r.get("relation_type") == "REJECTS_PLATING_MIX" and r.get("catalog_decision") == "NG" and r.get("source_url")), None)
                    if rule:
                        return "ng", [self._relation_reason(rule)]
        from catalog_rules_v4 import evaluate_pair as evaluate_v4
        scoped_v4 = evaluate_v4(self, a, b, context)
        if scoped_v4 is not None:
            return scoped_v4
        from catalog_rules_v3 import evaluate_pair
        scoped = evaluate_pair(self, a, b, context)
        if scoped is not None:
            return scoped
        matches = self.pairs.get(frozenset((a.pn, b.pn)), ())
        if matches:
            return "unknown", [self._relation_reason(r) for r in matches] + [
                "제조사 조건부 관계 — 실제 조립·핀맵·전기 조건과 사내 승인 확인 필요. 자동 OK 금지."]
        if a.kind in CONNECTOR_KINDS and b.kind in CONNECTOR_KINDS and a.series and a.series == b.series and maker_key(a.manufacturer) == maker_key(b.manufacturer):
            for field, label in (("positions", "극수"), ("pitch_mm", "피치")):
                x, y = number(self.fact(a, field)), number(self.fact(b, field))
                if x is not None and y is not None and abs(x-y) > 1e-8:
                    return "ng", [f"{label} 불일치: {x:g} / {y:g} — 동일 계열의 공식 품번 사양"]
        if {a.kind, b.kind} & {"글랜드"} and {a.kind, b.kind} & {"후드", "하우징"}:
            x, y = (text(self.fact(p, "thread")).upper() for p in (a, b))
            if x and y:
                sizes = [re.match(r"^(M|PG)\s*(\d+(?:\.\d+)?)", t) for t in (x, y)]
                if all(sizes) and sizes[0].groups() != sizes[1].groups():
                    return "ng", [f"글랜드/외함 나사 호칭 불일치: {x} / {y}"]
                if re.fullmatch(r"M\d+(?:\.\d+)?X\d+(?:\.\d+)?", x) and re.fullmatch(r"M\d+(?:\.\d+)?X\d+(?:\.\d+)?", y) and x != y:
                    return "ng", [f"글랜드/외함 나사 피치 불일치: {x} / {y}"]
        return "unknown", ["정확한 제조사 호환 관계 또는 적용조건 미확인. 같은 시리즈/외형만으로 자동 승인하지 않습니다."]

    def check_wire(self, part, sq=None, awg=None, insulation=None, source=""):
        if part.kind not in WIRE_TARGETS:
            return None
        notes, failures = [], []
        if awg is not None:
            allowed = awg_set(self.fact(part, "wire_awg_set"))
            if allowed is None:
                notes.append("제조사 확인 AWG 집합 없음")
            elif awg not in allowed:
                failures.append(f"AWG {awg}는 허용 집합 {sorted(allowed)} 밖")
            else:
                notes.append(f"AWG {awg}는 허용 집합 {sorted(allowed)} 안")
        if sq is not None:
            lo, hi = (number(self.fact(part, k)) for k in ("wire_min_mm2", "wire_max_mm2"))
            if lo is not None and hi is not None and lo <= hi:
                inclusive = self.fact(part, "wire_max_inclusive") != "NO"
                inside = lo <= sq <= hi if inclusive else lo <= sq < hi
                (notes if inside else failures).append(f"도체 {sq:g} mm² / 제조사 {lo:g}~{hi:g} mm²" + ("" if inclusive else " (상한 미포함)"))
            else:
                notes.append("제조사 확인 도체 범위 없음 (공칭값·AWG 환산으로 대체하지 않음)")
        if insulation is not None:
            lo, hi = (number(self.fact(part, k)) for k in ("insulation_min_mm", "insulation_max_mm"))
            if (lo is not None and insulation < lo) or (hi is not None and insulation > hi):
                failures.append(f"개별 피복 외경 {insulation:g} mm: 허용 범위 {lo}~{hi} 밖")
            else:
                notes.append(f"개별 피복 외경 {insulation:g} mm / {lo}~{hi} mm (누락·공차 확인)")
        else:
            notes.append("실제 개별 피복 외경 및 공차 미입력")
        if failures:
            return "ng", [f"{part.label}: {x} ({source})" for x in failures]
        return "unknown", [*notes, "공구·압착·도체/피복 공차·전류 조건 및 사내 승인 확인 필요."]

    def check_cable_od(self, part, low, high=None):
        if part.kind != "글랜드":
            return None
        high = low if high is None else high
        lo, hi = (number(self.fact(part, k)) for k in ("clamp_min_mm", "clamp_max_mm"))
        if lo is None or hi is None or low > high or lo > hi:
            return "unknown", ["검증된 글랜드 범위 또는 실제 케이블 외경 공차 부족"]
        if low > hi or high < lo or (low == high and not lo <= low <= hi):
            return "ng", [f"케이블 완성 외경 {low:g}~{high:g} mm / 글랜드 {lo:g}~{hi:g} mm 불일치"]
        return "unknown", [f"케이블 완성 외경 {low:g}~{high:g} mm / 글랜드 {lo:g}~{hi:g} mm; 선택 씰·전체 공차·IP 조건 확인 필요"]

    def check_thread_annotation(self, part, spec):
        if part.kind != "후드" or maker_key(part.manufacturer) != "DDK":
            return None
        actual = text(self.fact(part, "thread")).upper()
        stated = re.search(r"\(\s*(M\d+(?:\.\d+)?|#\s*4-40)\s*(?:BOLT)?\s*\)", text(spec), re.I)
        if stated and actual.startswith("#4-40") and stated.group(1).upper().startswith("M"):
            return f"도면 나사 표기 {stated.group(1)} / 제조사 {actual} 충돌: 실제 도면 및 부품 확인"
        if stated and actual.startswith("M") and stated.group(1).startswith("#"):
            return f"도면 나사 표기 {stated.group(1)} / 제조사 {actual} 충돌: 실제 도면 및 부품 확인"
        return None


def wire_inputs(spec, explicit_type=""):
    """Recognise an actual wire row, never a pin part number with AWG suffix."""
    s = text(spec)
    t = text(explicit_type).upper()
    if t and (not re.search(r"WIRE|CABLE|전선|케이블", t) or re.search(r"PIN|CONTACT|CONNECTOR|HOOD|INSERT|TERMINAL|FERRULE|커넥터|컨택트|단자", t)):
        return None
    if t and not re.search(r"WIRE|CABLE|전선|케이블", t):
        return None
    if not t and not (re.search(r"^(?:UL\s*\d{4,5}|AWM|WIRE\b|CABLE\b|ILSAN\b|KDC\b|전선|케이블)", s, re.I)
                      or re.fullmatch(r"(?:AWG\s*\d{1,2}|\d{1,2}\s*AWG|\d+(?:\.\d+)?\s*(?:SQ|MM2|MM²|㎟))", s, re.I)):
        return None
    # Multi-wire and AWG ranges are not a single conductor size.
    if re.search(r"\d+\s*[-~+]\s*\d+\s*AWG|AWG\s*\d+\s*[-~+]\s*\d+", s, re.I):
        return None
    ag = re.search(r"(?<![\d])(?:AWG\s*(\d{1,2})(?!\d)|(\d{1,2})\s*AWG\b)", s, re.I)
    sq = re.search(r"(?<![\d.])(\d+(?:\.\d+)?)\s*(?:SQ|MM2|MM²|㎟)", s, re.I)
    insulation = re.search(r"(?:INSULATION\s*(?:OD|DIAMETER)|피복\s*외경)\s*[:=]?\s*(\d+(?:\.\d+)?)", s, re.I)
    cable = re.search(r"(?:CABLE\s*OD|완성\s*외경|케이블\s*외경)\s*[:=]?\s*(\d+(?:\.\d+)?)", s, re.I)
    return {
        "awg": int(ag.group(1) or ag.group(2)) if ag else None,
        "sq": float(sq.group(1)) if sq else None,
        "insulation": float(insulation.group(1)) if insulation else None,
        "cable_od": float(cable.group(1)) if cable else None,
    }
