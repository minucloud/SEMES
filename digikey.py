"""
Digi-Key 부품 검색 (Product Information API v4)
-----------------------------------------------
part list 의 Specification 글자로 Digi-Key 에서 부품을 찾아 사양(파라미터)과
체결/연관 부품 목록(MatingProducts 등)을 가져온다.

준비 (한 번만)
  1. https://developer.digikey.com 에서 무료 가입 → Organization/App 생성 (Production)
  2. App 에 "ProductInformation V4" API 를 구독(subscribe)
  3. 발급된 Client ID / Client Secret 을 PC 환경 변수에 등록:
       setx DIGIKEY_CLIENT_ID "발급받은 ID"
       setx DIGIKEY_CLIENT_SECRET "발급받은 Secret"
     (setx 후에는 명령 프롬프트를 새로 열어야 적용됩니다. 키는 코드/저장소에 넣지 마세요.)

검색 결과는 프로그램이 켜져 있는 동안 메모리에 보관해서 같은 부품을 다시 조회하지 않는다.
"""

from __future__ import annotations

import json
import os
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass, field

TOKEN_URL = "https://api.digikey.com/v1/oauth2/token"
API_BASE = "https://api.digikey.com/products/v4"
TIMEOUT = 20


class DigiKeyError(Exception):
    pass


def norm_code(s: str) -> str:
    """코드 비교용: 공백 제거 + 대문자"""
    return re.sub(r"\s+", "", s or "").upper()


@dataclass
class DkPart:
    mpn: str                                  # 제조사 품번
    manufacturer: str = ""
    series: str = ""
    category: str = ""                        # 가장 세부 카테고리
    categories: list[str] = field(default_factory=list)   # 상위 → 하위 카테고리 이름
    description: str = ""
    url: str = ""
    params: dict[str, str] = field(default_factory=dict)  # ParameterText → ValueText
    dk_numbers: set[str] = field(default_factory=set)     # Digi-Key 품번들
    mates: set[str] = field(default_factory=set)          # 체결/연관 부품 품번 (정규화)

    @property
    def codes(self) -> set[str]:
        return {norm_code(self.mpn)} | {norm_code(n) for n in self.dk_numbers}


class DigiKeyClient:
    def __init__(self, client_id=None, client_secret=None, site="US", language="en", currency="USD"):
        self.client_id = client_id or os.environ.get("DIGIKEY_CLIENT_ID", "")
        self.client_secret = client_secret or os.environ.get("DIGIKEY_CLIENT_SECRET", "")
        self.locale = {"X-DIGIKEY-Locale-Site": site, "X-DIGIKEY-Locale-Language": language,
                       "X-DIGIKEY-Locale-Currency": currency}
        self._token, self._token_until = "", 0.0
        self._cache: dict[str, DkPart | None] = {}

    @property
    def configured(self) -> bool:
        return bool(self.client_id and self.client_secret)

    # ---------------- HTTP ----------------
    def _http(self, req: urllib.request.Request, retry=True):
        try:
            with urllib.request.urlopen(req, timeout=TIMEOUT) as r:
                return json.loads(r.read().decode("utf-8") or "null")
        except urllib.error.HTTPError as e:
            body = e.read().decode("utf-8", "replace")[:300]
            if e.code == 429 and retry:                       # 요청 한도 초과 → 잠시 기다렸다 한 번 더
                time.sleep(min(int(e.headers.get("Retry-After", "5") or 5), 30))
                return self._http(req, retry=False)
            if e.code == 404:
                return None
            if e.code in (401, 403):
                raise DigiKeyError(f"Digi-Key 인증 실패({e.code}). Client ID/Secret 과 "
                                   f"'ProductInformation V4' 구독 여부를 확인하세요. {body}")
            raise DigiKeyError(f"Digi-Key 요청 실패({e.code}): {body}")
        except urllib.error.URLError as e:
            raise DigiKeyError(f"Digi-Key 에 연결할 수 없습니다 (인터넷/방화벽 확인): {e.reason}")

    def _get_token(self) -> str:
        if self._token and time.time() < self._token_until - 60:
            return self._token
        if not self.configured:
            raise DigiKeyError("DIGIKEY_CLIENT_ID / DIGIKEY_CLIENT_SECRET 환경 변수가 없습니다.")
        data = urllib.parse.urlencode({"client_id": self.client_id, "client_secret": self.client_secret,
                                       "grant_type": "client_credentials"}).encode()
        req = urllib.request.Request(TOKEN_URL, data=data, method="POST",
                                     headers={"Content-Type": "application/x-www-form-urlencoded"})
        res = self._http(req) or {}
        if "access_token" not in res:
            raise DigiKeyError(f"Digi-Key 토큰을 받지 못했습니다: {res}")
        self._token = res["access_token"]
        self._token_until = time.time() + float(res.get("expires_in", 600))
        return self._token

    def _api(self, method: str, path: str, body=None):
        headers = {"Authorization": f"Bearer {self._get_token()}", "X-DIGIKEY-Client-Id": self.client_id,
                   "Accept": "application/json", **self.locale}
        data = None
        if body is not None:
            data = json.dumps(body).encode("utf-8")
            headers["Content-Type"] = "application/json"
        req = urllib.request.Request(API_BASE + path, data=data, method=method, headers=headers)
        return self._http(req)

    # ---------------- API ----------------
    def keyword_search(self, keywords: str, limit: int = 10) -> dict:
        return self._api("POST", "/search/keyword", {"Keywords": keywords[:250], "Limit": limit, "Offset": 0}) or {}

    def associations(self, product_number: str) -> dict:
        pn = urllib.parse.quote(product_number, safe="")
        res = self._api("GET", f"/search/{pn}/associations") or {}
        return res.get("ProductAssociations") or {}

    # ---------------- 부품 찾기 ----------------
    def find_part(self, spec: str) -> DkPart | None:
        """
        Specification 글자로 부품을 찾는다.
          1) 글자 전체로 검색 → 정확히 일치(ExactMatches)하거나, 결과 품번이 글자 안에 들어 있으면 채택
          2) 없으면 품번처럼 생긴 단어(글자+숫자 섞인 5자 이상)로 다시 검색 (긴 것부터 최대 3개)
        """
        key = norm_code(spec)
        if not key:
            return None
        if key in self._cache:
            return self._cache[key]
        part = None
        for kw in [spec] + _code_candidates(spec):
            res = self.keyword_search(kw)
            prod = _pick(res, spec)
            if prod:
                part = self._to_part(prod)
                break
        self._cache[key] = part
        return part

    def _to_part(self, p: dict) -> DkPart:
        cats, node = [], p.get("Category") or {}
        while node:                                   # 카테고리 트리를 따라 내려감
            cats.append(node.get("Name", ""))
            kids = node.get("ChildCategories") or []
            node = kids[0] if kids else None
        part = DkPart(
            mpn=p.get("ManufacturerProductNumber", ""),
            manufacturer=(p.get("Manufacturer") or {}).get("Name", ""),
            series=(p.get("Series") or {}).get("Name", ""),
            category=cats[-1] if cats else "", categories=cats,
            description=(p.get("Description") or {}).get("ProductDescription", ""),
            url=p.get("ProductUrl", ""),
            params={x.get("ParameterText", ""): x.get("ValueText", "") for x in p.get("Parameters") or []},
            dk_numbers={v.get("DigiKeyProductNumber", "") for v in p.get("ProductVariations") or []} - {""},
        )
        assoc = self.associations(part.mpn) if part.mpn else {}
        for k in ("MatingProducts", "AssociatedProducts", "ForUseWithProducts"):
            for s in assoc.get(k) or []:
                for n in (s.get("ManufacturerProductNumber"), s.get("DigiKeyProductNumber")):
                    if n:
                        part.mates.add(norm_code(n))
        return part


def _code_candidates(spec: str) -> list[str]:
    words = re.findall(r"[A-Za-z0-9][A-Za-z0-9\-./#_()]*[A-Za-z0-9)]", spec or "")
    c = [w for w in words if len(w) >= 5 and re.search(r"\d", w) and re.search(r"[A-Za-z]", w)]
    c = sorted(set(c), key=len, reverse=True)
    return [w for w in c if norm_code(w) != norm_code(spec)][:3]


def _pick(res: dict, spec: str) -> dict | None:
    exact = res.get("ExactMatches") or []
    if exact:
        return exact[0]
    key = norm_code(spec)
    hits = [p for p in res.get("Products") or []
            if p.get("ManufacturerProductNumber") and norm_code(p["ManufacturerProductNumber"]) in key]
    return max(hits, key=lambda p: len(p["ManufacturerProductNumber"])) if hits else None


# 프로그램 전체에서 하나만 사용 (검색 결과 메모리 보관)
_client: DigiKeyClient | None = None


def client() -> DigiKeyClient:
    global _client
    if _client is None:
        _client = DigiKeyClient()
    return _client
