"""
엑셀 안에 '개체 삽입'으로 넣은 PDF 꺼내기
=========================================

엑셀(.xlsx / .xlsm / .xlsb / .xls)에 [삽입 → 개체]로 넣은 PDF 도면을 찾아 PDF 파일로 꺼낸다.

  - .xlsx/.xlsm/.xlsb: 압축 파일 안 xl/embeddings/ 의 개체 파일(oleObjectN.bin 등)
  - .xls(옛 형식): 파일 전체가 OLE 복합 문서, 그 안의 개체 저장소(MBD…)
  - 개체 안에서 PDF 를 찾는 곳
      · Adobe Acrobat 문서 개체: 'CONTENTS' 스트림
      · 파일로 넣은 개체(패키지): '\\x01Ole10Native' 스트림 (원래 파일 이름도 함께 저장돼 있음)
      · 그 밖의 스트림에서도 %PDF … %%EOF 를 찾음
  - 꺼낸 PDF 는 PyMuPDF 로 열어 보아 정상인 것만 돌려준다. 같은 PDF 가 두 번 있으면 한 번만.

    python excel_pdf.py 파일.xlsx [저장폴더]     # 들어 있는 PDF 목록 (+ 저장)
"""
from __future__ import annotations

import hashlib
import io
import os
import posixpath
import re
import struct
import sys
import zipfile
from dataclasses import dataclass
from xml.etree import ElementTree as ET

EXCEL_EXT = (".xlsx", ".xlsm", ".xlsb", ".xls")
OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
MAX_ENTRY = 512 * 1024 * 1024          # 개체 하나 최대 512MB (깨진 파일·압축 폭탄 대비)


class ExcelPdfError(Exception):
    pass


@dataclass
class EmbeddedPdf:
    name: str            # 보여줄 이름 (원래 파일 이름이 있으면 그것)
    sheet: str           # 들어 있던 시트 이름 (모르면 "")
    data: bytes
    pages: int
    source: str          # 엑셀 안 위치 (예: xl/embeddings/oleObject1.bin)

    @property
    def label(self) -> str:
        where = f"{self.sheet} / " if self.sheet else ""
        return f"{where}{self.name} ({self.pages}쪽)"


def is_excel(path: str) -> bool:
    return str(path).lower().endswith(EXCEL_EXT)


# ---------------------------------------------------------------------
# PDF 조각 찾기
# ---------------------------------------------------------------------
def _cut_pdf(data: bytes) -> bytes | None:
    i = data.find(b"%PDF-")
    if i < 0:
        return None
    j = data.rfind(b"%%EOF")
    return data[i:j + 5] + b"\n" if j > i else data[i:]


def _ole10native(data: bytes) -> tuple[str, bytes] | None:
    """'\\x01Ole10Native' 스트림: [전체 크기 4][표시 2][이름\\0][원래 경로\\0][4][4][임시 경로\\0][크기 4][파일 내용]"""
    try:
        p = 6
        e = data.index(b"\0", p)
        label = data[p:e].decode("cp949", "replace")
        p = data.index(b"\0", e + 1) + 1          # 원래 경로
        p += 8
        p = data.index(b"\0", p) + 1              # 임시 경로
        (size,) = struct.unpack_from("<I", data, p)
        p += 4
        body = data[p:p + size]
        if len(body) == size:
            return label, body
    except (ValueError, struct.error):
        pass
    return None


def _pdfs_in_ole(data: bytes) -> list[tuple[str, bytes]]:
    """OLE 복합 문서(개체 파일 또는 .xls 전체)에서 PDF 들을 찾는다. 반환: [(이름 후보, PDF 바이트)]"""
    try:
        import olefile
    except ImportError as e:                       # pragma: no cover
        raise ExcelPdfError("olefile 이 설치되어 있지 않습니다 (pip install olefile)") from e
    out = []
    try:
        ole = olefile.OleFileIO(io.BytesIO(data))
    except Exception:                              # noqa: BLE001  깨진 개체는 건너뜀
        return out
    with ole:
        for entry in ole.listdir(streams=True, storages=False):
            name = entry[-1]
            if name in ("Workbook", "Book") or ole.get_size(entry) > MAX_ENTRY:
                continue
            try:
                raw = ole.openstream(entry).read()
            except Exception:                      # noqa: BLE001
                continue
            if name == "\x01Ole10Native":
                nat = _ole10native(raw)
                if nat and nat[1].lstrip()[:5] == b"%PDF-":
                    out.append((nat[0], nat[1]))
                    continue
            pdf = _cut_pdf(raw)
            if pdf:
                out.append(("", pdf))
    return out


# ---------------------------------------------------------------------
# .xlsx 안에서 개체 → 시트 이름 찾기
# ---------------------------------------------------------------------
_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _rels(zf: zipfile.ZipFile, part: str) -> dict[str, str]:
    """part 의 관계 파일 → {Id: 대상 경로(압축 안 절대 경로)}"""
    d, f = posixpath.split(part)
    rel = posixpath.join(d, "_rels", f + ".rels")
    try:
        root = ET.fromstring(zf.read(rel))
    except (KeyError, ET.ParseError):
        return {}
    out = {}
    for r in root:
        tgt = r.get("Target") or ""
        if r.get("TargetMode") == "External":
            continue
        path = tgt.lstrip("/") if tgt.startswith("/") else posixpath.normpath(posixpath.join(d, tgt))
        out[r.get("Id")] = path
    return out


def _sheet_of_embedding(zf: zipfile.ZipFile) -> dict[str, str]:
    out = {}
    try:
        wb = ET.fromstring(zf.read("xl/workbook.xml"))
    except (KeyError, ET.ParseError):
        return out
    wb_rels = _rels(zf, "xl/workbook.xml")
    for s in wb.iter():
        if s.tag.endswith("}sheet"):
            part = wb_rels.get(s.get(_R + "id"))
            if not part:
                continue
            for tgt in _rels(zf, part).values():
                if "/embeddings/" in tgt:
                    out.setdefault(tgt, s.get("name") or "")
    return out


# ---------------------------------------------------------------------
# 공개 함수
# ---------------------------------------------------------------------
def extract_pdfs(path: str) -> list[EmbeddedPdf]:
    """엑셀 파일에 들어 있는 PDF 개체 목록. 없으면 빈 목록."""
    import pymupdf
    with open(path, "rb") as f:
        head = f.read(8)
    found: list[tuple[str, str, bytes, str]] = []        # (이름, 시트, PDF, 위치)
    if zipfile.is_zipfile(path):
        with zipfile.ZipFile(path) as zf:
            sheet_of = _sheet_of_embedding(zf)
            for info in zf.infolist():
                n = info.filename
                if "/embeddings/" not in n or info.is_dir() or info.file_size > MAX_ENTRY:
                    continue
                data = zf.read(info)
                sheet = sheet_of.get(n, "")
                base = posixpath.basename(n)
                if data[:5] == b"%PDF-" or n.lower().endswith(".pdf"):
                    pdf = _cut_pdf(data)
                    if pdf:
                        found.append((base if base.lower().endswith(".pdf") else "", sheet, pdf, n))
                elif data[:8] == OLE_MAGIC:
                    for nm, pdf in _pdfs_in_ole(data):
                        found.append((nm, sheet, pdf, n))
    elif head == OLE_MAGIC:                                  # .xls (옛 형식)
        with open(path, "rb") as f:
            data = f.read()
        for nm, pdf in _pdfs_in_ole(data):
            found.append((nm, "", pdf, "(xls 개체)"))
    else:
        raise ExcelPdfError("엑셀 파일 형식이 아닙니다.")

    out, seen = [], set()
    for k, (nm, sheet, pdf, src) in enumerate(found, 1):
        h = hashlib.sha1(pdf).hexdigest()
        if h in seen:
            continue
        try:
            doc = pymupdf.open(stream=pdf, filetype="pdf")
            pages = doc.page_count
            title = (doc.metadata or {}).get("title") or ""
            doc.close()
        except Exception:                                    # noqa: BLE001  PDF 가 아닌 조각
            continue
        if pages <= 0:
            continue
        seen.add(h)
        stem = os.path.splitext(os.path.basename(path))[0]
        name = nm or (title.strip() + ".pdf" if title.strip() else f"{stem} 첨부 PDF {len(out) + 1}.pdf")
        name = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", os.path.basename(name.replace("\\", "/"))) or f"첨부 PDF {k}.pdf"
        if not name.lower().endswith(".pdf"):
            name += ".pdf"
        out.append(EmbeddedPdf(name, sheet, pdf, pages, src))
    return out


def save_pdf(item: EmbeddedPdf, folder: str) -> str:
    """PDF 를 folder 에 저장하고 경로를 돌려준다 (이름이 겹치면 번호를 붙임)."""
    os.makedirs(folder, exist_ok=True)
    stem, ext = os.path.splitext(item.name)
    path, n = os.path.join(folder, item.name), 1
    while os.path.exists(path):
        n += 1
        path = os.path.join(folder, f"{stem} ({n}){ext}")
    with open(path, "wb") as f:
        f.write(item.data)
    return path


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    items = extract_pdfs(sys.argv[1])
    print(f"{os.path.basename(sys.argv[1])}: PDF 개체 {len(items)}개")
    for i, it in enumerate(items, 1):
        print(f"  {i}. {it.label}  [{it.source}]")
        if len(sys.argv) > 2:
            print("     →", save_pdf(it, sys.argv[2]))
