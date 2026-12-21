"""
시험용: PDF 를 OLE 개체로 넣은 엑셀 만들기 (작은 CFB 작성기 포함).

    python tests/make_test_excels.py tests/data

  one_pdf.xlsx   : Acrobat 개체(CONTENTS 스트림) PDF 1개
  multi_pdf.xlsx : 시트 2곳에 PDF 2개 + 같은 PDF 중복 1개 + PDF 아닌 개체(메모.txt) 1개
  no_pdf.xlsx    : 개체 없음
  old.xls        : 옛 형식(OLE 복합 문서) 안 PDF 1개
  broken.xlsx    : 엑셀이 아닌 파일
"""
import struct, sys, zipfile, io, os
from openpyxl import Workbook

END, FREE, FATS = 0xFFFFFFFE, 0xFFFFFFFF, 0xFFFFFFFD

def cfb(streams):
    """streams: [(이름, bytes)] (모두 루트 바로 아래, 4096바이트 이상) → CFB v3 바이트"""
    S = 512
    data_secs, starts = 0, []
    for _n, b in streams:
        assert len(b) >= 4096
        starts.append(1 + data_secs)
        data_secs += -(-len(b) // S)
    nfat = 1
    while (1 + data_secs + nfat) > nfat * 128:
        nfat += 1
    total = 1 + data_secs + nfat
    fat = [FREE] * (nfat * 128)
    fat[0] = END
    for (n, b), st in zip(streams, starts):
        k = -(-len(b) // S)
        for i in range(k):
            fat[st + i] = st + i + 1 if i < k - 1 else END
    fat_ids = list(range(1 + data_secs, total))
    for f in fat_ids:
        fat[f] = FATS
    def entry(name, typ, child=FREE, right=FREE, start=END, size=0):
        nm = name.encode("utf-16-le") + b"\0\0"
        return (nm.ljust(64, b"\0") + struct.pack("<HBB", len(nm), typ, 1) + struct.pack("<III", FREE, right, child)
                + b"\0" * 16 + b"\0" * 4 + b"\0" * 16 + struct.pack("<IIQ", start, size, 0)[:12] )
    ents = [entry("Root Entry", 5, child=1 if streams else FREE)]
    for i, ((n, b), st) in enumerate(zip(streams, starts)):
        right = i + 2 if i + 1 < len(streams) else FREE
        ents.append(entry(n, 2, right=right, start=st, size=len(b)))
    assert len(ents) <= 4
    while len(ents) < 4:
        ents.append(b"\0" * 64 + struct.pack("<HBB", 0, 0, 0) + struct.pack("<III", FREE, FREE, FREE) + b"\0" * 48 + b"\0" * 4)
    ents = [e.ljust(128, b"\0")[:128] for e in ents]
    hdr = (b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 16 + struct.pack("<HHHHH", 0x3E, 3, 0xFFFE, 9, 6) + b"\0" * 6
           + struct.pack("<IIIIIIIII", 0, nfat, 0, 0, 4096, END, 0, END, 0))
    difat = fat_ids + [FREE] * (109 - len(fat_ids))
    hdr += struct.pack("<109I", *difat)
    assert len(hdr) == 512
    body = b"".join(ents)
    for _n, b in streams:
        body += b + b"\0" * (-len(b) % S)
    body += struct.pack(f"<{len(fat)}I", *fat)
    return hdr + body

def pad(pdf):           # 4096 바이트 이상으로 (PDF 끝 뒤 빈 줄은 무시됨)
    return pdf + b"\n" * max(0, 4200 - len(pdf))

def native(label, content):
    body = label.encode("cp949") + b"\0" + b"C:\\tmp\\" + label.encode("cp949") + b"\0" + struct.pack("<HH", 0, 3) \
        + struct.pack("<I", 0) + b"C:\\tmp\\" + label.encode("cp949") + b"\0" + struct.pack("<I", len(content)) + content
    body = struct.pack("<H", 2) + body
    raw = struct.pack("<I", len(body)) + body
    return raw + b"\0" * max(0, 4200 - len(raw))

def xlsx(path, sheets):
    """sheets: [(시트명, [개체 바이트...])]"""
    wb = Workbook(); ws = wb.active; ws.title = sheets[0][0]
    for nm, _ in sheets[1:]:
        wb.create_sheet(nm)
    for ws, (nm, _) in zip(wb.worksheets, sheets):
        ws["A1"] = f"{nm} 시트"
    buf = io.BytesIO(); wb.save(buf)
    zin = zipfile.ZipFile(io.BytesIO(buf.getvalue()))
    zout = zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED)
    k = 0
    for item in zin.infolist():
        d = zin.read(item)
        if item.filename == "[Content_Types].xml" and sum(len(o) for _, o in sheets):
            d = d.replace(b"<Default ", b'<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/><Default ', 1)
        zout.writestr(item, d)
    for si, (nm, objs) in enumerate(sheets, 1):
        rels = []
        for o in objs:
            k += 1
            zout.writestr(f"xl/embeddings/oleObject{k}.bin", o)
            rels.append(f'<Relationship Id="rIdOle{k}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/oleObject{k}.bin"/>')
        if rels:
            zout.writestr(f"xl/worksheets/_rels/sheet{si}.xml.rels",
                          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + "".join(rels) + "</Relationships>")
    zout.close()

if __name__ == "__main__":
    out = sys.argv[1]
    here = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
    r = lambda p: open(os.path.join(here, p), "rb").read()
    s1, s2, s3 = r("sample.pdf"), r("sample2.pdf"), r("sample5.pdf")
    acro = lambda pdf: cfb([("CONTENTS", pad(pdf))])
    xlsx(f"{out}/one_pdf.xlsx", [("도면", [acro(s1)])])
    xlsx(f"{out}/multi_pdf.xlsx", [("표지", []), ("하네스A", [acro(s2), acro(s2)]),
                                  ("하네스B", [cfb([("\x01Ole10Native", native("하네스B 도면.pdf", s3))]),
                                              cfb([("\x01Ole10Native", native("메모.txt", b"hello" * 1000))])])])
    xlsx(f"{out}/no_pdf.xlsx", [("빈 시트", [])])
    open(f"{out}/old.xls", "wb").write(cfb([("Workbook", b"\x09\x08" * 3000), ("CONTENTS", pad(s1))]))
    open(f"{out}/broken.xlsx", "wb").write(b"not an excel file")
    print("ok")
