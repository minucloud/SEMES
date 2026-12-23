# -*- mode: python ; coding: utf-8 -*-
# PyInstaller 설정: 하네스 도면 검도 프로그램을 실행 파일 하나(HarnessCheck)로 묶는다.
#   pyinstaller --noconfirm HarnessCheck.spec      → dist/HarnessCheck.exe (윈도우)
# 부품 DB 엑셀과 좌표 파일을 안에 넣고, 처음 실행할 때 exe 옆으로 복사한다(apppaths.py).
# 환경 변수 HC_CONSOLE=1 이면 글자 출력 창이 있는 버전으로 만든다 (명령줄 review/db 용).
import os

from PyInstaller.utils.hooks import collect_all

block_cipher = None
dnd_datas, dnd_bins, dnd_hidden = collect_all("tkinterdnd2")      # 끌어다 놓기 (tkdnd 라이브러리 포함)

a = Analysis(
    ["harness_check.py"],
    pathex=[],
    binaries=dnd_bins,
    datas=[(os.path.join("data", "harness_parts_db.xlsx"), "data"), (os.path.join("data", "harness_parts_db_legacy.xlsx"), "data"), ("coordinates.py", ".")] + dnd_datas,
    hiddenimports=["review_app", "pdf_coord_picker", "review", "partsdb", "etch_db", "catalog_rules_v3", "catalog_rules_v4", "assembly_catalog_graph", "assembly", "digikey", "coordio", "openpyxl",
                   "excel_pdf", "olefile"] + dnd_hidden,
    hookspath=[],
    runtime_hooks=[],
    excludes=["matplotlib", "numpy.tests", "pandas", "PIL.ImageQt", "PyQt5", "PySide6"],
    noarchive=False,
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="HarnessCheck",
    debug=False,
    strip=False,
    upx=False,
    console=os.environ.get("HC_CONSOLE") == "1",
)
