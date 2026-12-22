# -*- mode: python ; coding: utf-8 -*-
# Empty runtime catalog; no legacy Excel DB is bundled.
import os
from PyInstaller.utils.hooks import collect_all

dnd_datas, dnd_bins, dnd_hidden = collect_all('tkinterdnd2')
a = Analysis(
    ['harness_check.py'], pathex=[], binaries=dnd_bins,
    datas=[('coordinates.py', '.')] + dnd_datas,
    hiddenimports=['review_app', 'pdf_coord_picker', 'review', 'partsdb', 'assembly',
                   'digikey', 'coordio', 'openpyxl', 'excel_pdf', 'olefile',
                   'db_catalog', 'db_provider', 'db_manager', 'db_integration'] + dnd_hidden,
    hookspath=[], runtime_hooks=[],
    excludes=['matplotlib', 'numpy.tests', 'pandas', 'PIL.ImageQt', 'PyQt5', 'PySide6'],
    noarchive=False,
)
pyz = PYZ(a.pure)
exe = EXE(pyz, a.scripts, a.binaries, a.datas, [], name='HarnessCheck',
          debug=False, strip=False, upx=False, console=os.environ.get('HC_CONSOLE') == '1')
