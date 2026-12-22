"""SEMES: 오프라인 도면 검토, 미등록 품목 수집, 별도 DB 관리창.

python harness_check.py [drawing.pdf|drawing.xlsx]
python harness_check.py --db-manager
python harness_check.py --picker [drawing.pdf]
python harness_check.py review drawing.pdf
python harness_check.py db 제조사품번

새 DB는 data/missing_parts.xlsx에 빈 상태로 생성됩니다. 기존 DB는 불러오지 않습니다.
"""
import json
from pathlib import Path
import sys
import tempfile
import apppaths


def _utf8_console():
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass


def db_selftest():
    from db_catalog import Catalog
    with tempfile.TemporaryDirectory() as tmp:
        catalog = Catalog(Path(tmp) / 'test.xlsx')
        assert catalog.collect([{'spec': 'TEST-001', 'maker': 'TEST'}], 'a' * 64)['added'] == 1
        assert catalog.collect([{'spec': 'TEST-001', 'maker': 'TEST'}], 'a' * 64)['added'] == 0
        assert not catalog.read()['Parts']
    return 'db-workflow=ok'


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    _utf8_console()
    apppaths.ensure_user_files()
    if argv and argv[0] == '--picker':
        from pdf_coord_picker import PdfCoordPicker
        PdfCoordPicker(argv[1] if len(argv) > 1 else None).mainloop()
        return
    if argv and argv[0] == '--db-manager':
        from db_manager import main as manager
        manager()
        return
    if argv and argv[0] == '--db-selftest':
        print(db_selftest())
        return
    if argv and argv[0] == '--selftest':
        import excel_pdf  # noqa: F401
        import olefile  # noqa: F401
        from tkinterdnd2 import TkinterDnD
        root = TkinterDnD.Tk()
        root.withdraw()
        root.destroy()
        print('selftest: excel=ok dnd=ok ' + db_selftest())
        return
    if argv and argv[0] == 'review':
        import review
        from db_integration import install
        install()
        sys.argv = [sys.argv[0]] + argv[1:]
        review.main()
        return
    if argv and argv[0] == 'db':
        from db_catalog import Catalog
        data = Catalog().read()
        for spec in argv[1:]:
            print(json.dumps(Catalog.find(data, spec) or {'mpn': spec, 'status': 'unregistered'}, ensure_ascii=False, indent=2))
        return
    if argv and argv[0] in ('--help', '-h'):
        print(__doc__)
        return
    dtype = None
    if '--type' in argv:
        i = argv.index('--type')
        if i + 1 >= len(argv):
            raise SystemExit('--type 다음에 도면 종류를 입력하세요.')
        dtype = argv[i + 1]
        del argv[i:i + 2]
    from db_integration import app_class
    app_class()(argv[0] if argv else None, dtype).mainloop()


if __name__ == '__main__':
    main()
