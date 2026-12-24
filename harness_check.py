"""
하네스 도면 검도 프로그램 (하나로 묶은 실행 파일)
=================================================

    python harness_check.py                      # 도면 검토 화면
    python harness_check.py 도면.pdf|도면.xlsx    # 도면 검토 화면 + 바로 검토 (엑셀이면 안에 든 PDF 개체)
    python harness_check.py --type 특주 [도면.pdf] # 도면 종류를 골라서 시작 (하네스 / 특주 / 공수)
    python harness_check.py --picker [도면.pdf]   # 좌표 수집기
    python harness_check.py review 도면.pdf|폴더  # 글자로 검토 결과 출력 (--type 특주, --debug 가능)
    python harness_check.py db "품번A" ["품번B"]   # 내장 부품·전선 DB 조회 / 두 부품 체결 판정

윈도우용 HarnessCheck.exe 는 이 파일을 PyInstaller 로 묶은 것입니다 (build_exe.bat, .github/workflows/build-windows.yml).
exe 로 실행하면 처음 한 번 부품 DB 엑셀(data/harness_parts_db.xlsx)과 좌표 파일(coordinates.py)을
exe 옆에 복사합니다. 그 파일을 고치면 다음 검토(F5)부터 반영됩니다.
"""
import sys

import apppaths


def db_cli(specs):
    """내장 DB 조회: 하나면 정보, 두 개면 체결 판정."""
    import partsdb
    from assembly import PartRef, check_pair_offline
    d = partsdb.db()
    d.load()
    if d.error:
        sys.exit(d.error)
    print(f"{d.path}: schema={d.schema}, {d.dataset_summary}, 전선 {sum(len(v) for v in d.wires.values())}개")
    refs = []
    for i, spec in enumerate(specs[:2]):
        ref = PartRef("AB"[i], spec, None, db=d.find(spec))
        if not ref.db:
            state, reason = d.lookup_issue(spec)
            ref.error = state + ": " + reason
            if state == "미등록 / 확인 필요":
                ref.wire = d.find_wire(spec)
        refs.append(ref)
        if ref.db:
            print(f"  {spec!r} → {ref.db.label} — {ref.db.summary}")
        elif ref.wire:
            print(f"  {spec!r} → [전선] {ref.wire.label} — {ref.wire.summary}")
        else:
            print(f"  {spec!r} → {ref.error or '내장 DB에 없음'}")
    if len(refs) == 2:
        r = check_pair_offline(*refs)
        if r:
            print("  판정:", {"ok": "기구호환 OK", "ng": "체결 불가", "unknown": "확인 필요"}[r[0]])
            for w in r[1]:
                print("   -", w)
        else:
            print("  판정: 내장 DB로 판정할 근거 없음")


def _utf8_console():
    """윈도우 콘솔에서도 한글이 깨지거나 오류가 나지 않게 (창 프로그램이면 stdout 이 없음)."""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:                              # noqa: BLE001
            pass


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    _utf8_console()
    apppaths.ensure_user_files()

    if argv and argv[0] == "--picker":
        from pdf_coord_picker import PdfCoordPicker
        PdfCoordPicker(argv[1] if len(argv) > 1 else None).mainloop()
        return
    if argv and argv[0] == "review":
        import review
        sys.argv = [sys.argv[0]] + argv[1:]
        review.main()
        return
    if argv and argv[0] == "db":
        db_cli(argv[1:])
        return
    if argv and argv[0] == "--selftest":           # 빌드 확인용: 필요한 부품이 exe 안에 다 있는지
        import excel_pdf  # noqa: F401
        import olefile  # noqa: F401
        import partsdb
        try:
            from tkinterdnd2 import TkinterDnD
            root = TkinterDnD.Tk()                  # tkdnd 라이브러리까지 실제로 불러 봄
            root.withdraw()
            root.destroy()
            dnd = "ok"
        except Exception as e:                      # noqa: BLE001
            dnd = f"없음 ({e})"
        d = partsdb.db()
        d.load()
        if d.error or not d.parts:
            sys.exit(d.error or "부품 DB 비어 있음")
        print(f"selftest: excel=ok dnd={dnd} schema={d.schema} parts={len(d.parts)} wires={sum(len(v) for v in d.wires.values())}")
        if d.etch is not None:
            print(f"dataset={d.etch.dataset_version} facts={d.etch.fact_count} relations={len(d.etch.relations)} staged={len(d.etch.staged_rows)}")
        return
    if argv and argv[0] in ("-h", "--help"):
        print(__doc__)
        return

    dtype = None
    if "--type" in argv:                               # --type 하네스|특주|공수
        i = argv.index("--type")
        dtype = argv[i + 1] if i + 1 < len(argv) else None
        del argv[i:i + 2]
    from review_app import ReviewApp
    ReviewApp(argv[0] if argv else None, dtype).mainloop()


if __name__ == "__main__":
    main()
