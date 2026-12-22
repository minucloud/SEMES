"""Explicit DB adapters. Original PDF geometry functions are not modified."""
from db_catalog import Catalog, CatalogError, digest, text

COLLECTION = '미등록 품목 수집'


def table_items(table):
    def column(*names):
        return next((i for i, h in enumerate(table.header) if any(n in str(h).upper() for n in names)), None)
    spec = column('SPEC', '사양', '규격')
    maker = column('MAKER', 'MANUFACTURER', '제조사')
    kind = column('TYPE', '품목')
    if spec is None:
        raise CatalogError('Specification 열이 없습니다. Part list 제목 행을 확인하세요. 잘못 읽은 품목은 수집하지 않았습니다.')
    out = []
    for row in table.rows:
        values = list(row.values())
        def at(i):
            return text(values[i]) if i is not None and i < len(values) else ''
        out.append({'spec': at(spec), 'maker': at(maker), 'kind': at(kind)})
    return out


def install(catalog=None):
    import review
    from assembly import adjacent_pairs, groups_from_pairs, union_rect
    from numberbox import norm_no
    catalog = catalog or Catalog()

    def collect(ctx):
        pl = ctx.results.get(review.PART_LIST)
        if not pl or not pl.data:
            return review.CheckResult('warn', '품목 표를 읽지 못해 수집을 건너뛰었습니다.')
        result = catalog.collect(table_items(pl.data), digest(ctx.doc, ctx.pdf_path))
        return review.CheckResult('warn' if result['missing'] else 'ok',
            f"미등록 {result['missing']}개 / 신규 {result['added']}개",
            details=[str(catalog.path), '검토 중에는 온라인 조회를 하지 않습니다. DB 관리창에서 업데이트를 눌러주세요.'], data=result)

    def assembly(ctx):
        pl, nb = ctx.results.get(review.PART_LIST), ctx.results.get(review.PART_NUMBERS)
        if not pl or not pl.data or not nb or not nb.data:
            return review.CheckResult('warn', '품목 표 / 번호 박스를 먼저 확인하세요.')
        items, mapping = table_items(pl.data), {}
        col = review._no_column(pl.data.header)
        for row, item in zip(pl.data.rows, items):
            values = list(row.values())
            no = norm_no(values[col]) if col < len(values) else ''
            if no not in mapping:
                mapping[no] = item
            elif mapping[no] != item:
                mapping[no] = None  # Conflicting duplicate item numbers are ambiguous.
        boxes = nb.data['boxes']
        pairs = adjacent_pairs(boxes)
        if not pairs:
            return review.CheckResult('ok', '맞닿은 번호 박스 조합이 없습니다.')
        groups = groups_from_pairs(len(boxes), pairs)
        group_of = {i: n for n, group in enumerate(groups, 1) for i in group}
        data, rows, overlays = catalog.read(), [], []
        counts = {'ok': 0, 'ng': 0, 'unknown': 0}
        labels = {'ok': '기계적 결합 확인', 'ng': '결합 불가', 'unknown': '판정 보류'}
        colors = {'ok': '#2f9e44', 'ng': '#e03131', 'unknown': '#e67700'}
        pn = ctx.page(review.PART_LIST_KEY).number
        for i, j in sorted(pairs):
            a, b = mapping.get(boxes[i].number), mapping.get(boxes[j].number)
            verdict, why = catalog.pair(a, b, data) if a and b else ('unknown', ['품번이 누락되었거나 중복 번호의 사양이 충돌합니다.'])
            if verdict == 'unknown':
                why.insert(0, '품번 등록과 출처가 있는 결합 관계 승인이 필요합니다.')
            counts[verdict] += 1
            rows.append([str(group_of[i]), f"No.{boxes[i].number} {a['spec'] if a else '?'}", f"No.{boxes[j].number} {b['spec'] if b else '?'}", labels[verdict], ' / '.join(why)])
            overlays.append(review.Overlay(pn, union_rect([boxes[i].rect, boxes[j].rect]) + (-3, -3, 3, 3), colors[verdict], 3, labels[verdict]))
        return review.CheckResult('fail' if counts['ng'] else 'warn' if counts['unknown'] else 'ok',
            f"결합 확인 {counts['ok']} / 불가 {counts['ng']} / 보류 {counts['unknown']}",
            details=[str(catalog.path), '사양 저장과 결합 승인은 별개입니다. 같은 시리즈라는 이유만으로 OK를 내리지 않습니다.',
                     '기계적 결합 확인은 전압/전류/환경 적합성 인증이 아닙니다.'], overlays=overlays,
            table=review.TableData(['묶음', '부품 A', '부품 B', '판정', '사유'], rows, overlays))

    checks = []
    for name, fn, types in review.CHECKS:
        if name == COLLECTION:
            continue
        checks.append((name, assembly if name == review.ASSEMBLY else fn, types))
        if name == review.PART_LIST:
            checks.append((COLLECTION, collect, ('harness',)))
    review.CHECKS[:] = checks
    return catalog


def collect_file(path, catalog):
    """Standalone collector; no full legacy assembly check and no network."""
    import review
    import excel_pdf
    import pymupdf
    result = []
    def process(doc, local_path):
        review.reload_coordinates()
        pl = review.check_part_list(review.ReviewContext(doc, local_path))
        if pl.data is None:
            raise CatalogError(pl.summary)
        result.append(catalog.collect(table_items(pl.data), digest(doc, local_path)))
    if excel_pdf.is_excel(path):
        items = excel_pdf.extract_pdfs(path)
        if not items:
            raise CatalogError('엑셀에 첨부 PDF가 없습니다. 사양 자료는 입력 양식을 사용하세요.')
        for item in items:
            with pymupdf.open(stream=item.data, filetype='pdf') as doc:
                process(doc, '')
    else:
        with pymupdf.open(path) as doc:
            process(doc, path)
    return result


def app_class():
    """Load Tk only for UI execution. The legacy direct entry points are unchanged."""
    from review_app import ReviewApp
    from db_manager import Manager, open_local
    from tkinter import messagebox
    class ManagedApp(ReviewApp):
        def __init__(self, *args, **kwargs):
            self.catalog = install()
            self.db_window = None
            super().__init__(*args, **kwargs)

        def _build_ui(self):
            super()._build_ui()
            self.harness_tools[1].configure(text='DB 관리 / 업데이트', command=self.open_manager)

        def open_manager(self):
            if self.db_window is not None and self.db_window.winfo_exists():
                self.db_window.lift()
            else:
                self.db_window = Manager(self, self.catalog)

        def open_db_excel(self):
            try:
                self.catalog.read()
                open_local(self.catalog.path)
            except Exception as exc:
                messagebox.showerror('DB', str(exc), parent=self)

        def _on_close(self):
            if self.db_window is not None and self.db_window.winfo_exists() and self.db_window.busy:
                self.db_window.close()
                return
            super()._on_close()
    return ManagedApp
