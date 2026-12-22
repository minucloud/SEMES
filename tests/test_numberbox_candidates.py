"""Candidate tracing, readable reasons and detail-row selection regression tests."""
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

import pymupdf

import review
from numberbox import CANDIDATES, GLYPH_KEEP, _lines_toward, find_number_boxes
from pdf_viewer import PdfViewer
from review import CheckResult, Overlay, TableData, number_row_selection
from review_app import ReviewApp


class FakePage:
    """Deterministic extracted PDF input; coordinates remain unrotated."""
    number = 0
    rotation = 0

    def __init__(self, rotation=0, words=None):
        self.rotation = rotation
        self.words = words if words is not None else [(45, 45, 55, 55, "3", 0, 0, 0)]

    def get_text(self, *args, **kwargs):
        return self.words

    def get_drawings(self):
        return []

    def get_image_info(self):
        return []


def sample_result(debug, number="3", outcome="없음"):
    return CheckResult(
        "fail", "test", name=review.PART_NUMBERS,
        table=TableData(["No.", "품목", "도면 네모 수", "결과"],
                        [[number, "", "0", outcome]],
                        [Overlay(0, pymupdf.Rect(40, 40, 60, 60))]),
        data={"page": 0, "candidate_debug": debug, "outside_by_no": {}},
    )


def make_view(page, highlights, **options):
    view = SimpleNamespace(
        canvas=Mock(), doc=page.parent, page=page, page_index=0, zoom=2.0,
        show_references=False, show_vector_lines=False, show_red_boxes=False,
        references=[], overlays=[], highlights=highlights,
    )
    for key, value in options.items():
        setattr(view, key, value)
    view.to_canvas = lambda rect: PdfViewer.to_canvas(view, rect)
    return view


class CandidateTraceTests(unittest.TestCase):
    def test_exact_six_nearest_raw_segments_per_direction_and_unchanged_tracing(self):
        page = FakePage()
        positions = [50 + sign * (10 + i) for sign in (-1, 1) for i in range(7)]
        segments = ([(p, 0, 100) for p in positions], [(p, 0, 100) for p in positions])
        plain, loose_plain = find_number_boxes(page, pymupdf.Rect(0, 0, 100, 100), segments)
        debug = {}
        traced, loose_traced = find_number_boxes(page, pymupdf.Rect(0, 0, 100, 100), segments,
                                                candidate_debug=debug)
        self.assertEqual(plain, traced)
        self.assertEqual(loose_plain, loose_traced)
        trace = debug["3"][0]
        near_negative = [(p, [(0, 100)]) for p in range(40, 34, -1)]
        near_positive = [(p, [(0, 100)]) for p in range(60, 66)]
        expected = (near_negative, near_positive, near_negative, near_positive)
        self.assertEqual(trace["directions"], expected)
        self.assertEqual([len(d) for d in expected], [CANDIDATES] * 4)
        self.assertEqual([p for p, _ in expected[0]], [40, 39, 38, 37, 36, 35])
        overlays, _ = number_row_selection(sample_result(debug), [0])
        blue = [o for o in overlays if o.kind == "candidate_line"]
        self.assertEqual(len(blue), 24)
        self.assertTrue(all(o.color == "#0066ff" and o.width == 4 for o in blue))
        orange = {(a, p, b, p) for p, a, b in segments[0]}
        orange.update((p, a, p, b) for p, a, b in segments[1])
        self.assertTrue(all(tuple(o.rect) in orange for o in blue))

    def test_gap_and_reason_use_actual_missing_interval(self):
        debug = {}
        segments = ([(20, 20, 80), (80, 20, 80)], [(20, 20, 80), (80, 35, 80)])
        boxes, loose = find_number_boxes(FakePage(), pymupdf.Rect(0, 0, 100, 100), segments,
                                        candidate_debug=debug)
        self.assertFalse(boxes)
        self.assertEqual(len(loose), 1)
        self.assertEqual(debug["3"][0]["gaps"], [(80, 20, 80, 35)])
        text = "\n".join(debug["3"][0]["reasons"])
        self.assertIn("오른쪽 변(75.0% 연결)", text)
        self.assertIn("90%", text)
        self.assertNotIn("x=", text)
        self.assertNotIn("y=", text)
        overlays, details = number_row_selection(sample_result(debug), [0])
        self.assertEqual([tuple(o.rect) for o in overlays if o.kind == "candidate_gap"],
                         [(80, 20, 80, 35)])
        self.assertIn("자주색 점선", "\n".join(details))

    def test_rotated_direction_names_match_screen(self):
        segments = ([(20, 20, 80), (80, 20, 80)], [(20, 20, 80), (80, 35, 80)])
        for rotation, expected in [(0, "오른쪽"), (90, "아래"), (180, "왼쪽"), (270, "위")]:
            with self.subTest(rotation=rotation):
                debug = {}
                find_number_boxes(FakePage(rotation), pymupdf.Rect(0, 0, 100, 100), segments,
                                  candidate_debug=debug)
                self.assertIn(expected + " 변(75.0% 연결)", "\n".join(debug["3"][0]["reasons"]))

    def test_missing_direction_does_not_invent_line(self):
        debug = {}
        find_number_boxes(FakePage(), pymupdf.Rect(0, 0, 100, 100),
                          ([(20, 20, 80), (80, 20, 80)], [(80, 20, 80)]),
                          candidate_debug=debug)
        trace = debug["3"][0]
        self.assertEqual(trace["directions"][2], [])
        self.assertEqual(trace["gaps"], [])
        self.assertIn("왼쪽", "\n".join(trace["reasons"]))
        self.assertIn("후보가 없음", "\n".join(trace["reasons"]))

    def test_non_crossing_segment_at_same_position_is_not_selected(self):
        debug = {}
        find_number_boxes(FakePage(), pymupdf.Rect(0, 0, 100, 100),
                          ([(20, 10, 30), (20, 45, 80), (80, 10, 80)],
                           [(10, 20, 80), (80, 20, 80)]), candidate_debug=debug)
        overlays, _ = number_row_selection(sample_result(debug), [0])
        top = [tuple(o.rect) for o in overlays if o.kind == "candidate_line" and o.rect.y0 == o.rect.y1 == 20]
        self.assertEqual(top, [(45, 20, 80, 20)])
        self.assertNotIn((10, 20, 80, 20), top)

    def test_distant_parallel_lines_cannot_shift_number_box(self):
        # 멀리 떨어진 선도 예전 전역 병합에서는 좌표를 평균 내어 실제 박스를 이동시켰다.
        debug, orange = {}, []
        segments = ([(20, 20, 80), (21, 110, 150), (22, 160, 190), (80, 20, 80)],
                    [(20, 20, 80), (21, 110, 150), (22, 160, 190), (80, 20, 80)])
        boxes, loose = find_number_boxes(FakePage(), pymupdf.Rect(0, 0, 100, 100), segments,
                                        candidate_debug=debug, debug_lines=orange)
        self.assertFalse(loose)
        self.assertEqual(len(boxes), 1)
        self.assertEqual(boxes[0].rect, pymupdf.Rect(20, 20, 80, 80))
        overlays, _ = number_row_selection(sample_result(debug, outcome="있음"), [0])
        blue = [tuple(o.rect) for o in overlays if o.kind == "candidate_line"]
        self.assertCountEqual(blue, [(20, 20, 80, 20), (20, 80, 80, 80),
                                     (20, 20, 20, 80), (80, 20, 80, 80)])
        self.assertTrue(set(blue).issubset(set(orange)))

    def test_split_side_cannot_become_one_full_side(self):
        # 두 구간의 간격이 1pt여도 합쳐서 하나의 변으로 인정하면 안 된다.
        debug, orange = {}, []
        segments = ([(20, 20, 80), (80, 20, 80)],
                    [(20, 20, 80), (80, 20, 49.5), (80, 50.5, 80)])
        boxes, loose = find_number_boxes(FakePage(), pymupdf.Rect(0, 0, 100, 100), segments,
                                        candidate_debug=debug, debug_lines=orange)
        self.assertFalse(boxes)
        self.assertEqual(len(loose), 1)
        self.assertEqual(debug["3"][0]["directions"][3],
                         [(80, [(20, 49.5)]), (80, [(50.5, 80)])])
        overlays, _ = number_row_selection(sample_result(debug), [0])
        blue = [tuple(o.rect) for o in overlays if o.kind == "candidate_line"]
        self.assertIn((80, 20, 80, 49.5), blue)
        self.assertIn((80, 50.5, 80, 80), blue)
        self.assertNotIn((80, 20, 80, 80), blue)
        self.assertTrue(set(blue).issubset(set(orange)))

    def test_overlapping_segments_at_same_position_stay_independent(self):
        segments = [(20, 10, 65), (20, 40, 90)]
        self.assertEqual(_lines_toward(segments, 50, 50, -1, 10 * GLYPH_KEEP),
                         [(20, [(10, 65)]), (20, [(40, 90)])])

    def test_multiple_occurrences_and_missing_number_are_kept_separate(self):
        debug = {}
        page = FakePage(words=[(10, 10, 20, 20, "3", 0, 0, 0), (60, 60, 70, 70, "3", 1, 0, 0)])
        find_number_boxes(page, pymupdf.Rect(0, 0, 100, 100), ([], []), candidate_debug=debug)
        self.assertEqual(len(debug["3"]), 2)
        result = sample_result(debug)
        overlays, details = number_row_selection(result, [0, 0])
        self.assertEqual(len([o for o in overlays if o.kind == "candidate_target"]), 2)
        self.assertIn("No.3(2)", "\n".join(details))
        result.table.rows.append(["9", "", "0", "없음"])
        result.table.row_overlays.append(Overlay(0, pymupdf.Rect(10, 100, 30, 120)))
        overlays, details = number_row_selection(result, [1])
        self.assertFalse(any(o.kind == "candidate_line" for o in overlays))
        self.assertIn("숫자 글자가 없어", "\n".join(details))

    def test_number_rows_stay_aligned_after_two_failed_occurrences(self):
        with pymupdf.open() as doc:
            page = doc.new_page(width=240, height=240)
            page.insert_text((20, 40), "1", fontsize=12)
            page.insert_text((80, 90), "1", fontsize=12)
            page.draw_rect(pymupdf.Rect(150, 20, 200, 70))
            page.insert_text((170, 50), "2", fontsize=12)
            table = SimpleNamespace(header=["No.", "Type"], rect=pymupdf.Rect(0, 180, 240, 240),
                                    rows=[{"No.": "1", "Type": "A"}, {"No.": "2", "Type": "B"}],
                                    row_rects=[pymupdf.Rect(0, 180, 240, 200), pymupdf.Rect(0, 200, 240, 220)])
            ctx = SimpleNamespace(page=lambda key: page, results={
                review.PART_LIST: CheckResult("ok", "", data=table),
                review.REGIONS: CheckResult("ok", "", data={"drawing": pymupdf.Rect(0, 0, 240, 160)}),
            })
            result = review.check_part_numbers(ctx)
            self.assertEqual(len(result.table.row_overlays), len(result.table.rows))
            self.assertEqual(len(result.table.rows), 2)
            self.assertEqual(result.table.row_overlays[1].label, "No.2")
            self.assertEqual(result.table.row_overlays[1].color, "#2f9e44")
            overlays, details = number_row_selection(result, [1])
            self.assertIn("No.2(1)", "\n".join(details))
            self.assertNotIn("No.1(", "\n".join(details))
            self.assertTrue(any(o.kind == "candidate_line" for o in overlays))

    def test_outside_region_and_blank_number_have_readable_details(self):
        result = sample_result({})
        result.data["outside_by_no"]["3"] = [pymupdf.Rect(100, 100, 110, 110)]
        overlays, details = number_row_selection(result, [0])
        self.assertEqual(overlays[0].kind, "candidate_target")
        self.assertIn("영역 밖", "\n".join(details))
        self.assertFalse(any(o.kind == "candidate_line" for o in overlays))
        result.table.rows[0][0] = ""
        _, details = number_row_selection(result, [0])
        self.assertIn("번호 칸이 비어", "\n".join(details))
        self.assertEqual(number_row_selection(result, [-1, 5]), ([], []))


class CandidateViewerTests(unittest.TestCase):
    def test_blue_and_gap_keep_color_with_red_or_orange_hidden_at_all_rotations(self):
        for rotation in (0, 90, 180, 270):
            with self.subTest(rotation=rotation), pymupdf.open() as doc:
                page = doc.new_page(width=200, height=150)
                page.set_rotation(rotation)
                blue = Overlay(0, pymupdf.Rect(20, 20, 70, 20), "#0066ff", 4, kind="candidate_line")
                gap = Overlay(0, pymupdf.Rect(80, 20, 80, 35), "#c026d3", 3, kind="candidate_gap")
                other_page = Overlay(1, blue.rect, blue.color, 4, kind="candidate_line")
                view = make_view(page, [blue, gap, other_page])
                PdfViewer.draw_overlays(view)
                calls = view.canvas.create_line.call_args_list
                self.assertEqual(len(calls), 2)
                for call, overlay in zip(calls, (blue, gap)):
                    self.assertEqual(call.args, view.to_canvas(overlay.rect))
                    self.assertEqual(call.kwargs["fill"], overlay.color)
                    self.assertEqual(call.kwargs["width"], overlay.width)
                self.assertNotIn("dash", calls[0].kwargs)
                self.assertEqual(calls[1].kwargs["dash"], (6, 4))
                view.canvas.create_rectangle.assert_not_called()

    def test_new_selection_replaces_previous_highlights_and_empty_clears(self):
        view = SimpleNamespace(doc=None, highlights=[], draw_overlays=Mock())
        a = Overlay(0, pymupdf.Rect(20, 20, 70, 20), "#0066ff", 4, kind="candidate_line")
        b = Overlay(0, pymupdf.Rect(30, 40, 80, 40), "#0066ff", 4, kind="candidate_line")
        PdfViewer.set_highlights(view, [a], scroll=False)
        PdfViewer.set_highlights(view, [b], scroll=False)
        self.assertEqual(view.highlights, [b])
        PdfViewer.set_highlights(view, [], scroll=False)
        self.assertEqual(view.highlights, [])


class CandidateUiTests(unittest.TestCase):
    def result(self):
        debug = {}
        find_number_boxes(FakePage(), pymupdf.Rect(0, 0, 100, 100),
                          ([(20, 20, 80), (80, 20, 80)], [(20, 20, 80), (80, 35, 80)]),
                          candidate_debug=debug)
        return sample_result(debug)

    def test_row_click_updates_lines_and_reasons_deselection_clears_them(self):
        result = self.result()
        app = SimpleNamespace(_current_result=lambda: result, table=Mock(), viewer=Mock(),
                              _show_details=Mock(), results=[result])
        app.table.selection.return_value = ("0",)
        ReviewApp._on_row_select(app)
        self.assertTrue(any(o.kind == "candidate_line" for o in app.viewer.set_highlights.call_args.args[0]))
        self.assertIn("오른쪽 변(75.0% 연결)", "\n".join(app._show_details.call_args.args[0]))
        app.table.selection.return_value = ()
        ReviewApp._on_row_select(app)
        app.viewer.set_highlights.assert_called_with(result.overlays[:1], scroll=False)
        app._show_details.assert_called_with([result.summary, ""] + result.details)

    def test_part_list_row_selects_matching_number_not_same_table_index(self):
        numbered = self.result()
        listed = CheckResult("ok", "", name=review.PART_LIST,
                             table=TableData(["Type", "No."], [["A", "03"]],
                                             [Overlay(0, pymupdf.Rect(0, 100, 100, 120))]))
        app = SimpleNamespace(_current_result=lambda: listed, table=Mock(), viewer=Mock(),
                              _show_details=Mock(), results=[listed, numbered])
        app.table.selection.return_value = ("0",)
        ReviewApp._on_row_select(app)
        self.assertTrue(any(o.kind == "candidate_line" for o in app.viewer.set_highlights.call_args.args[0]))
        self.assertIn("[No.3]", "\n".join(app._show_details.call_args.args[0]))

    def test_switching_check_replaces_candidate_highlights(self):
        result = CheckResult("ok", "summary", name="other", overlays=[Overlay(0, pymupdf.Rect(0, 0, 50, 50))])
        app = SimpleNamespace(_current_result=lambda: result, detail_title=Mock(),
                              _fill_table=Mock(), _show_details=Mock(), viewer=Mock())
        ReviewApp._on_check_select(app)
        app.viewer.set_highlights.assert_called_once_with(result.overlays[:1])

    def test_real_tk_review_selection_and_pdf_render(self):
        # Windows CI exercises real Tk and the rendered PDF, not only a mocked canvas.
        try:
            app = ReviewApp(drawing_type="harness")
        except Exception as error:
            import tkinter
            if isinstance(error, tkinter.TclError) and "display" in str(error).lower():
                self.skipTest("No graphical display in this environment.")
            raise
        app.withdraw()
        try:
            result = self.result()
            with tempfile.TemporaryDirectory() as tmp:
                path = Path(tmp) / "sample.pdf"
                with pymupdf.open() as doc:
                    p = doc.new_page(width=200, height=150)
                    p.insert_text((45, 55), "3")
                    doc.save(path)
                try:
                    with patch("review_app.review.run_review", return_value=[result]), \
                         patch("review_app.review.reference_overlays", return_value=[]):
                        app.open_pdf(str(path))
                        app.run_review()
                        app.viewer.render()
                        app.table.selection_set("0")
                        app._on_row_select()
                        blue = [item for item in app.viewer.canvas.find_withtag("ov")
                                if app.viewer.canvas.type(item) == "line" and
                                app.viewer.canvas.itemcget(item, "fill") == "#0066ff"]
                        self.assertTrue(blue)
                        self.assertIn("오른쪽 변", app.details.get("1.0", "end"))
                        app.table.selection_remove("0")
                        app._on_row_select()
                        self.assertFalse(any(app.viewer.canvas.type(item) == "line" and
                                             app.viewer.canvas.itemcget(item, "fill") == "#0066ff"
                                             for item in app.viewer.canvas.find_withtag("ov")))
                finally:
                    # Windows cannot remove an open PDF when the temp directory exits.
                    if app.doc is not None:
                        app.doc.close()
                        app.doc = None
                        app.viewer.doc = None
        finally:
            app._on_close()


if __name__ == "__main__":
    unittest.main()
