"""번호 박스 벡터선 디버그 표시 회귀 테스트 (GUI 창을 열지 않음)."""
import unittest
from types import SimpleNamespace
from unittest.mock import Mock

import pymupdf

from numberbox import find_number_boxes
from partlist import vector_segments
from pdf_viewer import PdfViewer
from review import Overlay


class VectorLineTests(unittest.TestCase):
    def test_debug_lines_are_raw_segments_and_detection_is_unchanged(self):
        with pymupdf.open() as doc:
            page = doc.new_page(width=200, height=150)
            page.draw_rect(pymupdf.Rect(20, 20, 70, 70), color=(0, 0, 0))
            page.insert_text((40, 50), "3", fontsize=12)
            # 화면에서 보이지 않는 흰색 선, 숫자 검색 영역 밖의 선도 추출해야 한다.
            page.draw_line((100, 100), (140, 100), color=(1, 1, 1))
            region = pymupdf.Rect(10, 10, 80, 80)
            H, V = vector_segments(page)
            expected = [(x0, y, x1, y) for y, x0, x1 in H]
            expected += [(x, y0, x, y1) for x, y0, y1 in V]
            before, loose_before = find_number_boxes(page, region)
            debug_lines = []
            after, loose_after = find_number_boxes(page, region, debug_lines=debug_lines)
            self.assertEqual(debug_lines, expected)
            self.assertIn((100, 100, 140, 100), debug_lines)
            self.assertEqual(before, after)
            self.assertEqual(loose_before, loose_after)
            self.assertEqual([b.number for b in after], ["3"])
            self.assertEqual(after[0].rect, pymupdf.Rect(20, 20, 70, 70))

    def test_viewer_draws_lines_under_boxes_and_toggle_hides_only_lines(self):
        with pymupdf.open() as doc:
            page = doc.new_page(width=200, height=150)
            page.set_rotation(90)
            canvas = Mock()
            view = SimpleNamespace(
                canvas=canvas, doc=doc, page=page, page_index=0, zoom=2.0,
                show_references=False, show_vector_lines=True, references=[], highlights=[],
                overlays=[
                    Overlay(0, pymupdf.Rect(20, 20, 70, 70), "#2f9e44", 2),
                    Overlay(0, pymupdf.Rect(20, 20, 70, 20), "#ff8800", 1, kind="vector_line"),
                    Overlay(1, pymupdf.Rect(20, 20, 70, 20), "#ff8800", 1, kind="vector_line"),
                ],
            )
            view.to_canvas = lambda rect: PdfViewer.to_canvas(view, rect)
            PdfViewer.draw_overlays(view)
            canvas.create_line.assert_called_once_with(
                260.0, 40.0, 260.0, 140.0, fill="#ff8800", width=1, tags="ov"
            )
            canvas.create_rectangle.assert_called_once()
            self.assertLess(
                [c[0] for c in canvas.method_calls].index("create_line"),
                [c[0] for c in canvas.method_calls].index("create_rectangle"),
            )
            canvas.reset_mock()
            view.show_vector_lines = False
            PdfViewer.draw_overlays(view)
            canvas.create_line.assert_not_called()
            canvas.create_rectangle.assert_called_once()


if __name__ == "__main__":
    unittest.main()
