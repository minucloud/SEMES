"""Assembly UI regression tests; PDF detection and pair rules are not changed."""
import unittest
from types import SimpleNamespace
from unittest.mock import Mock, patch

import pymupdf

import review
from assembly import PartRef


def context():
    codes = ["PN-A", "PN-B", "PN-C", "PN-D", "PN-E", "PN-SINGLE"]
    table = SimpleNamespace(
        header=["No.", "TYPE", "SPECIFICATION", "MAKER"],
        rows=[dict(zip(["No.", "TYPE", "SPECIFICATION", "MAKER"],
                       [str(i+1), "CONNECTOR", code, "MAKER"]))
              for i, code in enumerate(codes)],
    )
    boxes = [SimpleNamespace(number=str(i+1), rect=pymupdf.Rect(x, 0, x+10, 10))
             for i, x in enumerate([0, 11, 22, 100, 111, 250])]
    ctx = SimpleNamespace(
        results={review.PART_LIST: SimpleNamespace(data=table),
                 review.PART_NUMBERS: SimpleNamespace(data={"boxes": boxes})},
        page=lambda _key: SimpleNamespace(number=0),
    )
    return ctx


class GroupDisplayTests(unittest.TestCase):
    def run_group_check(self, ctx, verdicts):
        db = SimpleNamespace(
            load=lambda: None, schema="etch_v2", error="", path="db.xlsx", parts={}, wires={},
            find=lambda code, _maker: SimpleNamespace(part_number=code, summary="Catalogue: " + code),
            find_wire=lambda *_args: None,
        )
        pair = Mock(side_effect=verdicts)
        with patch("review.partsdb.db", return_value=db), \
             patch("review.digikey.client", return_value=SimpleNamespace(configured=False)), \
             patch("review.check_pair", pair):
            result = review.check_assembly(ctx)
        return result, pair

    def test_three_box_chain_one_row_and_only_real_edges(self):
        result, pair = self.run_group_check(
            context(), [("ok", ["A-B permitted"]), ("ng", ["B-C incompatible"]), ("unknown", ["D-E review"])])
        self.assertEqual(result.data["groups"], [[0, 1, 2], [3, 4]])
        self.assertEqual(result.data["pairs"], [(0, 1), (1, 2), (3, 4)])
        self.assertEqual([(x.args[0].no, x.args[1].no) for x in pair.call_args_list],
                         [("1", "2"), ("2", "3"), ("4", "5")])
        self.assertEqual(len(result.table.rows), 2)
        self.assertEqual(result.table.columns, ["묶음", "부품 A", "부품 B", "부품 C", "판정", "사유"])
        self.assertEqual(result.table.rows[0][:5], ["묶음 1", "PN-A", "PN-B", "PN-C", "체결 불가"])
        self.assertEqual(result.table.rows[1][:5], ["묶음 2", "PN-D", "PN-E", "", "확인 필요"])
        self.assertEqual(result.status, "fail")
        self.assertIn("B-C incompatible", result.table.rows[0][-1])
        self.assertNotIn("No.", " ".join(result.table.rows[0][1:4]))
        self.assertIn("B-C incompatible", "\n".join(result.table.row_details[0]))
        self.assertNotIn("D-E review", "\n".join(result.table.row_details[0]))
        self.assertEqual(result.table.row_overlays[0].rect, pymupdf.Rect(-4, -4, 36, 14))
        self.assertEqual(result.table.row_overlays[0].rect, result.overlays[0].rect)
        self.assertNotIn("PN-SINGLE", str(result.table.rows))

    def test_unknown_overrides_ok_and_same_part_occurrences_are_kept(self):
        ctx = context()
        ctx.results[review.PART_LIST].data.rows[1]["SPECIFICATION"] = "PN-A"
        result, _ = self.run_group_check(ctx, [("ok", ["ok"]), ("unknown", ["review"]), ("ok", ["ok"])])
        self.assertEqual(result.status, "warn")
        self.assertEqual(result.table.rows[0][1:5], ["PN-A", "PN-A", "PN-C", "확인 필요"])
        self.assertEqual(result.table.rows[1][4], "기구호환 OK")

    def test_missing_number_remains_in_group(self):
        ctx = context()
        ctx.results[review.PART_LIST].data.rows.pop(2)
        result, pair = self.run_group_check(ctx, [("ok", ["ok"]), ("ok", ["ok"])])
        self.assertEqual(pair.call_count, 2)
        self.assertEqual(result.table.rows[0][1:5], ["PN-A", "PN-B", "품번 미확인", "확인 필요"])
        self.assertIn("part list에 없는 번호", "\n".join(result.table.row_details[0]))

    def test_label_preserves_full_spec_and_internal_number(self):
        ref = PartRef("8", "LONG-UNKNOWN-PART-NUMBER-1234567890", None)
        self.assertEqual(review._assembly_part_name(ref), ref.spec)
        self.assertEqual(ref.no, "8")
        self.assertEqual(review._assembly_column_name(26), "AA")

    def test_selected_group_displays_only_its_details(self):
        from review_app import ReviewApp
        result, _ = self.run_group_check(context(), [("ok", ["A-B"]), ("ng", ["B-C"]), ("unknown", ["D-E"])])
        fake = SimpleNamespace(
            _current_result=lambda: result,
            table=SimpleNamespace(selection=lambda: ("0",)),
            viewer=SimpleNamespace(set_highlights=Mock()),
            _write_details=Mock(),
        )
        ReviewApp._on_row_select(fake)
        fake.viewer.set_highlights.assert_called_once_with([result.table.row_overlays[0]])
        shown = "\n".join(fake._write_details.call_args.args[0])
        self.assertIn("B-C", shown)
        self.assertNotIn("D-E", shown)


class ScrollTests(unittest.TestCase):
    def test_long_table_columns_can_scroll(self):
        import tkinter as tk
        from tkinter import ttk
        from review_app import ReviewApp
        try:
            root = tk.Tk()
        except tk.TclError as exc:
            self.skipTest(f"Tk display unavailable: {exc}")
        try:
            root.geometry("340x200")
            tree = ttk.Treeview(root, show="headings")
            tree.pack(fill=tk.BOTH, expand=True)
            data = review.TableData(["묶음", "부품 A", "부품 B", "부품 C", "판정", "사유"],
                                    [["묶음 1", "A"*40, "B"*40, "C"*40, "확인 필요", "long reason "*30]])
            ReviewApp._fill_table(SimpleNamespace(table=tree), data)
            root.update()
            self.assertFalse(tree.column("c2", "stretch"))
            self.assertGreater(tree.column("c2", "width"), 120)
            self.assertLess(tree.xview()[1], 1.0)
            tree.xview_moveto(1)
            root.update_idletasks()
            self.assertGreater(tree.xview()[0], 0)
            ReviewApp._fill_table(SimpleNamespace(table=tree), data)
            self.assertAlmostEqual(tree.xview()[0], 0.0)
        finally:
            root.destroy()


if __name__ == "__main__":
    unittest.main()
