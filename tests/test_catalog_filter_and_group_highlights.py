"""Regression tests for catalogue-only exclusions and selection overlays."""
import unittest
from types import SimpleNamespace
from unittest.mock import Mock, call, patch

import pymupdf

import review
from review_app import ReviewApp


HEADER = ["No.", "TYPE", "SPECIFICATION", "MAKER"]


def table_for(records):
    return SimpleNamespace(
        header=HEADER.copy(),
        rows=[dict(zip(HEADER, row)) for row in records],
        row_rects=[pymupdf.Rect(100, 100+i*10, 300, 110+i*10) for i in range(len(records))],
        rect=pymupdf.Rect(100, 90, 300, 100+10*len(records)),
        header_rect=pymupdf.Rect(100, 90, 300, 100),
        row_count=len(records),
        method="vector",
    )


def context(table, boxes=()):
    page = SimpleNamespace(number=2)
    return SimpleNamespace(
        results={review.PART_LIST: SimpleNamespace(data=table),
                 review.PART_NUMBERS: SimpleNamespace(data={"boxes": list(boxes)})},
        page=lambda key: page,
        region=lambda key: (page, table.header_rect),
    )


class CatalogueFilterTests(unittest.TestCase):
    def test_skip_exact_types_and_blank_makers(self):
        for kind in ("명판", "Name Plate", "NAME-PLATE", "LABEL", "LAN Cable",
                     "RF CABLE", "케이블", "전선", "CABLE", "WIRE", "수축 튜브",
                     "HEAT SHRINK TUBE", "Shrinkage Tube", "넘버링", "Numbering Tube",
                     "Marking Tube", "케이블 타이", "Cable Tie"):
            with self.subTest(kind=kind):
                self.assertEqual(review._catalog_skip_reason(kind, "TE"), "TYPE 제외")
        for maker in (None, "", "  ", "-", " - ", "—", "－", "−", "--"):
            self.assertEqual(review._catalog_skip_reason("PIN", maker), "MAKER 공란")
        for kind in ("CABLE GLAND", "GLAND", "CABLE CONNECTOR", "RF CONNECTOR",
                     "CONNECTOR", "PIN", "DUMMY", "FRAME", "BACKSHELL", "HOOD"):
            self.assertEqual(review._catalog_skip_reason(kind, "TE-Connectivity"), "")

    def db(self):
        part = SimpleNamespace(summary="verified", get=lambda key: None)
        return SimpleNamespace(
            load=Mock(), error="", schema="etch_v2", dataset_summary="test DB", path="db.xlsx",
            find=Mock(side_effect=lambda code, maker: None if code == "UNREGISTERED" else part),
            lookup_issue=Mock(return_value=("미등록 / 확인 필요", "missing exact part")),
            find_wire=Mock(return_value=None),
            etch=SimpleNamespace(check_thread_annotation=Mock(return_value=""),
                                 part_status=Mock(return_value="등록 / 필수 사양 확인"),
                                 part_details=Mock(return_value=["verified evidence"])),
        )

    def test_only_catalogue_list_is_filtered(self):
        table = table_for([
            ("01","명판","NP-01","VENDOR"),
            ("02","CONNECTOR","A","TE"),
            ("03","LAN Cable","CABLE-X","ILSAN"),
            ("04","HEAT-SHRINK TUBE","HS","VENDOR"),
            ("05","Numbering Tube","NUM","VENDOR"),
            ("06","PIN","BLANK-MAKER","-"),
            ("07","HOOD","EMPTY-MAKER"," "),
            ("08","CABLE GLAND","GLAND-X","TE"),
            ("09","CABLE CONNECTOR","CABLE-123","TE"),
            ("10","CONTACT","UNREGISTERED","TE"),
            ("11","PIN","DASH-MAKER","—"),
        ])
        ctx = context(table)
        db = self.db()
        with patch("review.find_part_list", return_value=table):
            read = review.check_part_list(ctx)
        self.assertEqual(len(read.table.rows), 11)
        self.assertIs(read.data, table)
        original = [dict(r) for r in table.rows]
        with patch("review.partsdb.db", return_value=db):
            result = review.check_catalog_parts(ctx)
        self.assertEqual(table.rows, original)
        self.assertEqual(db.find.call_args_list, [call("A","TE"), call("GLAND-X","TE"),
                         call("CABLE-123","TE"), call("UNREGISTERED","TE")])
        self.assertEqual(db.lookup_issue.call_args_list, [call("UNREGISTERED","TE")])
        self.assertEqual(db.find_wire.call_args_list, [call("UNREGISTERED","CONTACT")])
        self.assertEqual([r[0] for r in result.table.rows], ["02","08","09","10"])
        self.assertEqual([o.rect for o in result.table.row_overlays],
                         [table.row_rects[i] for i in (1,7,8,9)])
        self.assertEqual(result.table.rows[-1][4], "미등록 / 확인 필요")
        self.assertEqual(len(result.table.row_details), 4)
        self.assertIn("DB 등록 3/4행", result.summary)
        self.assertIn("검색 제외 7행", result.summary)
        self.assertEqual(result.status, "warn")

    def test_all_excluded_not_reported_as_pass(self):
        table = table_for([("1","CABLE","WIRE-X","TE"), ("2","PIN","A","-")])
        db = self.db()
        with patch("review.partsdb.db", return_value=db):
            result = review.check_catalog_parts(context(table))
        db.find.assert_not_called()
        db.find_wire.assert_not_called()
        db.lookup_issue.assert_not_called()
        self.assertEqual(result.table.rows, [])
        self.assertEqual(result.status, "warn")
        self.assertIn("DB 검색 대상 없음", result.summary)
        self.assertIn("검색 제외 2행", result.summary)

    def test_missing_maker_column_is_not_silently_passed(self):
        table = table_for([("1","CONNECTOR","A","TE")])
        table.header.remove("MAKER")
        for row in table.rows:
            del row["MAKER"]
        db = self.db()
        with patch("review.partsdb.db", return_value=db):
            result = review.check_catalog_parts(context(table))
        self.assertEqual(result.status, "warn")
        self.assertIn("MAKER 열", result.summary)
        db.find.assert_not_called()


class GroupPartListHighlightTests(unittest.TestCase):
    def test_group_selection_highlights_exact_number_rows(self):
        # Unsorted Part List, duplicate PN at other No., multiple occurrences
        # of No.2 in the drawing, and one excluded TYPE are all intentional.
        table = table_for([
            ("04","CONNECTOR","SAME-PN","TE"),
            ("(02)","CABLE","WIRE-X","-"),
            ("01","CONNECTOR","SAME-PN","TE"),
            ("03","CONTACT","PIN-X","TE"),
            ("05","PIN","OTHER","TE"),
        ])
        boxes = [SimpleNamespace(number=no, rect=pymupdf.Rect(x,0,x+10,10))
                 for no,x in zip(["1","2","2","3","4","5"], [0,11,22,33,100,111])]
        db = SimpleNamespace(load=lambda: None, schema="etch_v2", error="", path="db.xlsx",
                             parts={}, wires={}, find_wire=lambda *args: None,
                             find=Mock(side_effect=lambda code,maker: SimpleNamespace(part_number=code, summary=code)))
        with patch("review.partsdb.db", return_value=db), \
             patch("review.digikey.client", return_value=SimpleNamespace(configured=False)), \
             patch("review.check_pair", return_value=("ok",["test"])):
            result = review.check_assembly(context(table, boxes))
        self.assertEqual(result.data["groups"], [[0,1,2,3],[4,5]])
        # The DB-list exclusion must not change assembly lookups.
        self.assertIn(call("WIRE-X","-"), db.find.call_args_list)
        self.assertEqual(result.data["pairs"], [(0,1),(1,2),(2,3),(4,5)])
        overlays = result.table.row_extra_overlays
        self.assertEqual([[o.rect for o in group] for group in overlays],
                         [[table.row_rects[i] for i in (1,2,3)],
                          [table.row_rects[i] for i in (0,4)]])
        self.assertTrue(all(o.page == 2 and o.color == "#f08c00" for group in overlays for o in group))
        selection = Mock(return_value=("0",))
        fake = SimpleNamespace(_current_result=lambda: result,
                               table=SimpleNamespace(selection=selection),
                               viewer=SimpleNamespace(set_highlights=Mock()),
                               _write_details=Mock())
        ReviewApp._on_row_select(fake)
        fake.viewer.set_highlights.assert_called_with([result.table.row_overlays[0], *overlays[0]])
        selection.return_value = ("1",)
        ReviewApp._on_row_select(fake)
        fake.viewer.set_highlights.assert_called_with([result.table.row_overlays[1], *overlays[1]])
        selection.return_value = ()
        ReviewApp._on_row_select(fake)
        fake.viewer.set_highlights.assert_called_with([], scroll=False)
        selection.return_value = ("0","1")
        ReviewApp._on_row_select(fake)
        fake.viewer.set_highlights.assert_called_with([*result.table.row_overlays, *overlays[0], *overlays[1]])


if __name__ == "__main__":
    unittest.main()
