import contextlib
import io
import json
import tempfile
import unittest
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import openpyxl
import xlsxwriter
from make_samples import make_samples
from PIL import Image

from xlsx_drawing_check import Item, compare, inventory
from xlsx_drawing_check.cli import main
from xlsx_drawing_check.inspect import MC, PKG, RID, S, X

SAMPLES = Path(__file__).resolve().parents[1] / "xlsx_drawing_check" / "samples"
DRAWING = "xl/drawings/drawing1.xml"
SHEET = "xl/worksheets/sheet1.xml"
SHEET_RELS = "xl/worksheets/_rels/sheet1.xml.rels"
CHART = Item("Plan", "chart", "")
SHAPE = Item("Plan", "shape", "TextBox 2")


def contents(source):
    with ZipFile(source) as book:
        return {name: book.read(name) for name in book.namelist()}


class RetentionTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.tmp = Path(directory.name)
        self.before = SAMPLES / "before.xlsx"
        self.after = SAMPLES / "after.xlsx"

    def rewrite(self, parts):
        dst = self.tmp / "changed.xlsx"
        with ZipFile(dst, "w") as book:
            for path, data in parts.items():
                book.writestr(path, data)
        return dst

    def test_real_roundtrip_changes_value_loses_shape_keeps_chart(self):
        make_samples(self.tmp)
        before = self.tmp / "before.xlsx"
        after = self.tmp / "after.xlsx"
        for path, value in ((before, 3), (after, 4)):
            wb = openpyxl.load_workbook(path, read_only=True)
            try:
                self.assertEqual(wb["Plan"]["A2"].value, value)
            finally:
                wb.close()
        self.assertEqual(inventory(before), {CHART: 1, SHAPE: 1})
        self.assertEqual(inventory(after), {CHART: 1})
        result = compare(inventory(before), inventory(after))
        self.assertEqual(result, compare(inventory(self.before), inventory(self.after)))
        self.assertEqual(result["matched"], 1)
        self.assertEqual(
            result["missing"],
            [{"sheet": "Plan", "kind": "shape", "identity": "TextBox 2", "before": 1, "after": 0}],
        )

    def test_identity_independent_of_part_names_and_rids(self):
        parts = contents(self.before)
        parts["xl/drawings/another.xml"] = parts.pop(DRAWING)
        parts["xl/drawings/_rels/another.xml.rels"] = parts.pop(
            "xl/drawings/_rels/drawing1.xml.rels"
        )
        parts[SHEET] = parts[SHEET].replace(b"rId1", b"custom7")
        parts[SHEET_RELS] = (
            parts[SHEET_RELS]
            .replace(b"rId1", b"custom7")
            .replace(b"../drawings/drawing1.xml", b"/xl/drawings/another.xml")
        )
        self.assertEqual(inventory(self.before), inventory(self.rewrite(parts)))

    def test_unreferenced_drawing_parts_are_ignored(self):
        parts = contents(self.before)
        xml = ET.fromstring(parts[SHEET])
        xml.remove(xml.find(S + "drawing"))
        parts[SHEET] = ET.tostring(xml)
        self.assertEqual(inventory(self.rewrite(parts)), {})

    def test_shared_names_count_each_placement(self):
        parts = contents(self.before)
        xml = ET.fromstring(parts[DRAWING])
        xml.append(xml[-1])
        parts[DRAWING] = ET.tostring(xml)
        items = inventory(self.rewrite(parts))
        self.assertEqual(items[SHAPE], 2)
        result = compare(items, inventory(self.before))
        self.assertEqual(result["missing"][0]["before"], 2)
        self.assertEqual(result["missing"][0]["after"], 1)
        self.assertEqual(compare(inventory(self.before), items)["missing"], [])

    def test_group_and_named_connector(self):
        parts = contents(self.before)
        drawing = ET.fromstring(parts[DRAWING])
        anchor = drawing[-1]
        shape = anchor.find(X + "sp")
        anchor.remove(shape)
        group = ET.SubElement(anchor, X + "grpSp")
        props = ET.SubElement(group, X + "nvGrpSpPr")
        ET.SubElement(props, X + "cNvPr", name="Flow")
        group.append(shape)
        connector = ET.SubElement(group, X + "cxnSp")
        props = ET.SubElement(connector, X + "nvCxnSpPr")
        ET.SubElement(props, X + "cNvPr", name="Link")
        parts[DRAWING] = ET.tostring(drawing)
        self.assertEqual(
            inventory(self.rewrite(parts)),
            {
                SHAPE: 1,
                CHART: 1,
                Item("Plan", "group", "Flow"): 1,
                Item("Plan", "connector", "Link"): 1,
            },
        )

    def image_book(self, color):
        file = self.tmp / (color + ".xlsx")
        image = io.BytesIO()
        Image.new("RGB", (5, 5), color).save(image, format="PNG")
        with xlsxwriter.Workbook(file) as book:
            for title in ("Front", "Back"):
                sheet = book.add_worksheet(title)
                for cell in ("B2", "B5"):
                    sheet.insert_image(cell, "icon.png", {"image_data": image})
        return file

    def test_changed_images_at_same_count_are_reported_by_sheet(self):
        a, b = self.image_book("red"), self.image_book("blue")
        baseline = inventory(a)
        self.assertEqual(len(baseline), 2)
        result = compare(baseline, inventory(b))
        self.assertEqual((result["before"], result["after"], result["matched"]), (4, 4, 0))
        self.assertEqual([r["sheet"] for r in result["missing"]], ["Back", "Front"])
        self.assertTrue(all(r["kind"] == "picture" and r["before"] == 2 for r in result["missing"]))

    def test_sheet_rename_requires_review(self):
        parts = contents(self.before)
        path = "xl/workbook.xml"
        parts[path] = parts[path].replace(b'name="Plan"', b'name="Draft"')
        report = compare(inventory(self.before), inventory(self.rewrite(parts)))
        self.assertEqual(report["matched"], 0)

    def test_missing_linked_chart_is_inconclusive(self):
        parts = contents(self.before)
        del parts["xl/charts/chart1.xml"]
        with self.assertRaisesRegex(ValueError, "missing package part"):
            inventory(self.rewrite(parts))

    def test_external_drawing_rejected(self):
        parts = contents(self.before)
        root = ET.fromstring(parts[SHEET_RELS])
        root.find(PKG + "Relationship").set("TargetMode", "External")
        parts[SHEET_RELS] = ET.tostring(root)
        with self.assertRaisesRegex(ValueError, "relationship"):
            inventory(self.rewrite(parts))

    def test_missing_rid_is_inconclusive(self):
        parts = contents(self.before)
        xml = ET.fromstring(parts[SHEET])
        del xml.find(S + "drawing").attrib[RID + "id"]
        parts[SHEET] = ET.tostring(xml)
        with self.assertRaisesRegex(ValueError, "relationship"):
            inventory(self.rewrite(parts))

    def test_alternate_content_is_inconclusive(self):
        parts = contents(self.before)
        root = ET.fromstring(parts[DRAWING])
        ET.SubElement(root, MC + "AlternateContent")
        parts[DRAWING] = ET.tostring(root)
        with self.assertRaisesRegex(ValueError, "AlternateContent"):
            inventory(self.rewrite(parts))

    def test_plain_workbook_is_a_valid_empty_baseline(self):
        empty = self.tmp / "empty.xlsx"
        with xlsxwriter.Workbook(empty) as book:
            book.add_worksheet().write("A1", "ok")
        self.assertEqual(inventory(empty), {})
        report = compare(inventory(empty), inventory(self.after))
        self.assertEqual(report["missing"], [])
        self.assertEqual(report["before"], 0)

    def test_cli_exit_codes_and_json(self):
        for left, right, expected in (
            (self.before, self.after, 1),
            (self.before, self.before, 0),
            (self.after, self.before, 0),
        ):
            with self.subTest(expected=expected), contextlib.redirect_stdout(io.StringIO()) as out:
                self.assertEqual(main(["compare", str(left), str(right), "--json"]), expected)
                self.assertEqual(bool(json.loads(out.getvalue())["missing"]), expected == 1)
        with contextlib.redirect_stderr(io.StringIO()) as err:
            self.assertEqual(main(["compare", str(self.before), str(self.tmp / "absent.xlsx")]), 2)
            self.assertTrue(err.getvalue())

    def test_cli_inspect_and_demo(self):
        with contextlib.redirect_stdout(io.StringIO()) as out:
            self.assertEqual(main(["inspect", str(self.before)]), 0)
            self.assertEqual({r["kind"] for r in json.loads(out.getvalue())}, {"shape", "chart"})
        with contextlib.redirect_stdout(io.StringIO()) as out:
            self.assertEqual(main(["demo"]), 0)
            self.assertIn("Matched 1 of 2", out.getvalue())

    def test_unreadable_zip_exits_two(self):
        invalid = self.tmp / "broken.xlsx"
        invalid.write_bytes(b"plain text")
        with contextlib.redirect_stderr(io.StringIO()):
            self.assertEqual(main(["inspect", str(invalid)]), 2)

    def test_control_counts_partition_edits_with_repeated_names(self):
        before = Counter({SHAPE: 5, CHART: 1})
        after = Counter({SHAPE: 1})
        control = Counter({SHAPE: 3, CHART: 1})
        rows = compare(before, after, control)["missing"]
        self.assertEqual(
            [(r["also_missing_in_control"], r["only_missing_in_edit"]) for r in rows],
            [(0, 1), (2, 2)],
        )
        row = compare(before, after, Counter())["missing"][1]
        self.assertEqual((row["also_missing_in_control"], row["only_missing_in_edit"]), (4, 0))

    def test_preflight_on_disk_preserves_source_bytes(self):
        original = self.before.read_bytes()
        with contextlib.redirect_stdout(io.StringIO()) as out:
            self.assertEqual(main(["probe", str(self.before), "--json"]), 1)
            report = json.loads(out.getvalue())
            self.assertEqual(report["missing"][0]["identity"], "TextBox 2")
            self.assertIn("openpyxl", report["control_writer"])
        self.assertEqual(self.before.read_bytes(), original)

    def test_real_writer_loss_and_independent_sheet_deletion(self):
        workbook = openpyxl.load_workbook(self.before)
        workbook.create_sheet("Replacement")
        del workbook["Plan"]
        output = self.tmp / "removed-sheet.xlsx"
        workbook.save(output)
        workbook.close()
        with contextlib.redirect_stdout(io.StringIO()) as out:
            code = main(["compare", str(self.before), str(output), "--probe-openpyxl", "--json"])
            self.assertEqual(code, 1)
            rows = json.loads(out.getvalue())["missing"]
            self.assertEqual(
                [
                    (r["kind"], r["also_missing_in_control"], r["only_missing_in_edit"])
                    for r in rows
                ],
                [("chart", 0, 1), ("shape", 1, 0)],
            )

    def test_generated_and_user_supplied_control(self):
        for flag in (["--probe-openpyxl"], ["--control", str(self.after)]):
            with self.subTest(flag=flag), contextlib.redirect_stdout(io.StringIO()) as out:
                self.assertEqual(
                    main(["compare", str(self.before), str(self.after), "--json", *flag]), 1
                )
                row = json.loads(out.getvalue())["missing"][0]
                self.assertEqual(
                    (row["also_missing_in_control"], row["only_missing_in_edit"]), (1, 0)
                )

    def test_control_does_not_excuse_a_missing_object(self):
        with contextlib.redirect_stdout(io.StringIO()) as out:
            self.assertEqual(
                main(
                    [
                        "compare",
                        str(self.before),
                        str(self.after),
                        "--control",
                        str(self.before),
                        "--json",
                    ]
                ),
                1,
            )
            row = json.loads(out.getvalue())["missing"][0]
            self.assertEqual((row["also_missing_in_control"], row["only_missing_in_edit"]), (0, 1))
