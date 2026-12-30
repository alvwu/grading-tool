"""Synthetic regression tests for the alternative teacher workspace."""
import io
import unittest
import zipfile

from openpyxl import load_workbook

import teacher_preview as preview

IDS = ("Student ID", "First Name", "Last Name")


class TeacherPreviewTests(unittest.TestCase):
    def test_grade_summary_uses_export(self):
        data, statuses, _ = preview.grade_export(
            preview.example_frame("Grade transfer"), IDS, preview.DEFAULT, {}, True)
        students, items, sheets = preview.workbook_summary(data)
        self.assertEqual(len(sheets), 5)
        self.assertEqual(students["Total (points)"].tolist(), ["376/401", "249/401", "285/301", "257/401"])
        self.assertEqual(statuses.loc[1, "Exam 2"], "Blank")
        self.assertEqual(statuses.loc[2, "Exam 2"], "Excused")
        self.assertEqual(statuses.loc[3, "Exam 1"], "Recorded")  # numeric zero
        self.assertEqual(items.loc[items["Item / date"] == "Exam 2", "Coverage"].iloc[0], "2/4")
        self.assertEqual(len(preview.student_search(students, "demo-03")), 1)

    def test_grade_per_item_override(self):
        data, _, _ = preview.grade_export(
            preview.example_frame("Grade transfer"), IDS, preview.DEFAULT, {"Exam 1": 120}, False)
        students, _, _ = preview.workbook_summary(data)
        self.assertEqual(students.iloc[0]["Total (points)"], "376/421")

    def test_attendance_chronological_and_coverage(self):
        dates = ["01/13/2027", "01/11/2027", "01/12/2027"]
        data, statuses = preview.attendance_export(preview.example_frame("Attendance"), IDS, dates)
        students, items, sheets = preview.workbook_summary(data)
        self.assertEqual(len(sheets), 5)
        self.assertEqual(students["Days present / total"].tolist(), ["3/3", "2/3", "2/3", "1/3"])
        self.assertEqual(items["Coverage"].tolist(), ["3/4", "3/4", "2/4", "8/12"])
        self.assertEqual(statuses.loc[3, dates[0]], "Missing / invalid")

    def test_attendance_partial_identifiers(self):
        frame = preview.example_frame("Attendance")[["Student ID", "01/13/2027"]]
        data, _ = preview.attendance_export(frame, ("Student ID", None, None), ["01/13/2027"])
        self.assertEqual(len(preview.workbook_summary(data)[0]), 4)

    def test_literal_workbooks_are_not_rewritten(self):
        from app import create_attendance_excel
        frame = preview.example_frame("Attendance")
        original = create_attendance_excel(frame, "Student ID", None, None,
                                            ["01/13/2027", "01/11/2027", "01/12/2027"])
        self.assertEqual(preview.protect_excel(original), original.getvalue())

    def test_formula_and_error_like_inputs_become_literal(self):
        frame = preview.example_frame("Grade transfer")
        frame.loc[0, "Student ID"] = "=1+1"
        frame.loc[1, "First Name"] = "#REF!"
        data, _, _ = preview.grade_export(frame, IDS, preview.DEFAULT, {}, True)
        book = load_workbook(io.BytesIO(data))
        try:
            cells = [c for sheet in book for row in sheet for c in row]
            self.assertFalse(any(c.data_type in ("f", "e") for c in cells))
            self.assertTrue(any(c.value == "=1+1" and c.data_type == "s" for c in cells))
            self.assertTrue(any(c.value == "#REF!" and c.data_type == "s" for c in cells))
        finally:
            book.close()

    def test_template_roundtrip_and_weights(self):
        encoded = preview.template_bytes(preview.DEFAULT)
        self.assertEqual(preview.load_template(io.BytesIO(encoded)), preview.DEFAULT)
        self.assertNotIn(b"DEMO-01", encoded)
        bad = {**preview.DEFAULT, "Other": {"keywords": [], "points": 100, "weight": 1}}
        with self.assertRaises(preview.ReviewError):
            preview.normalize_template(bad)

    def test_reject_duplicate_mapping_and_non_finite(self):
        frame = preview.example_frame("Grade transfer")
        with self.assertRaises(preview.ReviewError):
            preview.grade_export(frame, ("Student ID", "Student ID", "Last Name"), preview.DEFAULT, {}, False)
        frame.loc[0, "Exam 2"] = "1e999"
        with self.assertRaises(preview.ReviewError):
            preview.grade_export(frame, IDS, preview.DEFAULT, {}, False)

    def test_reject_unsafe_zip_and_accept_valid_archive(self):
        raw = io.BytesIO()
        with zipfile.ZipFile(raw, "w") as archive:
            archive.writestr("../unsafe", "synthetic")
        with self.assertRaises(preview.ReviewError):
            preview.check_archive(raw.getvalue())
        raw = io.BytesIO()
        with zipfile.ZipFile(raw, "w") as archive:
            archive.writestr("Index/Tables/sample.iwa", "synthetic")
        preview.check_archive(raw.getvalue())


if __name__ == "__main__":
    unittest.main()
