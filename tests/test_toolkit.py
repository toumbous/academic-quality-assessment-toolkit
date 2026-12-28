import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook
from pypdf import PdfReader

from quality_toolkit.ai import aggregate_payload, generate_commentary
from quality_toolkit.core import (
    ExportError, Question, Semester, available_mean, combine_teacher_sections,
    load_semesters, normalize_6_to_5, parse_course_rows, parse_rating_block, read_first_sheet,
)
from quality_toolkit.demo import create_demo, make_rows, write_fixture
from quality_toolkit.pipeline import run_pipeline


class CalculationTests(unittest.TestCase):
    def test_scale_conversion(self):
        for raw, expected in [(1, 1), (6, 5), (3.5, 3)]:
            self.assertAlmostEqual(normalize_6_to_5(raw), expected)

    def test_weighted_frequency_mean_and_exclusions(self):
        rows = [[f"{i} ({i})", n] for i, n in enumerate([0,1,2,3,3], 1)]
        rows += [["No answer", 1], ["Not shown", 0]]
        self.assertAlmostEqual(parse_rating_block(rows, 10), 35/9)

    def test_six_point_weighted_mean(self):
        rows = [[f"{i} ({i})", 4 if i == 6 else 0] for i in range(1,7)]
        rows += [["No answer", 0], ["Not shown", 0]]
        self.assertEqual(parse_rating_block(rows, 4), 5)

    def test_missing_is_not_zero(self):
        rows = [[f"{i} ({i})", 0] for i in range(1,6)]
        rows += [["No answer", 2], ["Not shown", 1]]
        self.assertIsNone(parse_rating_block(rows, 3))
        self.assertEqual(available_mean([None, 4.0, None, 2.0]), 3)
        self.assertIsNone(available_mean([None]))

    def test_frequency_mismatch_rejected(self):
        rows = [[f"{i} ({i})", 1] for i in range(1,6)]
        rows += [["No answer", 0], ["Not shown", 0]]
        with self.assertRaisesRegex(ExportError, "reconcile"):
            parse_rating_block(rows, 6)

    def test_negative_and_non_integer_count_rejected(self):
        for n in (-1, 1.5, None):
            rows = make_rows(0); rows[1][1] = n
            with self.subTest(n=n), self.assertRaises(ExportError):
                parse_course_rows("T", rows)

    def test_zero_response_course(self):
        course = parse_course_rows("DEMO", make_rows(0))
        self.assertEqual(course.status, "NO_DATA")
        self.assertIsNone(course.score)
        self.assertEqual(course.participants, 0)

    def test_shared_tail_one_copy(self):
        a = tuple(Question(i, f"Question {i}", 2.0) for i in range(26))
        b = tuple(Question(i, f"Question {i}", 4.0) for i in range(12))
        merged, layout = combine_teacher_sections([a,b])
        self.assertTrue(all(q.score == 3.0 for q in merged[:12]))
        self.assertTrue(all(q.score == 2.0 for q in merged[12:]))
        self.assertIn("shared", layout)

    def test_full_matching_instructors(self):
        course = parse_course_rows("DEMO", make_rows(8, full_duplicate=True))
        self.assertEqual(len(course.questions), 26)
        self.assertIn("full matching", course.layout)

    def test_mismatching_question_signatures_rejected(self):
        a = tuple(Question(i, f"Question {i}", 2.) for i in range(26))
        b = tuple(Question(i, f"Other {i}", 4.) for i in range(26))
        with self.assertRaises(ExportError):
            combine_teacher_sections([a,b])

    def test_unrecognised_positive_response_export_rejected(self):
        rows = [["Invalid"],["Responses", 5]]
        with self.assertRaisesRegex(ExportError, "recognise"):
            parse_course_rows("DEMO", rows)

    def test_unsupported_field_sequence_rejected(self):
        rows = make_rows(10)
        for row in rows:
            if row[0] == "Statistics for field 27":
                row[0] = "Statistics for field 28"
        with self.assertRaisesRegex(ExportError, "field sequence"):
            parse_course_rows("T", rows)

    def test_legacy_greek_marker_and_missing_labels(self):
        rows = make_rows(10)
        for row in rows:
            if row[0] and isinstance(row[0],str):
                row[0] = row[0].replace("Statistics for field", "Στατιστικά πεδίου για").replace("No answer","Καμία απάντηση").replace("Not shown","Μη εμφανιζόμενο")
        self.assertEqual(len(parse_course_rows("G", rows).questions), 26)


class IntegrationTests(unittest.TestCase):
    def test_synthetic_binary_xls_matches_generator(self):
        path = Path(__file__).parent / "fixtures" / "synthetic_legacy.xls"
        from_xls = parse_course_rows("DEMO101", read_first_sheet(path))
        from_rows = parse_course_rows("DEMO101", make_rows(16, seed=1))
        self.assertEqual(from_xls, from_rows)


    def test_synthetic_end_to_end_and_originals_unchanged(self):
        with tempfile.TemporaryDirectory() as d:
            root = Path(d)
            source = create_demo(root / "input")
            originals = {p:p.read_bytes() for p in source.rglob("*.xlsx")}
            with patch("quality_toolkit.ai.generate_commentary", side_effect=AssertionError("API must not be used")):
                report = run_pipeline(source, root / "out", title="Test report", year="Synthetic",
                                      synthetic=True, log=lambda _:None)
            self.assertTrue(report.is_file())
            text = "\n".join(p.extract_text() or "" for p in PdfReader(report).pages)
            self.assertIn("SYNTHETIC DEMONSTRATION", text)
            self.assertIn("Autumn semester", text)
            self.assertIn("Spring semester", text)
            self.assertGreaterEqual(len(PdfReader(report).pages), 3)
            wb = load_workbook(root/"out"/"response_counts.xlsx")
            self.assertEqual(wb.sheetnames, ["Autumn","Spring"])
            self.assertIn(("DEMO104", 0, "NO_DATA", "no responses"), list(wb["Autumn"].values))
            wb.close()
            means = load_workbook(root/"out"/"question_means.xlsx")
            self.assertIsNone(means["Autumn"]["E2"].value)  # zero-response course
            means.close()
            self.assertEqual(originals, {p:p.read_bytes() for p in source.rglob("*.xlsx")})
            with self.assertRaises(FileExistsError):
                run_pipeline(source, root/"out", title="Test", year="Synthetic", log=lambda _:None)

    def test_duplicate_course_codes_rejected(self):
        with tempfile.TemporaryDirectory() as d:
            root=Path(d)
            write_fixture(root/"Autumn"/"A (X).xlsx", 5)
            write_fixture(root/"Autumn"/"B (X).xlsx", 5)
            with self.assertRaisesRegex(ExportError, "Duplicate"):
                load_semesters(root, log=lambda _:None)

    def test_ai_payload_no_identifiers_and_small_cell_suppression(self):
        c = parse_course_rows("PRIVATE-CODE", make_rows(9))
        payload = aggregate_payload((Semester("Autumn", (c,)),))
        self.assertIsNone(payload[0]["mean"])
        self.assertNotIn("PRIVATE-CODE", str(payload))
        self.assertNotIn("Clarity", str(payload))

    def test_ai_requires_key(self):
        with patch.dict(os.environ, {}, clear=True), self.assertRaisesRegex(ValueError, "OPENAI_API_KEY"):
            generate_commentary(())

    def test_output_must_be_separate(self):
        with tempfile.TemporaryDirectory() as d:
            source = Path(d)
            with self.assertRaisesRegex(ValueError, "outside"):
                run_pipeline(source, source/"results", title="T", year="Y")


if __name__ == "__main__":
    unittest.main()
