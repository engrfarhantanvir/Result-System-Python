import re
import tempfile
import unittest
import zlib
from pathlib import Path

import pandas as pd

from config import read_config, write_config
from excel_store import create_workbooks
from result_engine import calculate_results


class ResultEngineTests(unittest.TestCase):
    def test_optional_subject_can_differ_per_student(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            settings_path = root / "settings.txt"
            write_config(
                settings_path,
                {
                    "School": "Test School",
                    "Class": "8",
                    "Shift": "Morning",
                    "Section": "A",
                    "Exam": "Annual",
                    "Number of Students": "2",
                    "Subjects": "Bangla,English",
                    "Excel": "written/written",
                    "Totals": "100,100",
                    "Optional Subjects": "Bangla,English",
                },
            )
            data_dir = root / "data"
            create_workbooks(
                data_dir=data_dir,
                subjects=["Bangla", "English"],
                mark_columns=["written", "written"],
                student_count=2,
                optional_subjects=["Bangla", "English"],
            )
            pd.DataFrame({
                "Roll": [1, 2],
                "Name": ["Student One", "Student Two"],
                "Optional": ["English", "Bangla"],
            }).to_excel(data_dir / "names.xlsx", index=False)
            pd.DataFrame({"Roll": [1, 2], "written": [50, 100]}).to_excel(
                data_dir / "bangla.xlsx", index=False
            )
            pd.DataFrame({"Roll": [2, 1], "written": [50, 33]}).to_excel(
                data_dir / "english.xlsx", index=False
            )

            info = calculate_results(
                settings=read_config(settings_path),
                generate_pdfs=True,
                data_dir=data_dir,
                output_dir=root / "results",
            )

            result = pd.read_excel(root / "results" / "result_sheet.xlsx", header=None)
            headers = result.iloc[0].tolist()
            self.assertEqual(result.iloc[1, headers.index("GPA")], "3.00")
            self.assertEqual(result.iloc[2, headers.index("GPA")], "5.00")
            self.assertEqual(result.iloc[1, headers.index("Total")], 50)
            self.assertEqual(result.iloc[2, headers.index("Total")], 110)
            self.assertEqual(info["positions"], {2: 1, 1: 2})
            self.assertTrue(
                (root / "results" / "mark_sheets" / "mark_sheet_1.pdf").is_file()
            )
            self.assertTrue(
                (root / "results" / "mark_sheets" / "mark_sheet_2.pdf").is_file()
            )

    def test_paper_marks_display_separately_and_combine_for_subject_gpa(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            settings_path = root / "settings.txt"
            write_config(
                settings_path,
                {
                    "School": "Test School",
                    "Class": "8",
                    "Shift": "Morning",
                    "Section": "A",
                    "Exam": "Annual",
                    "Number of Students": "1",
                    "Subjects": "Bangla,English",
                    "Excel": (
                        "1st Paper CQ,1st Paper MCQ,2nd Paper CQ,2nd Paper MCQ/"
                        "1st Paper Written,2nd Paper Written"
                    ),
                    "Totals": "200,200",
                    "Optional Subjects": "",
                },
            )
            data_dir = root / "data"
            create_workbooks(
                data_dir=data_dir,
                subjects=["Bangla", "English"],
                mark_columns=[
                    "1st Paper CQ,1st Paper MCQ,2nd Paper CQ,2nd Paper MCQ",
                    "1st Paper Written,2nd Paper Written",
                ],
                student_count=1,
            )
            pd.DataFrame({
                "Roll": [1],
                "Name": ["Student One"],
                "Optional": [None],
            }).to_excel(data_dir / "names.xlsx", index=False)
            pd.DataFrame({
                "Roll": [1],
                "1st Paper CQ": [70],
                "1st Paper MCQ": [20],
                "2nd Paper CQ": [60],
                "2nd Paper MCQ": [10],
            }).to_excel(data_dir / "bangla.xlsx", index=False)
            pd.DataFrame({
                "Roll": [1],
                "1st Paper Written": [80],
                "2nd Paper Written": [70],
            }).to_excel(data_dir / "english.xlsx", index=False)

            calculate_results(
                settings=read_config(settings_path),
                data_dir=data_dir,
                output_dir=root / "results",
            )

            result = pd.read_excel(root / "results" / "result_sheet.xlsx", header=None)
            headers = result.iloc[0].tolist()
            student = result.iloc[1]
            self.assertEqual(student[headers.index("Bangla 1st Paper CQ")], 70)
            self.assertEqual(student[headers.index("Bangla 2nd Paper MCQ")], 10)
            self.assertEqual(student[headers.index("Bangla Total")], 160)
            self.assertEqual(student[headers.index("Bangla GPA")], "5.00")
            self.assertEqual(student[headers.index("English 1st Paper Written")], 80)
            self.assertEqual(student[headers.index("English 2nd Paper Written")], 70)
            self.assertEqual(student[headers.index("English Total")], 150)
            self.assertEqual(student[headers.index("English GPA")], "4.00")
            self.assertEqual(student[headers.index("Total")], 310)

            pdf_bytes = (
                root / "results" / "mark_sheets" / "mark_sheet_1.pdf"
            ).read_bytes()
            content_stream = re.search(
                rb"stream\r?\n(.*?)\r?\nendstream", pdf_bytes, re.DOTALL
            )
            self.assertIsNotNone(content_stream)
            pdf_content = zlib.decompress(content_stream.group(1))
            self.assertIn(b"Bangla 1st Paper", pdf_content)
            self.assertIn(b"English 2nd Paper", pdf_content)
            self.assertIn(b"Full", pdf_content)
            self.assertIn(b"Mark", pdf_content)
            self.assertIn(b"Written", pdf_content)
            self.assertIn(b"MCQ", pdf_content)
            self.assertIn(b"Practical", pdf_content)
            self.assertIn(b"LG", pdf_content)
            self.assertIn(b"GP", pdf_content)
            self.assertIn(b"Total", pdf_content)


if __name__ == "__main__":
    unittest.main()
