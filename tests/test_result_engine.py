import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import pandas as pd
from docx import Document
from openpyxl import load_workbook

from config import read_config, write_config
from excel_store import create_workbooks
from result_engine import calculate_results, load_calculation_summary


class FakeWordPdfConverter:
    documents = []

    def __enter__(self):
        self.documents = []
        type(self).documents = self.documents
        return self

    def __exit__(self, _exception_type, _exception, _traceback):
        return False

    def convert(self, docx_path, pdf_path):
        self.documents.append(Document(docx_path))
        Path(pdf_path).write_bytes(b"%PDF-1.4\nmock pdf")


class ResultEngineTests(unittest.TestCase):
    def test_individual_component_pass_is_optional_and_applies_to_each_paper(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            settings_path = root / "settings.json"
            values = {
                "School": "Test School",
                "Class": "10",
                "Group": "Science",
                "Shift": "Morning",
                "Section": "A",
                "Exam": "Annual",
                "Number of Students": "2",
                "Subjects": "Bangla",
                "Excel": (
                    "1st Paper CQ,1st Paper MCQ,2nd Paper CQ,2nd Paper MCQ"
                ),
                "Totals": "200",
                "4th Subjects": "",
                "Individual Component Pass Required": True,
            }
            write_config(settings_path, values)
            data_dir = root / "data"
            create_workbooks(
                data_dir=data_dir,
                subjects=["Bangla"],
                mark_columns=[
                    "1st Paper CQ,1st Paper MCQ,2nd Paper CQ,2nd Paper MCQ"
                ],
                student_count=2,
            )
            pd.DataFrame({
                "Roll": [1, 2],
                "Name": ["Below Threshold", "At Threshold"],
            }).to_excel(data_dir / "names.xlsx", index=False)
            pd.DataFrame({
                "Roll": [1, 2],
                "1st Paper CQ": [70, 70],
                "1st Paper MCQ": [9, 10],
                "2nd Paper CQ": [70, 70],
                "2nd Paper MCQ": [30, 30],
            }).to_excel(data_dir / "bangla.xlsx", index=False)

            calculate_results(
                settings=read_config(settings_path),
                generate_pdfs=False,
                data_dir=data_dir,
                output_dir=root / "enabled-results",
            )

            enabled_result = pd.read_excel(
                root / "enabled-results" / "result_sheet.xlsx",
                header=None,
            )
            enabled_headers = enabled_result.iloc[1].tolist()
            self.assertEqual(
                enabled_result.iloc[2, enabled_headers.index("GPA")],
                "0.00",
            )

            values["Individual Component Pass Required"] = False
            write_config(settings_path, values)
            calculate_results(
                settings=read_config(settings_path),
                generate_pdfs=False,
                data_dir=data_dir,
                output_dir=root / "disabled-results",
            )

            disabled_result = pd.read_excel(
                root / "disabled-results" / "result_sheet.xlsx",
                header=None,
            )
            disabled_headers = disabled_result.iloc[1].tolist()
            self.assertEqual(
                disabled_result.iloc[2, disabled_headers.index("GPA")],
                "5.00",
            )

    def test_individual_component_pass_applies_to_written_and_practical_marks(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            settings_path = root / "settings.json"
            write_config(
                settings_path,
                {
                    "School": "Test School",
                    "Class": "10",
                    "Group": "Science",
                    "Shift": "Morning",
                    "Section": "A",
                    "Exam": "Annual",
                    "Number of Students": "4",
                    "Subjects": "Physics",
                    "Excel": "written,mcq,practical",
                    "Totals": "100",
                    "4th Subjects": "",
                    "Individual Component Pass Required": True,
                },
            )
            data_dir = root / "data"
            create_workbooks(
                data_dir=data_dir,
                subjects=["Physics"],
                mark_columns=["written,mcq,practical"],
                student_count=4,
            )
            pd.DataFrame({
                "Roll": [1, 2, 3, 4],
                "Name": ["Written Fail", "MCQ Fail", "Practical Fail", "Pass"],
            }).to_excel(data_dir / "names.xlsx", index=False)
            pd.DataFrame({
                "Roll": [1, 2, 3, 4],
                "written": [16, 50, 50, 17],
                "mcq": [8, 7, 25, 8],
                "practical": [25, 25, 7, 8],
            }).to_excel(data_dir / "physics.xlsx", index=False)

            calculate_results(
                settings=read_config(settings_path),
                generate_pdfs=False,
                data_dir=data_dir,
                output_dir=root / "results",
            )

            result = pd.read_excel(
                root / "results" / "result_sheet.xlsx",
                header=None,
            )
            headers = result.iloc[1].tolist()
            self.assertEqual(result.iloc[2, headers.index("Physics")], 49)
            self.assertEqual(
                result.iloc[2:, headers.index("GPA")].tolist(),
                ["0.00", "0.00", "0.00", "1.00"],
            )
            self.assertEqual(
                result.iloc[2:, headers.index("Pass/Fail")].tolist(),
                ["Fail", "Fail", "Fail", "Pass"],
            )
            workbook = load_workbook(root / "results" / "result_sheet.xlsx")
            worksheet = workbook.active
            self.assertIn("ResultTable", worksheet.tables)
            result_table = worksheet.tables["ResultTable"]
            self.assertEqual(result_table.ref, "A2:G6")
            self.assertIn("Test School", worksheet["A1"].value)
            self.assertIn("Annual", worksheet["A1"].value)
            self.assertEqual(
                worksheet["A1"].value,
                "Test School | Annual | Class 10 | Science | Morning | Section A",
            )
            self.assertIn("Section A", worksheet["A1"].value)
            self.assertEqual(worksheet.print_title_rows, "$1:$2")
            self.assertEqual(
                worksheet.page_setup.orientation,
                worksheet.ORIENTATION_LANDSCAPE,
            )
            self.assertEqual(
                str(worksheet.page_setup.paperSize),
                worksheet.PAPERSIZE_A4,
            )
            self.assertEqual(worksheet.page_setup.fitToWidth, 1)
            self.assertEqual(worksheet.page_setup.fitToHeight, 0)
            self.assertTrue(worksheet.sheet_properties.pageSetUpPr.fitToPage)
            self.assertFalse(result_table.tableStyleInfo.showRowStripes)
            self.assertEqual(worksheet["A2"].border.bottom.style, "thin")
            self.assertEqual(worksheet["A3"].border.right.style, "thin")
            self.assertIsNone(worksheet["A1"].fill.fill_type)
            self.assertIsNone(worksheet["C2"].fill.fill_type)
            self.assertIsNone(worksheet["C3"].fill.fill_type)
            self.assertEqual(worksheet["A1"].font.name, "Arial Narrow")
            self.assertEqual(worksheet["C2"].font.name, "Arial Narrow")
            self.assertEqual(worksheet["C3"].font.name, "Arial Narrow")
            self.assertEqual(worksheet["A1"].font.sz, 14)
            self.assertEqual(worksheet["C2"].font.sz, 10)
            self.assertEqual(worksheet["C3"].font.sz, 10)
            self.assertFalse(worksheet["C2"].font.bold)
            self.assertTrue(result_table.autoFilter.filterColumn)
            self.assertTrue(
                all(
                    filter_column.showButton
                    for filter_column in result_table.autoFilter.filterColumn
                )
            )
            self.assertTrue(
                all(
                    filter_column.filters is None
                    and filter_column.customFilters is None
                    and filter_column.top10 is None
                    and filter_column.dynamicFilter is None
                    for filter_column in result_table.autoFilter.filterColumn
                )
            )
            self.assertIsNone(worksheet.auto_filter.ref)

    def test_optional_subject_can_differ_per_student(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            settings_path = root / "settings.json"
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
                    "4th Subjects": "Bangla,English",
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
                "4th Subject": ["English", "Bangla"],
            }).to_excel(data_dir / "names.xlsx", index=False)
            pd.DataFrame({"Roll": [1, 2], "written": [50, 100]}).to_excel(
                data_dir / "bangla.xlsx", index=False
            )
            pd.DataFrame({"Roll": [2, 1], "written": [50, 33]}).to_excel(
                data_dir / "english.xlsx", index=False
            )

            with patch("result_engine.WordPdfConverter", FakeWordPdfConverter):
                progress_updates = []
                info = calculate_results(
                    settings=read_config(settings_path),
                    generate_pdfs=True,
                    data_dir=data_dir,
                    output_dir=root / "results",
                    progress_callback=lambda completed, total, stage: progress_updates.append(
                        (completed, total, stage)
                    ),
                )

            self.assertEqual(
                progress_updates,
                [
                    (1, 2, "calculation"),
                    (2, 2, "calculation"),
                    (0, 2, "mark_sheet"),
                    (1, 2, "mark_sheet"),
                    (2, 2, "mark_sheet"),
                    (2, 2, "complete"),
                ],
            )
            result = pd.read_excel(root / "results" / "result_sheet.xlsx", header=None)
            headers = result.iloc[1].tolist()
            self.assertEqual(result.iloc[2, headers.index("GPA")], "3.00")
            self.assertEqual(result.iloc[3, headers.index("GPA")], "5.00")
            self.assertEqual(result.iloc[2, headers.index("Total")], 50)
            self.assertEqual(result.iloc[3, headers.index("Total")], 110)
            self.assertEqual(info["positions"], {2: 1, 1: 2})
            self.assertEqual(info["grade_distribution"], {"B": 1, "A+": 1})
            self.assertEqual(info["first_roll"], 2)
            self.assertEqual(
                [student["roll"] for student in info["top_students"]],
                [2, 1],
            )
            saved_info = load_calculation_summary(
                root / "results" / "result_sheet.xlsx"
            )
            self.assertEqual(saved_info["passed"], info["passed"])
            self.assertEqual(saved_info["failed"], info["failed"])
            self.assertEqual(
                saved_info["grade_distribution"],
                info["grade_distribution"],
            )
            self.assertEqual(
                [student["roll"] for student in saved_info["top_students"]],
                [student["roll"] for student in info["top_students"]],
            )
            self.assertTrue(
                (root / "results" / "mark_sheets" / "Mark_Sheet_Roll1.pdf").is_file()
            )
            self.assertTrue(
                (root / "results" / "mark_sheets" / "Mark_Sheet_Roll2.pdf").is_file()
            )

    def test_paper_marks_display_separately_and_combine_for_subject_gpa(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            settings_path = root / "settings.json"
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

            with patch("result_engine.WordPdfConverter", FakeWordPdfConverter):
                calculate_results(
                    settings=read_config(settings_path),
                    data_dir=data_dir,
                    output_dir=root / "results",
                )

            result = pd.read_excel(root / "results" / "result_sheet.xlsx", header=None)
            headers = result.iloc[1].tolist()
            student = result.iloc[2]
            self.assertEqual(student[headers.index("Bangla")], 160)
            self.assertFalse(any("Bangla " in str(header) for header in headers))
            self.assertNotIn("Bangla GPA", headers)
            self.assertEqual(student[headers.index("English")], 150)
            self.assertFalse(any("English " in str(header) for header in headers))
            self.assertNotIn("English GPA", headers)
            self.assertEqual(student[headers.index("Total")], 310)

            self.assertEqual(len(FakeWordPdfConverter.documents), 1)
            marks_table = FakeWordPdfConverter.documents[0].tables[2]
            row_labels = [row.cells[0].text for row in marks_table.rows]
            self.assertIn("BANGLA 1ST PAPER", row_labels)
            self.assertIn("ENGLISH 2ND PAPER", row_labels)
            self.assertEqual(
                (root / "results" / "mark_sheets" / "Mark_Sheet_Roll1.pdf")
                .read_bytes()
                .startswith(b"%PDF-"),
                True,
            )

    def test_half_yearly_source_marks_match_sample_and_total(self):
        root = Path(__file__).resolve().parents[1]
        exam_path = root / "exams" / "class10-science-a-half-yearly-morning"
        settings = read_config(exam_path / "settings.json")
        settings["Group"] = "Science"
        settings["School Address"] = "College Para, Kurigram"

        with tempfile.TemporaryDirectory() as directory:
            output_path = Path(directory)
            with patch("result_engine.WordPdfConverter", FakeWordPdfConverter):
                calculate_results(
                    settings=settings,
                    data_dir=exam_path / "data",
                    output_dir=output_path,
                    mark_sheet_dir=output_path / "mark_sheets",
                )

            result = pd.read_excel(output_path / "result_sheet.xlsx", header=None)
            headers = result.iloc[1].tolist()
            self.assertEqual(result.iloc[2, headers.index("Total")], 947)
            worksheet = load_workbook(output_path / "result_sheet.xlsx").active
            self.assertEqual(
                worksheet["A1"].value,
                "Kurigram High School | Half Yearly-2026 | Class 10 | "
                "Science | Morning | Section A",
            )
            caption_range = next(iter(worksheet.merged_cells.ranges))
            self.assertEqual(caption_range.min_row, 1)
            self.assertEqual(caption_range.max_row, 1)
            self.assertEqual(caption_range.min_col, 1)
            self.assertEqual(caption_range.max_col, worksheet.max_column)
            self.assertTrue(worksheet["C2"].alignment.wrap_text)
            self.assertIsNone(worksheet.auto_filter.ref)
            self.assertLessEqual(worksheet.column_dimensions["C"].width, 12)
            self.assertLessEqual(worksheet.column_dimensions["B"].width, 18)
            for non_gpa_subject in (
                "Phy. Edu. Health Sci. & Sports",
                "Career Education",
            ):
                self.assertIn(non_gpa_subject, headers)
                self.assertLess(headers.index(non_gpa_subject), headers.index("Total"))
            self.assertIn("Bangladesh & Global Studies", headers)
            self.assertIn("ICT", headers)

            marks_table = FakeWordPdfConverter.documents[0].tables[2]
            header_table = FakeWordPdfConverter.documents[0].tables[0]
            self.assertIn(
                "COLLEGE PARA, KURIGRAM",
                header_table.cell(0, 1).text,
            )
            details_table = FakeWordPdfConverter.documents[0].tables[1]
            self.assertEqual(details_table.cell(2, 1).text, "SCIENCE")
            row_by_subject = {
                row.cells[0].text: row.cells
                for row in marks_table.rows
            }
            self.assertIn(
                "PHY. EDU. HEALTH SCI. & SPORTS",
                row_by_subject,
            )
            self.assertIn("BANGLADESH & GLOBAL STUDIES", row_by_subject)
            self.assertIn("ICT", row_by_subject)
            self.assertEqual(row_by_subject["BANGLA 1ST PAPER"][2].text, "51")
            self.assertEqual(row_by_subject["BANGLA 1ST PAPER"][3].text, "23")
            self.assertEqual(row_by_subject["BANGLA 2ND PAPER"][2].text, "55")
            self.assertEqual(row_by_subject["BANGLA 2ND PAPER"][3].text, "26")
            self.assertEqual(row_by_subject["BANGLA TOTAL :"][7].text, "155")
            self.assertEqual(row_by_subject["ENGLISH 1ST PAPER"][2].text, "83")
            self.assertEqual(row_by_subject["ENGLISH 2ND PAPER"][2].text, "86")
            self.assertEqual(row_by_subject["TOTAL MARKS :"][5].text, "947")
            self.assertEqual(row_by_subject["TOTAL MARKS :"][9].text, "47")


if __name__ == "__main__":
    unittest.main()
