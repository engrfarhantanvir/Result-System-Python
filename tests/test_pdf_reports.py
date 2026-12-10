import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.enum.table import (
    WD_CELL_VERTICAL_ALIGNMENT,
    WD_ROW_HEIGHT_RULE,
    WD_TABLE_ALIGNMENT,
)
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Inches, Pt

from pdf_reports import (
    WordPdfConverter,
    _display_subject,
    create_mark_sheet_docx,
    generate_mark_sheet,
)


class PdfReportTests(unittest.TestCase):
    def setUp(self):
        self.subjects = [
            "Bangla",
            "English",
            "Physics",
            "Higher Mathematics",
            "Physical Education, Health Science and Sports",
            "Career Education",
        ]
        self.components = {
            "Bangla": [
                ("1st Paper CQ", 51),
                ("1st Paper MCQ", 23),
                ("2nd Paper CQ", 55),
                ("2nd Paper MCQ", 26),
            ],
            "English": [
                ("1st Paper Written", 83),
                ("2nd Paper Written", 86),
            ],
            "Physics": [
                ("written", 43),
                ("mcq", 22),
                ("practical", 25),
            ],
            "Higher Mathematics": [
                ("written", 46),
                ("mcq", 22),
                ("practical", 24),
            ],
            "Physical Education, Health Science and Sports": [
                ("CA", 50),
            ],
            "Career Education": [("CA", 50)],
        }

    def create_document(self, output_dir):
        return create_mark_sheet_docx(
            roll=3,
            name="Student Example",
            section="A",
            school="Kurigram High School",
            exam="Half Yearly",
            subjects=self.subjects,
            marks=[155, 169, 90, 92, 50, 50],
            gps=["A", "A+", "A+", "A+", "", ""],
            gpa=5.0,
            position=2,
            total_marks=566,
            class_name="10",
            shift="Morning",
            output_dir=output_dir,
            components=self.components,
            optional_subject="Higher Mathematics",
            group="Science",
            school_address="College Para, Kurigram",
        )

    def test_subject_labels_use_full_names_in_uppercase(self):
        for subject in (
            "Islam and Moral Education",
            "Bangladesh and Global Studies",
            "Information and Communication Technology (ICT)",
            "Physical Education, Health Science and Sports",
        ):
            with self.subTest(subject=subject):
                expected = "RELIGION" if subject == "Islam and Moral Education" else subject.upper()
                self.assertEqual(_display_subject(subject), expected)

    def test_mark_sheet_uses_distribution_subject_names(self):
        subject = "Physical Education, Health Science and Sports"
        with tempfile.TemporaryDirectory() as directory:
            path = create_mark_sheet_docx(
                roll=1,
                name="Student Example",
                section="A",
                school="Kurigram High School",
                exam="Annual",
                subjects=[subject],
                marks=[50],
                gps=[""],
                gpa=0,
                position=1,
                total_marks=50,
                class_name="10",
                output_dir=directory,
                components={subject: [("CA", 50)]},
                subject_display_names={
                    subject: "Phy. Edu. Health Sci. & Sports",
                },
            )
            marks_table = Document(str(path)).tables[2]
            row = next(
                row.cells
                for row in marks_table.rows
                if row.cells[0].text == "PHY. EDU. HEALTH SCI. & SPORTS"
            )

            self.assertEqual(
                row[0].text,
                "PHY. EDU. HEALTH SCI. & SPORTS",
            )

    def test_docx_matches_sample_structure_and_preserves_input_marks(self):
        with tempfile.TemporaryDirectory() as directory:
            path = self.create_document(directory)
            document = Document(str(path))

            self.assertEqual(len(document.sections), 1)
            page_width = document.sections[0].page_width
            page_height = document.sections[0].page_height
            if page_width is None or page_height is None:
                self.fail("Sample page dimensions were not set")
            self.assertAlmostEqual(page_width / 914400, 8.27, places=1)
            self.assertAlmostEqual(page_height / 914400, 11.69, places=1)
            self.assertEqual(len(document.tables), 5)
            self.assertEqual(len(document.paragraphs), 4)
            for spacer in document.paragraphs:
                self.assertEqual(spacer.text, "")
                self.assertEqual(spacer.paragraph_format.space_before, Pt(0))
                self.assertEqual(spacer.paragraph_format.space_after, Pt(0))
                self.assertEqual(spacer.paragraph_format.line_spacing, Pt(10))
            self.assertEqual(
                document.tables[0].cell(0, 1).text,
                "KURIGRAM HIGH SCHOOL\nCOLLEGE PARA, KURIGRAM\nACADEMIC TRANSCRIPT",
            )
            header_cell = document.tables[0].cell(0, 1)
            caption = header_cell.paragraphs[1]
            self.assertEqual(caption.text, "ACADEMIC TRANSCRIPT")
            self.assertEqual(caption.alignment, WD_ALIGN_PARAGRAPH.CENTER)
            self.assertEqual(caption.paragraph_format.space_before, Pt(40))
            self.assertEqual(caption.paragraph_format.space_after, Pt(0))
            self.assertEqual(caption.paragraph_format.line_spacing, Pt(14))
            self.assertTrue(caption.runs[0].underline)
            self.assertEqual(
                document.sections[0].footer_distance,
                Inches(0.15),
            )
            self.assertEqual(
                header_cell.vertical_alignment,
                WD_CELL_VERTICAL_ALIGNMENT.TOP,
            )
            photo_table = document.tables[0].cell(0, 0).tables[0]
            self.assertEqual(photo_table.cell(0, 0).text, "STUDENT\nPHOTO")
            self.assertEqual(
                document.tables[0].cell(0, 0).vertical_alignment,
                WD_CELL_VERTICAL_ALIGNMENT.TOP,
            )
            self.assertAlmostEqual(photo_table.columns[0].width.inches, 1.05)
            self.assertEqual(photo_table.rows[0].height, Inches(1.05))
            self.assertEqual(
                photo_table.rows[0].height_rule,
                WD_ROW_HEIGHT_RULE.EXACTLY,
            )
            self.assertEqual(
                document.tables[0].cell(0, 2).tables[0].cell(0, 0).text,
                "GRADE",
            )
            self.assertEqual(
                document.tables[0].cell(0, 2).vertical_alignment,
                WD_CELL_VERTICAL_ALIGNMENT.TOP,
            )
            self.assertEqual(
                document.tables[0].cell(0, 2).paragraphs[0]
                .paragraph_format.line_spacing,
                Pt(1),
            )
            self.assertEqual(document.tables[1].cell(0, 1).text, "STUDENT EXAMPLE")
            self.assertEqual(document.tables[1].cell(0, 5).text, "TEN-MORNING-A")
            self.assertEqual(
                document.tables[1].cell(2, 3).text,
                "HIGHER MATHEMATICS",
            )
            self.assertEqual(document.tables[1].cell(2, 1).text, "SCIENCE")

            marks_table = document.tables[2]
            self.assertEqual(len(marks_table.columns), 10)
            self.assertAlmostEqual(
                sum(column.width.inches for column in document.tables[1].columns),
                sum(column.width.inches for column in marks_table.columns),
                places=2,
            )
            self.assertFalse(marks_table.autofit)
            self.assertEqual(
                document.tables[0].cell(0, 2).tables[0].alignment,
                WD_TABLE_ALIGNMENT.RIGHT,
            )
            body_elements = list(document._element.body)
            for first_table, second_table in zip(
                document.tables,
                document.tables[1:],
            ):
                first_index = body_elements.index(first_table._tbl)
                second_index = body_elements.index(second_table._tbl)
                self.assertEqual(second_index, first_index + 2)
                self.assertEqual(body_elements[first_index + 1].tag, qn("w:p"))
            self.assertEqual(
                [cell.text for cell in marks_table.rows[0].cells],
                [
                    "SUBJECT",
                    "FULL\nMARK",
                    "WRITTEN",
                    "MCQ",
                    "PRAC",
                    "SUB\nTOTAL",
                    "CA",
                    "TOTAL",
                    "LG",
                    "GP",
                ],
            )
            row_by_subject = {
                row.cells[0].text: row.cells
                for row in marks_table.rows
            }
            self.assertEqual(row_by_subject["BANGLA 1ST PAPER"][2].text, "51")
            self.assertEqual(row_by_subject["BANGLA 1ST PAPER"][3].text, "23")
            self.assertEqual(row_by_subject["BANGLA 2ND PAPER"][2].text, "55")
            self.assertEqual(row_by_subject["BANGLA TOTAL :"][5].text, "")
            self.assertEqual(row_by_subject["BANGLA TOTAL :"][7].text, "155")
            self.assertEqual(
                row_by_subject["BANGLA TOTAL :"][0].paragraphs[0].alignment,
                WD_ALIGN_PARAGRAPH.RIGHT,
            )
            self.assertEqual(row_by_subject["ENGLISH 1ST PAPER"][3].text, "")
            self.assertEqual(row_by_subject["ENGLISH 1ST PAPER"][4].text, "")
            self.assertEqual(row_by_subject["ENGLISH TOTAL :"][3].text, "")
            self.assertEqual(
                row_by_subject["ENGLISH TOTAL :"][0].paragraphs[0].alignment,
                WD_ALIGN_PARAGRAPH.RIGHT,
            )
            self.assertEqual(row_by_subject["HIGHER MATHEMATICS"][7].text, "92")

            self.assertEqual(row_by_subject["TOTAL MARKS :"][5].text, "566")
            self.assertEqual(row_by_subject["TOTAL MARKS :"][9].text, "17")
            self.assertEqual(row_by_subject["GPA :"][5].text, "5.00")
            for label in (
                "TOTAL MARKS :",
                "GPA :",
                "POSITION IN SEC:",
                "POSITION IN SHIFT:",
                "POSITION IN CLASS:",
            ):
                self.assertEqual(
                    row_by_subject[label][0].paragraphs[0].alignment,
                    WD_ALIGN_PARAGRAPH.RIGHT,
                )
            self.assertEqual(
                row_by_subject["TOTAL MARKS :"][6].paragraphs[0].alignment,
                WD_ALIGN_PARAGRAPH.RIGHT,
            )
            self.assertIsNot(
                row_by_subject["GPA :"][6]._tc,
                row_by_subject["GPA :"][7]._tc,
            )
            self.assertIsNot(
                row_by_subject["GPA :"][7]._tc,
                row_by_subject["GPA :"][8]._tc,
            )
            self.assertEqual(
                row_by_subject[
                    "PHYSICAL EDUCATION, HEALTH SCIENCE AND SPORTS"
                ][6].text,
                "50",
            )
            self.assertEqual(
                row_by_subject[
                    "PHYSICAL EDUCATION, HEALTH SCIENCE AND SPORTS"
                ][1].text,
                "50",
            )
            self.assertEqual(
                row_by_subject[
                    "PHYSICAL EDUCATION, HEALTH SCIENCE AND SPORTS"
                ][7].text,
                "50",
            )
            self.assertEqual(
                row_by_subject["CAREER EDUCATION"][8].text,
                "A+",
            )
            self.assertEqual(row_by_subject["CAREER EDUCATION"][1].text, "50")
            self.assertEqual(row_by_subject["CAREER EDUCATION"][6].text, "50")
            self.assertEqual(row_by_subject["CAREER EDUCATION"][7].text, "50")
            self.assertEqual(row_by_subject["CAREER EDUCATION"][9].text, "5")
            self.assertEqual(document.tables[3].cell(0, 0).text, "REMARKS")
            activities = document.tables[4]
            self.assertEqual(
                activities.cell(0, 0).tables[0].cell(0, 0).text,
                "STUDENT'S BEHAVIOUR",
            )
            self.assertEqual(
                activities.cell(0, 2).tables[0].cell(0, 0).text,
                "CO-CURRICULAR ACTIVITIES",
            )
            for cell_index in (0, 2):
                cell_paragraphs = activities.cell(0, cell_index).paragraphs
                self.assertEqual(len(cell_paragraphs), 1)
                for paragraph in cell_paragraphs:
                    self.assertEqual(
                        paragraph.paragraph_format.space_before,
                        Pt(0),
                    )
                    self.assertEqual(
                        paragraph.paragraph_format.space_after,
                        Pt(0),
                    )
                    self.assertEqual(
                        paragraph.paragraph_format.line_spacing,
                        Pt(1),
                    )
            footer_signatures = document.sections[0].footer.tables[0]
            self.assertEqual(
                footer_signatures.cell(0, 0).text,
                "CLASS TEACHER'S SIGNATURE",
            )
            self.assertEqual(
                footer_signatures.cell(0, 2).text,
                "HEADMASTER'S SIGNATURE",
            )

    def test_explicit_zero_component_mark_remains_zero(self):
        with tempfile.TemporaryDirectory() as directory:
            path = create_mark_sheet_docx(
                roll=4,
                name="Student Example",
                section="A",
                school="Kurigram High School",
                exam="Annual",
                subjects=["Physics"],
                marks=[10],
                gps=["F"],
                gpa=0,
                position=1,
                total_marks=10,
                class_name="8",
                output_dir=directory,
                components={"Physics": [("written", 10), ("mcq", 0)]},
            )
            marks_table = Document(str(path)).tables[2]
            row = next(
                row.cells
                for row in marks_table.rows
                if row.cells[0].text == "PHYSICS"
            )

            self.assertEqual(row[2].text, "10")
            self.assertEqual(row[3].text, "0")
            self.assertEqual(row[4].text, "")

    def test_mcq_full_mark_is_not_counted_as_written_mark(self):
        with tempfile.TemporaryDirectory() as directory:
            path = create_mark_sheet_docx(
                roll=4,
                name="Student Example",
                section="A",
                school="Kurigram High School",
                exam="Half Yearly",
                subjects=["Mathematics"],
                marks=[90],
                gps=["A+"],
                gpa=5.0,
                position=1,
                total_marks=90,
                class_name="10",
                output_dir=directory,
                components={
                    "Mathematics": [("written", 62), ("mcq", 28)],
                },
            )
            marks_table = Document(str(path)).tables[2]
            math_row = next(
                row.cells for row in marks_table.rows
                if row.cells[0].text == "MATHEMATICS"
            )

            self.assertEqual(math_row[1].text, "100")
            self.assertEqual(math_row[2].text, "62")
            self.assertEqual(math_row[3].text, "28")
            self.assertEqual(math_row[5].text, "90")

    def test_successful_conversion_keeps_docx_and_pdf(self):
        class FakeConverter:
            def convert(self, docx_path, pdf_path):
                Document(docx_path)
                Path(pdf_path).write_bytes(b"%PDF-1.4\nmock pdf")

        with tempfile.TemporaryDirectory() as directory:
            path = generate_mark_sheet(
                roll=3,
                name="Student Example",
                section="A",
                school="Kurigram High School",
                exam="Half Yearly",
                subjects=self.subjects,
                marks=[155, 169, 90, 92, 50, 50],
                gps=["A", "A+", "A+", "A+", "", ""],
                gpa=5.0,
                position=2,
                total_marks=566,
                class_name="10",
                shift="Morning",
                output_dir=Path(directory),
                components=self.components,
                optional_subject="Higher Mathematics",
                converter=FakeConverter(),
            )

            self.assertTrue(path.is_file())
            self.assertTrue(path.read_bytes().startswith(b"%PDF-"))
            docx_path = Path(directory) / "Mark_Sheet_Roll3.docx"
            self.assertTrue(docx_path.is_file())
            self.assertEqual(len(Document(str(docx_path)).tables), 5)

    def test_failed_conversion_keeps_docx_and_reports_failure(self):
        class FailedConverter:
            def convert(self, _docx_path, _pdf_path):
                raise RuntimeError("Word conversion failed")

        with tempfile.TemporaryDirectory() as directory:
            with self.assertRaisesRegex(RuntimeError, "Word conversion failed"):
                generate_mark_sheet(
                    roll=3,
                    name="Student Example",
                    section="A",
                    school="Kurigram High School",
                    exam="Half Yearly",
                    subjects=self.subjects,
                    marks=[155, 169, 90, 92, 50, 50],
                    gps=["A", "A+", "A+", "A+", "", ""],
                    gpa=5.0,
                    position=2,
                    total_marks=566,
                    class_name="10",
                    shift="Morning",
                    output_dir=Path(directory),
                    components=self.components,
                    optional_subject="Higher Mathematics",
                    converter=FailedConverter(),
                )

            self.assertTrue((Path(directory) / "Mark_Sheet_Roll3.docx").is_file())
            self.assertFalse((Path(directory) / "Mark_Sheet_Roll3.pdf").exists())

    def test_word_converter_exports_pdf(self):
        calls = {}

        class FakeWordDocument:
            def ExportAsFixedFormat(self, OutputFileName, ExportFormat, OpenAfterExport):
                calls["format"] = ExportFormat
                calls["open_after_export"] = OpenAfterExport
                Path(OutputFileName).write_bytes(b"%PDF-1.4\nmock pdf")

            def Close(self, SaveChanges):
                calls["save_changes"] = SaveChanges

        class FakeDocuments:
            def Open(self, **_kwargs):
                return FakeWordDocument()

        class FakeApplication:
            Documents = FakeDocuments()

        with tempfile.TemporaryDirectory() as directory:
            docx_path = Path(directory) / "mark_sheet.docx"
            docx_path.write_bytes(b"docx")
            pdf_path = Path(directory) / "mark_sheet.pdf"

            converter = WordPdfConverter()
            converter.application = FakeApplication()
            output = converter.convert(docx_path, pdf_path)

            self.assertEqual(output, pdf_path)
            self.assertTrue(pdf_path.read_bytes().startswith(b"%PDF-"))
            self.assertEqual(calls, {
                "format": 17,
                "open_after_export": False,
                "save_changes": 0,
            })


if __name__ == "__main__":
    unittest.main()
