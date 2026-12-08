import tempfile
import unittest
from pathlib import Path

import pandas as pd

from config import read_config
from exam_store import create_exam, update_exam


class ExamStoreTests(unittest.TestCase):
    def test_create_exam_with_full_class_10_distribution(self):
        with tempfile.TemporaryDirectory() as directory:
            subjects = [
                "Bangla",
                "English",
                "Mathematics",
                "Physics",
                "Chemistry",
                "Biology",
                "Higher Mathematics",
            ]
            values = {
                "School": "Test School",
                "Class": "10",
                "Shift": "Morning",
                "Section": "A",
                "Exam": "Class 10 Exam",
                "Number of Students": "2",
                "Subjects": ",".join(subjects),
                "Excel": (
                    "1st Paper CQ,1st Paper MCQ,2nd Paper CQ,2nd Paper MCQ/"
                    "1st Paper Written,2nd Paper Written/"
                    "written,mcq/written,mcq,practical/"
                    "written,mcq,practical/written,mcq,practical/"
                    "written,mcq,practical"
                ),
                "Totals": "200,200,100,100,100,100,100",
                "Optional Subjects": ",".join(subjects),
            }

            exam_path = create_exam(values, exams_dir=Path(directory) / "exams")

            settings = read_config(exam_path / "settings.txt")
            self.assertEqual(len(settings["_Subjects"]), len(settings["_Excel"]))
            self.assertEqual(len(settings["_Subjects"]), len(settings["_Totals"]))
    def test_update_creates_settings_when_missing(self):
        with tempfile.TemporaryDirectory() as directory:
            exam_path = Path(directory) / "exams" / "legacy-exam"
            exam_path.mkdir(parents=True)
            values = {
                "School": "Test School",
                "Class": "10",
                "Shift": "Morning",
                "Section": "A",
                "Exam": "Legacy Exam",
                "Number of Students": "2",
                "Subjects": "Physics,Mathematics",
                "Excel": "written,mcq,practical/written,mcq",
                "Totals": "100,100",
                "Optional Subjects": "Physics,Mathematics",
            }

            archive_path = update_exam(exam_path, values)

            self.assertIsNone(archive_path)
            settings_path = exam_path / "settings.txt"
            self.assertTrue(settings_path.is_file())
            settings = read_config(settings_path)
            self.assertEqual(settings["_Subjects"], ["Physics", "Mathematics"])
    def test_exam_files_are_created_inside_exam_specific_folder(self):
        with tempfile.TemporaryDirectory() as directory:
            values = {
                "School": "Test School",
                "Class": "8",
                "Shift": "Morning",
                "Section": "A",
                "Exam": "Annual Exam",
                "Number of Students": "2",
                "Subjects": "Bangla,English",
                "Excel": "written,mcq/written",
                "Totals": "100,100",
                "Optional Subjects": "English",
            }

            exam_path = create_exam(values, exams_dir=Path(directory) / "exams")

            self.assertEqual(exam_path.parent, Path(directory) / "exams")
            settings = read_config(exam_path / "settings.txt")
            self.assertEqual(settings["Shift"], "Morning")
            self.assertEqual(settings["_OptionalSubjects"], ["English"])
            self.assertTrue((exam_path / "data" / "bangla.xlsx").is_file())
            self.assertTrue((exam_path / "data" / "english.xlsx").is_file())
            self.assertTrue((exam_path / "data" / "names.xlsx").is_file())
            names = pd.read_excel(exam_path / "data" / "names.xlsx")
            self.assertEqual(names["Roll"].tolist(), [1, 2])

    def test_duplicate_exam_names_do_not_reuse_existing_folder(self):
        with tempfile.TemporaryDirectory() as directory:
            values = {
                "School": "Test School",
                "Class": "8",
                "Shift": "Morning",
                "Section": "A",
                "Exam": "Annual Exam",
                "Number of Students": "1",
                "Subjects": "Bangla",
                "Excel": "written",
                "Totals": "100",
                "Optional Subjects": "",
            }
            root = Path(directory) / "exams"

            first = create_exam(values, exams_dir=root)
            second = create_exam(values, exams_dir=root)

            self.assertNotEqual(first, second)
            self.assertEqual(first.name, "annual-exam")
            self.assertEqual(second.name, "annual-exam-2")

    def test_edit_preserves_matching_entries_and_archives_original_workbooks(self):
        with tempfile.TemporaryDirectory() as directory:
            values = {
                "School": "Test School",
                "Class": "8",
                "Shift": "Morning",
                "Section": "A",
                "Exam": "Annual Exam",
                "Number of Students": "2",
                "Subjects": "Bangla",
                "Excel": "written",
                "Totals": "100",
                "Optional Subjects": "Bangla",
            }
            exam_path = create_exam(values, exams_dir=Path(directory) / "exams")
            data_dir = exam_path / "data"
            pd.DataFrame({
                "Roll": [1, 2],
                "Name": ["Student One", "Student Two"],
                "Optional": ["Bangla", "Bangla"],
            }).to_excel(data_dir / "names.xlsx", index=False)
            pd.DataFrame({
                "Roll": [1, 2],
                "written": [80, 70],
            }).to_excel(data_dir / "bangla.xlsx", index=False)
            updated_values = dict(values)
            updated_values.update({
                "Number of Students": "3",
                "Subjects": "Bangla,English",
                "Excel": "written,mcq/written",
                "Totals": "100,100",
                "Optional Subjects": "Bangla,English",
            })

            archive_path = update_exam(exam_path, updated_values)

            updated_names = pd.read_excel(data_dir / "names.xlsx")
            updated_bangla = pd.read_excel(data_dir / "bangla.xlsx")
            self.assertEqual(updated_names["Name"].iloc[:2].tolist(), [
                "Student One",
                "Student Two",
            ])
            self.assertEqual(updated_names["Roll"].tolist(), [1, 2, 3])
            self.assertEqual(updated_bangla["written"].iloc[:2].tolist(), [80, 70])
            self.assertTrue(pd.isna(updated_bangla["mcq"].iloc[0]))
            self.assertTrue((data_dir / "english.xlsx").is_file())
            self.assertIsNotNone(archive_path)
            archived_bangla = pd.read_excel(archive_path / "bangla.xlsx")
            self.assertEqual(archived_bangla["written"].tolist(), [80, 70])
            self.assertEqual(
                read_config(exam_path / "settings.txt")["_StudentCount"],
                3,
            )

    def test_reducing_student_count_keeps_removed_rows_in_archive(self):
        with tempfile.TemporaryDirectory() as directory:
            values = {
                "School": "Test School",
                "Class": "8",
                "Shift": "Morning",
                "Section": "A",
                "Exam": "Annual Exam",
                "Number of Students": "2",
                "Subjects": "Bangla",
                "Excel": "written",
                "Totals": "100",
                "Optional Subjects": "",
            }
            exam_path = create_exam(values, exams_dir=Path(directory) / "exams")
            data_dir = exam_path / "data"
            pd.DataFrame({
                "Roll": [1, 2],
                "Name": ["Student One", "Student Two"],
                "Optional": [None, None],
            }).to_excel(data_dir / "names.xlsx", index=False)
            pd.DataFrame({
                "Roll": [1, 2],
                "written": [80, 70],
            }).to_excel(data_dir / "bangla.xlsx", index=False)
            updated_values = dict(values)
            updated_values["Number of Students"] = "1"

            archive_path = update_exam(exam_path, updated_values)

            active_names = pd.read_excel(data_dir / "names.xlsx")
            active_marks = pd.read_excel(data_dir / "bangla.xlsx")
            archived_names = pd.read_excel(archive_path / "names.xlsx")
            archived_marks = pd.read_excel(archive_path / "bangla.xlsx")
            self.assertEqual(len(active_names), 1)
            self.assertEqual(len(active_marks), 1)
            self.assertEqual(archived_names["Name"].tolist(), [
                "Student One",
                "Student Two",
            ])
            self.assertEqual(archived_marks["written"].tolist(), [80, 70])


if __name__ == "__main__":
    unittest.main()
