import tempfile
import unittest
from pathlib import Path

import pandas as pd

from config import read_config
from exam_store import (
    archive_exam,
    create_exam,
    delete_exam,
    list_archived_exams,
    list_exams,
    restore_exam,
    update_exam,
)


class ExamStoreTests(unittest.TestCase):
    def test_create_exam_appends_year_to_name_and_folder(self):
        with tempfile.TemporaryDirectory() as directory:
            values = {
                "School": "Test School",
                "Class": "10",
                "Group": "Science",
                "Shift": "Morning",
                "Section": "A",
                "Exam": "Half Yearly",
                "Year": "2026",
                "Number of Students": "1",
                "Subjects": "Bangla",
                "Excel": "written",
                "Totals": "100",
                "Optional Subjects": "",
            }

            exam_path = create_exam(values, exams_dir=Path(directory) / "exams")

            self.assertEqual(
                exam_path.name,
                "ts-half-yearly-26-c10-sci-a-morning",
            )
            settings = read_config(exam_path / "settings.json")
            self.assertEqual(settings["Exam"], "Half Yearly-2026")
            self.assertEqual(settings["Year"], "2026")

    def test_create_exam_uses_distribution_name_for_workbook_filename(self):
        with tempfile.TemporaryDirectory() as directory:
            subject = "Physical Education, Health Science and Sports"
            values = {
                "School": "Test School",
                "Class": "10",
                "Group": "Science",
                "Shift": "Morning",
                "Section": "A",
                "Exam": "Annual",
                "Number of Students": "1",
                "Subjects": "|".join([subject, "Chemistry"]),
                "Excel": "CA/written,mcq,practical",
                "Totals": "50,100",
            }

            exam_path = create_exam(values, exams_dir=Path(directory) / "exams")

            self.assertTrue(
                (exam_path / "data" / "Phy. Edu. Health Sci. & Sports.xlsx").exists()
            )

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
                "Group": "Science",
                "Shift": "Morning",
                "Section": "A",
                "Exam": "Half Yearly",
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

            self.assertEqual(
                exam_path.name,
                "ts-half-yearly-c10-sci-a-morning",
            )
            settings = read_config(exam_path / "settings.json")
            self.assertEqual(len(settings["_Subjects"]), len(settings["_Excel"]))
            self.assertEqual(len(settings["_Subjects"]), len(settings["_Totals"]))
            self.assertEqual(settings["Group"], "Science")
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
            settings_path = exam_path / "settings.json"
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
            settings = read_config(exam_path / "settings.json")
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
            self.assertEqual(first.name, "ts-annual-exam-c8-a-morning")
            self.assertEqual(second.name, "ts-annual-exam-c8-a-morning-2")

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
            self.assertEqual(updated_bangla["Written"].iloc[:2].tolist(), [80, 70])
            self.assertTrue(pd.isna(updated_bangla["Mcq"].iloc[0]))
            self.assertTrue((data_dir / "english.xlsx").is_file())
            self.assertIsNotNone(archive_path)
            archived_bangla = pd.read_excel(archive_path / "bangla.xlsx")
            self.assertEqual(archived_bangla["written"].tolist(), [80, 70])
            self.assertEqual(
                read_config(exam_path / "settings.json")["_StudentCount"],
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

    def test_archive_and_restore_preserves_exam_files_and_avoids_name_collision(self):
        with tempfile.TemporaryDirectory() as directory:
            exam_root = Path(directory) / "exams"
            exam_path = exam_root / "class8-a-annual"
            data_dir = exam_path / "data"
            data_dir.mkdir(parents=True)
            (exam_path / "settings.json").write_text(
                '{"School":{"Name":"Test"},"Exam":{"Name":"Annual","Year":2026},"Class":{"Name":"8","Section":"A"},"Students":{"Count":1},"Subjects":[]}',
                encoding="utf-8",
            )
            (data_dir / "marks.xlsx").write_text("preserved", encoding="utf-8")

            archived_path = archive_exam(exam_path, exams_dir=exam_root)

            self.assertFalse(exam_path.exists())
            self.assertEqual(list_exams(exam_root), [])
            self.assertEqual(list_archived_exams(exam_root), [archived_path])
            self.assertEqual(
                (archived_path / "data" / "marks.xlsx").read_text(encoding="utf-8"),
                "preserved",
            )

            exam_path.mkdir()
            (exam_path / "settings.txt").write_text(
                "Exam: New Annual\n",
                encoding="utf-8",
            )
            restored_path = restore_exam(archived_path, exams_dir=exam_root)

            self.assertEqual(restored_path.name, "class8-a-annual-2")
            self.assertEqual(list_archived_exams(exam_root), [])
            self.assertIn(restored_path, list_exams(exam_root))
            self.assertEqual(
                (restored_path / "data" / "marks.xlsx").read_text(encoding="utf-8"),
                "preserved",
            )

    def test_delete_removes_only_selected_active_or_archived_exam(self):
        with tempfile.TemporaryDirectory() as directory:
            exam_root = Path(directory) / "exams"
            active_exam = exam_root / "active-exam"
            other_exam = exam_root / "other-exam"
            archived_exam = exam_root / "_archived" / "archived-exam"
            for exam_path in (active_exam, other_exam, archived_exam):
                exam_path.mkdir(parents=True)
                (exam_path / "settings.txt").write_text(
                    "Exam: Example\n",
                    encoding="utf-8",
                )
                (exam_path / "result_sheet.xlsx").write_text(
                    "result",
                    encoding="utf-8",
                )

            delete_exam(active_exam, exams_dir=exam_root)
            delete_exam(archived_exam, exams_dir=exam_root)

            self.assertFalse(active_exam.exists())
            self.assertFalse(archived_exam.exists())
            self.assertTrue(other_exam.exists())
            self.assertEqual(list_exams(exam_root), [other_exam])
            self.assertEqual(list_archived_exams(exam_root), [])

    def test_delete_rejects_exam_folders_outside_managed_locations(self):
        with tempfile.TemporaryDirectory() as directory:
            exam_root = Path(directory) / "exams"
            outside_exam = Path(directory) / "outside-exam"
            outside_exam.mkdir()
            (outside_exam / "settings.txt").write_text(
                "Exam: Outside\n",
                encoding="utf-8",
            )

            with self.assertRaises(ValueError):
                delete_exam(outside_exam, exams_dir=exam_root)

            self.assertTrue(outside_exam.exists())

    def test_archive_container_cannot_be_archived_or_deleted_as_an_exam(self):
        with tempfile.TemporaryDirectory() as directory:
            exam_root = Path(directory) / "exams"
            archive_root = exam_root / "_archived"
            archived_exam = archive_root / "archived-exam"
            archived_exam.mkdir(parents=True)
            (archive_root / "settings.txt").write_text(
                "Not an exam\n",
                encoding="utf-8",
            )
            (archived_exam / "settings.txt").write_text(
                "Exam: Archived\n",
                encoding="utf-8",
            )

            with self.assertRaises(ValueError):
                archive_exam(archive_root, exams_dir=exam_root)
            with self.assertRaises(ValueError):
                delete_exam(archive_root, exams_dir=exam_root)

            self.assertTrue(archived_exam.exists())


if __name__ == "__main__":
    unittest.main()
