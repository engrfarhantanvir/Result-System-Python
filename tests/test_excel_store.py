import tempfile
import unittest
from pathlib import Path

import pandas as pd

from excel_store import (
    create_workbooks,
    entry_status,
    read_workbooks,
    subject_filename,
    update_workbooks,
)


class ExcelStoreTests(unittest.TestCase):
    def test_religion_subjects_share_religion_workbook_name(self):
        for subject in (
            "Religion",
            "Islam and Moral Education",
            "Hindu Religion and Moral Education",
            "Buddhist Religion and Moral Education",
            "Christian Religion and Moral Education",
        ):
            with self.subTest(subject=subject):
                self.assertEqual(subject_filename(subject), "religion.xlsx")

    def test_subject_workbook_name_uses_full_subject_name(self):
        self.assertEqual(
            subject_filename("Physical Education, Health Science and Sports"),
            "physical_education,_health_science_and_sports.xlsx",
        )

    def test_subject_workbook_name_uses_exact_distribution_name_when_given(self):
        self.assertEqual(
            subject_filename(
                "Physical Education, Health Science and Sports",
                "Phy. Edu. Health Sci. & Sports",
            ),
            "Phy. Edu. Health Sci. & Sports.xlsx",
        )

    def test_create_and_status_use_distribution_name_and_read_legacy_name(self):
        subject = "Physical Education, Health Science and Sports"
        workbook_names = {subject: "Phy. Edu. Health Sci. & Sports"}
        with tempfile.TemporaryDirectory() as directory:
            data_dir = Path(directory)
            create_workbooks(
                data_dir=data_dir,
                subjects=[subject],
                mark_columns=["CA"],
                student_count=1,
                workbook_names=workbook_names,
            )

            exact_path = data_dir / "Phy. Edu. Health Sci. & Sports.xlsx"
            self.assertTrue(exact_path.exists())
            self.assertFalse(
                (data_dir / "physical_education,_health_science_and_sports.xlsx").exists()
            )
            status = entry_status(
                data_dir=data_dir,
                subjects=[subject],
                mark_columns=["CA"],
                totals=["50"],
                student_count=1,
                workbook_names=workbook_names,
            )
            self.assertIn("missing mark in row 2", status[0])

        with tempfile.TemporaryDirectory() as directory:
            data_dir = Path(directory)
            create_workbooks(
                data_dir=data_dir,
                subjects=[subject],
                mark_columns=["CA"],
                student_count=1,
            )
            status = entry_status(
                data_dir=data_dir,
                subjects=[subject],
                mark_columns=["CA"],
                totals=["50"],
                student_count=1,
                workbook_names=workbook_names,
            )
            self.assertIn("missing mark in row 2", status[0])

    def test_update_migrates_legacy_subject_filename_and_keeps_marks(self):
        subject = "Physical Education, Health Science and Sports"
        workbook_names = {subject: "Phy. Edu. Health Sci. & Sports"}
        with tempfile.TemporaryDirectory() as directory:
            data_dir = Path(directory)
            legacy_path = data_dir / subject_filename(subject)
            pd.DataFrame({"Roll": [1], "CA": [42]}).to_excel(
                legacy_path,
                index=False,
            )

            update_workbooks(
                data_dir=data_dir,
                subjects=[subject],
                mark_columns=["CA"],
                student_count=1,
                optional_subjects=[],
                workbook_names=workbook_names,
            )

            exact_path = data_dir / "Phy. Edu. Health Sci. & Sports.xlsx"
            self.assertTrue(exact_path.exists())
            self.assertFalse(legacy_path.exists())
            frame = read_workbooks(
                data_dir,
                subjects=[subject],
                workbook_names=workbook_names,
            )[subject]
            self.assertEqual(frame.loc[0, "CA"], 42)

    def test_status_finds_normalized_distribution_filename(self):
        subject = "Physical Education, Health Science and Sports"
        workbook_names = {subject: "Phy. Edu. Health Sci. & Sports"}
        with tempfile.TemporaryDirectory() as directory:
            data_dir = Path(directory)
            pd.DataFrame({"Roll": [1], "CA": [42]}).to_excel(
                data_dir / "phy._edu._health_sci._&_sports.xlsx",
                index=False,
            )

            status = entry_status(
                data_dir=data_dir,
                subjects=[subject],
                mark_columns=["CA"],
                totals=["50"],
                student_count=1,
                workbook_names=workbook_names,
            )

            self.assertTrue(status[0].startswith("All data is present in"))

    def test_create_workbooks_names_religion_input_file_religion(self):
        with tempfile.TemporaryDirectory() as directory:
            data_dir = Path(directory)
            create_workbooks(
                data_dir=data_dir,
                subjects=["Islam and Moral Education"],
                mark_columns=["written,mcq"],
                student_count=1,
            )

            self.assertTrue((data_dir / "religion.xlsx").exists())
            self.assertFalse((data_dir / "islam_and_moral_education.xlsx").exists())
            self.assertEqual(
                list(pd.read_excel(data_dir / "names.xlsx").columns),
                ["Roll", "Name", "4th Subject"],
            )
            self.assertEqual(
                list(pd.read_excel(data_dir / "religion.xlsx").columns),
                ["Roll", "Written", "Mcq"],
            )
            frames = read_workbooks(
                data_dir,
                subjects=["Islam and Moral Education"],
            )
            self.assertEqual(
                list(frames["Islam and Moral Education"].columns),
                ["Roll", "written", "mcq"],
            )

    def test_update_migrates_legacy_religion_workbook_and_preserves_marks(self):
        with tempfile.TemporaryDirectory() as directory:
            data_dir = Path(directory)
            pd.DataFrame({
                "Roll": [1],
                "Name": ["Student One"],
                "Optional": ["Islam and Moral Education"],
            }).to_excel(data_dir / "names.xlsx", index=False)
            legacy_path = data_dir / "islam_and_moral_education.xlsx"
            pd.DataFrame({
                "Roll": [1],
                "written": [62],
                "mcq": [28],
            }).to_excel(legacy_path, index=False)

            archive_path = update_workbooks(
                data_dir=data_dir,
                subjects=["Islam and Moral Education"],
                mark_columns=["written,mcq"],
                student_count=1,
                optional_subjects=["Islam and Moral Education"],
            )

            updated_names = pd.read_excel(data_dir / "names.xlsx")
            self.assertEqual(
                list(updated_names.columns),
                ["Roll", "Name", "4th Subject"],
            )
            self.assertEqual(
                updated_names.loc[0, "4th Subject"],
                "Islam and Moral Education",
            )
            self.assertFalse(legacy_path.exists())
            self.assertTrue((archive_path / legacy_path.name).exists())
            self.assertEqual(
                list(pd.read_excel(data_dir / "religion.xlsx").columns),
                ["Roll", "Written", "Mcq"],
            )
            frames = read_workbooks(
                data_dir,
                subjects=["Islam and Moral Education"],
            )
            marks = frames["Islam and Moral Education"]
            self.assertEqual(marks.loc[0, "written"], 62)
            self.assertEqual(marks.loc[0, "mcq"], 28)

    def test_status_checks_complete_marks_names_optional_and_totals(self):
        with tempfile.TemporaryDirectory() as directory:
            data_dir = Path(directory)
            create_workbooks(
                data_dir=data_dir,
                subjects=["Bangla"],
                mark_columns=["written,mcq"],
                student_count=2,
                optional_subjects=["Bangla"],
            )
            pd.DataFrame({
                "Roll": [1, 2],
                "Name": ["Student One", "Student Two"],
                "4th Subject": ["Bangla", "Bangla"],
            }).to_excel(data_dir / "names.xlsx", index=False)
            pd.DataFrame({
                "Roll": [1, 2],
                "written": [60, 90],
                "mcq": [30, 20],
            }).to_excel(data_dir / "bangla.xlsx", index=False)

            messages = entry_status(
                data_dir=data_dir,
                subjects=["Bangla"],
                mark_columns=["written,mcq"],
                totals=["100"],
                student_count=2,
                optional_subjects=["Bangla"],
            )

            self.assertTrue(messages[0].startswith("Bangla: marks exceed"))
            self.assertEqual(messages[1], "All data is present in Names")

    def test_status_requires_each_student_optional_subject(self):
        with tempfile.TemporaryDirectory() as directory:
            data_dir = Path(directory)
            create_workbooks(
                data_dir=data_dir,
                subjects=["Bangla"],
                mark_columns=["written"],
                student_count=1,
                optional_subjects=["Bangla"],
            )
            pd.DataFrame({
                "Roll": [1],
                "Name": ["Student One"],
                "Optional": [None],
            }).to_excel(data_dir / "names.xlsx", index=False)
            pd.DataFrame({"Roll": [1], "written": [80]}).to_excel(
                data_dir / "bangla.xlsx", index=False
            )

            messages = entry_status(
                data_dir=data_dir,
                subjects=["Bangla"],
                mark_columns=["written"],
                totals=["100"],
                student_count=1,
                optional_subjects=["Bangla"],
            )

            self.assertTrue(messages[1].startswith("Names:"))
            self.assertIn("choose a 4th subject", messages[1])


if __name__ == "__main__":
    unittest.main()
