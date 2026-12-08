import tempfile
import unittest
from pathlib import Path

import pandas as pd

from excel_store import create_workbooks, entry_status


class ExcelStoreTests(unittest.TestCase):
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
                "Optional": ["Bangla", "Bangla"],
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
            self.assertIn("choose an optional subject", messages[1])


if __name__ == "__main__":
    unittest.main()
