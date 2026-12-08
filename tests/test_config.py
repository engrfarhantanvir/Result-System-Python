import tempfile
import unittest

from config import (
    get_component_full_mark,
    is_no_gpa_subject,
    load_mark_distribution,
)
from pathlib import Path

from config import read_config


class ConfigTests(unittest.TestCase):
    def test_pipe_separated_subject_names_can_contain_commas(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "settings.txt"
            path.write_text(
                "School=Test School\n"
                "Class=10\n"
                "Section=A\n"
                "Exam=Annual\n"
                "Number of Students=2\n"
                "Subjects=Bangla|Physical Education, Health Science and Sports|Physics\n"
                "Excel=cq,mcq/practical/written,mcq,practical\n"
                "Totals=100,100,100\n"
                "Optional Subjects=Bangla|Physics\n",
                encoding="utf-8",
            )
            settings = read_config(path)
            self.assertEqual(settings["_Subjects"], [
                "Bangla",
                "Physical Education, Health Science and Sports",
                "Physics",
            ])
            self.assertEqual(settings["_OptionalSubjects"], ["Bangla", "Physics"])
    def test_valid_config_is_parsed(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "settings.txt"
            path.write_text(
                "School=Test School\n"
                "Class=8\n"
                "Section=A\n"
                "Exam=Annual\n"
                "Number of Students=2\n"
                "Subjects=Bangla,English\n"
                "Excel=cq,mcq/first,second\n"
                "Totals=100,100\n",
                encoding="utf-8",
            )
            settings = read_config(path)
            self.assertEqual(settings["_Subjects"], ["Bangla", "English"])
            self.assertEqual(settings["_StudentCount"], 2)

    def test_subject_mark_column_count_must_match(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "settings.txt"
            path.write_text(
                "School=Test School\n"
                "Class=8\n"
                "Section=A\n"
                "Exam=Annual\n"
                "Number of Students=2\n"
                "Subjects=Bangla,English\n"
                "Excel=cq,mcq\n"
                "Totals=100,100\n",
                encoding="utf-8",
            )
            with self.assertRaises(ValueError):
                read_config(path)

    def test_class_10_mark_distribution_is_loaded(self):
        distribution = load_mark_distribution("10")
        self.assertEqual(distribution["Physics"]["total"], 100.0)
        self.assertEqual(distribution["Physics"]["components"]["Written"], 50.0)
        self.assertEqual(distribution["Physics"]["components"]["MCQ"], 25.0)
        self.assertEqual(distribution["Physics"]["components"]["Practical"], 25.0)
        self.assertEqual(distribution["Bangla"]["total"], 200.0)
        self.assertEqual(distribution["Bangla"]["papers"]["1st"]["Written"], 70.0)

    def test_component_full_marks_use_distribution(self):
        self.assertEqual(
            get_component_full_mark("10", "Physics", "written"),
            50.0,
        )
        self.assertEqual(
            get_component_full_mark("10", "Bangla", "1st Paper MCQ"),
            30.0,
        )

    def test_only_continuous_assessment_subjects_are_no_gpa(self):
        self.assertTrue(is_no_gpa_subject(
            "Physical Education, Health Science and Sports"
        ))
        self.assertTrue(is_no_gpa_subject("Career Education"))
        self.assertFalse(is_no_gpa_subject("Arts and Crafts"))


if __name__ == "__main__":
    unittest.main()
