import tempfile
import unittest
from unittest.mock import patch
import json

import pandas as pd
from config import (
    GROUP_OPTIONS,
    get_component_full_mark,
    group_options,
    is_no_gpa_subject,
    load_fourth_subject_map,
    load_mark_distribution,
    load_subject_display_map,
    load_subject_map,
    load_subject_workbook_names,
)
from pathlib import Path

import config
from config import read_config, write_config


class ConfigTests(unittest.TestCase):
    def test_individual_component_pass_setting_defaults_off_and_round_trips(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "settings.json"
            values = {
                "School": "Test School",
                "Class": "10",
                "Group": "Science",
                "Section": "A",
                "Exam": "Annual",
                "Number of Students": "1",
                "Subjects": "Physics",
                "Excel": "written,mcq,practical",
                "Totals": "100",
                "4th Subjects": "",
            }

            write_config(path, values)

            settings = read_config(path)
            self.assertFalse(settings["_RequireIndividualComponentPass"])
            self.assertFalse(
                json.loads(path.read_text(encoding="utf-8"))["Rules"][
                    "RequireIndividualComponentPass"
                ]
            )

            values["Individual Component Pass Required"] = True
            write_config(path, values)

            settings = read_config(path)
            self.assertTrue(settings["_RequireIndividualComponentPass"])
            self.assertTrue(
                json.loads(path.read_text(encoding="utf-8"))["Rules"][
                    "RequireIndividualComponentPass"
                ]
            )

    def test_pipe_separated_subject_names_can_contain_commas(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "settings.json"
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
            self.assertEqual(settings["School Address"], "")

    def test_fourth_subject_setting_uses_current_name(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "settings.json"
            path.write_text(
                "School=Test School\n"
                "Class=10\n"
                "Section=A\n"
                "Exam=Annual\n"
                "Number of Students=1\n"
                "Subjects=Biology|Higher Mathematics\n"
                "Excel=written/written\n"
                "Totals=100,100\n"
                "4th Subjects=Biology|Higher Mathematics\n",
                encoding="utf-8",
            )
            settings = read_config(path)
            self.assertEqual(
                settings["_OptionalSubjects"],
                ["Biology", "Higher Mathematics"],
            )
    def test_valid_config_is_parsed(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "settings.json"
            path.write_text(
                "School=Test School\n"
                "Class=8\n"
                "Section=A\n"
                "Exam=Annual\n"
                "Number of Students=2\n"
                "Subjects=Bangla,English\n"
                "Excel=cq,mcq/first,second\n"
                "Totals=100,100\n"
                "School Address=College Para, Kurigram\n",
                encoding="utf-8",
            )
            settings = read_config(path)
            self.assertEqual(settings["_Subjects"], ["Bangla", "English"])
            self.assertEqual(settings["_StudentCount"], 2)
            self.assertEqual(settings["Group"], "")
            self.assertEqual(settings["School Address"], "College Para, Kurigram")

    def test_group_options_are_available_for_classes_9_and_10(self):
        self.assertEqual(group_options("9"), GROUP_OPTIONS)
        self.assertEqual(group_options("10"), GROUP_OPTIONS)
        self.assertEqual(group_options("8"), ())

    def test_config_normalizes_group_and_rejects_group_for_class_8(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "settings.json"
            path.write_text(
                "School=Test School\n"
                "Class=10\n"
                "Section=A\n"
                "Exam=Annual\n"
                "Number of Students=2\n"
                "Subjects=Bangla\n"
                "Excel=written\n"
                "Totals=100\n"
                "Group=science\n",
                encoding="utf-8",
            )
            self.assertEqual(read_config(path)["Group"], "Science")

            data = json.loads(path.read_text(encoding="utf-8"))
            data["Class"]["Name"] = "8"
            path.write_text(json.dumps(data), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "empty for classes 6 to 8"):
                read_config(path)

    def test_subject_mark_column_count_must_match(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "settings.json"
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
        self.assertEqual(
            distribution["Career Education"]["type"],
            "Continuous Assessment",
        )
        self.assertEqual(
            distribution["Career Education"]["components"]["CA"],
            50.0,
        )
        self.assertEqual(distribution["Bangla"]["total"], 200.0)
        self.assertEqual(distribution["Bangla"]["papers"]["1st"]["Written"], 70.0)

    def test_group_subject_map_includes_common_and_selected_group_subjects(self):
        science_subjects = set(load_subject_map("10", "Science").values())
        self.assertIn("Bangla", science_subjects)
        self.assertIn("Physics", science_subjects)
        self.assertIn("Biology", science_subjects)
        self.assertNotIn("Accounting", science_subjects)
        self.assertNotIn("History of Bangladesh and World Civilization", science_subjects)

        class_9_science_subjects = set(
            load_subject_map("9", "Science").values()
        )
        self.assertIn("Bangla", class_9_science_subjects)
        self.assertIn("English", class_9_science_subjects)
        self.assertIn("Mathematics", class_9_science_subjects)
        self.assertIn("Career Education", class_9_science_subjects)
        self.assertIn("Physics", class_9_science_subjects)
        self.assertIn("Biology", class_9_science_subjects)
        self.assertIn("Agriculture Studies", class_9_science_subjects)
        self.assertNotIn("Accounting", class_9_science_subjects)

        commerce_subjects = set(load_subject_map("9", "Commerce").values())
        self.assertIn("Bangla", commerce_subjects)
        self.assertIn("Accounting", commerce_subjects)
        self.assertIn("Agriculture Studies", commerce_subjects)
        self.assertNotIn("Physics", commerce_subjects)

    def test_subject_display_map_uses_exact_mark_distribution_names(self):
        science_subjects = load_subject_display_map("10", "Science")
        self.assertEqual(
            science_subjects["147"],
            "Phy. Edu. Health Sci. & Sports",
        )
        self.assertEqual(science_subjects["150"], "Bangladesh & Global Studies")
        self.assertEqual(science_subjects["154"], "ICT")

    def test_subject_workbook_names_key_exact_names_by_canonical_subject(self):
        workbook_names = load_subject_workbook_names("10", "Science")
        self.assertEqual(
            workbook_names["Physical Education, Health Science and Sports"],
            "Phy. Edu. Health Sci. & Sports",
        )
        self.assertEqual(
            workbook_names["Information and Communication Technology (ICT)"],
            "ICT",
        )

    def test_fourth_subject_map_uses_distribution_flags_and_selected_group(self):
        science_fourth_subjects = set(
            load_fourth_subject_map("10", "Science").values()
        )
        self.assertIn("Biology", science_fourth_subjects)
        self.assertIn("Higher Mathematics", science_fourth_subjects)
        self.assertIn("Agriculture Studies", science_fourth_subjects)
        self.assertNotIn("Physics", science_fourth_subjects)
        self.assertNotIn("Accounting", science_fourth_subjects)

        class_9_fourth_subjects = set(
            load_fourth_subject_map("9", "Commerce").values()
        )
        self.assertEqual(
            class_9_fourth_subjects,
            {"Agriculture Studies", "Home Science", "Arts & Crafts", "Music"},
        )
        self.assertIsNone(load_fourth_subject_map("8", ""))

    def test_component_full_marks_use_distribution(self):
        self.assertEqual(
            get_component_full_mark("10", "Physics", "written"),
            50.0,
        )
        self.assertEqual(
            get_component_full_mark("10", "Bangla", "1st Paper MCQ"),
            30.0,
        )
        self.assertEqual(
            get_component_full_mark("10", "Career Education", "CA"),
            50.0,
        )

    def test_only_continuous_assessment_subjects_are_no_gpa(self):
        self.assertTrue(is_no_gpa_subject("Phy. Edu. Health Sci. & Sports"))
        self.assertTrue(is_no_gpa_subject(
            "Physical Education, Health Science and Sports"
        ))
        self.assertTrue(is_no_gpa_subject("Career Education"))
        self.assertFalse(is_no_gpa_subject("Arts and Crafts"))

    def test_no_gpa_subjects_are_read_from_type_column(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "mark_distribution.xlsx"
            pd.DataFrame({
                "Subject Name": ["Continuous Subject", "Graded Subject"],
                "Subject Code": [1, 2],
                "Total Marks": [50, 100],
                "Written / Theory": [0, 100],
                "MCQ": [0, 0],
                "Practical": [0, 0],
                "CA": [0, 50],
                "Type": ["Continuous Assessment", "Compulsory"],
            }).to_excel(path, sheet_name="9", index=False)
            with patch.object(config, "MARK_DISTRIBUTION_PATH", path):
                self.assertTrue(is_no_gpa_subject("Continuous Subject"))
                self.assertFalse(is_no_gpa_subject("Graded Subject"))


if __name__ == "__main__":
    unittest.main()
