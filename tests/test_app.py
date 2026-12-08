import unittest

from app import (
    _data_check_item,
    capitalize_mark_column_initials,
    combine_paper_columns,
    _collapse_religion_subjects,
    _subject_picker_label,
    load_subject_map,
    setup_subject_configuration,
    split_paper_columns,
)


class AppTests(unittest.TestCase):
    def test_data_check_item_separates_status_from_details(self):
        self.assertEqual(
            _data_check_item("All data is present in Career Education"),
            ("Career Education", "All required entries are present.", True),
        )
        self.assertEqual(
            _data_check_item("Names: 4th subject is not configured in row 2"),
            ("Names", "4th subject is not configured in row 2", False),
        )

    def test_mark_column_display_capitalizes_initials_without_changing_acronyms(self):
        self.assertEqual(
            capitalize_mark_column_initials("written,mcq,practical"),
            "Written | Mcq | Practical",
        )
        self.assertEqual(
            capitalize_mark_column_initials(
                "1st Paper CQ,1st Paper MCQ,2nd Paper MCQ"
            ),
            "1st Paper CQ | 1st Paper MCQ | 2nd Paper MCQ",
        )
        self.assertEqual(capitalize_mark_column_initials("CA"), "CA")

    def test_class_8_subject_map_loads(self):
        code_to_name, name_to_code = load_subject_map("8")
        self.assertEqual(code_to_name["101"], "Bangla")
        self.assertEqual(name_to_code["Bangla"], "101")

    def test_class_10_subject_map_loads(self):
        code_to_name, _ = load_subject_map("10")
        self.assertEqual(code_to_name["101"], "Bangla")
        self.assertIn("Physics", code_to_name.values())
        self.assertIn(
            "Physical Education, Health Science and Sports",
            code_to_name.values(),
        )
        self.assertIn("Career Education", code_to_name.values())

    def test_religion_options_collapse_to_one_picker_item(self):
        subjects = {
            "101": "Bangla",
            "111": "Islam and Moral Education",
            "112": "Hindu Religion and Moral Education",
            "113": "Buddhist Religion and Moral Education",
            "114": "Christian Religion and Moral Education",
        }

        collapsed = _collapse_religion_subjects(subjects)
        self.assertEqual(collapsed, {
            "101": "Bangla",
            "111": "Islam and Moral Education",
        })
        self.assertEqual(
            _subject_picker_label("111", collapsed["111"], False),
            "☐ Religion",
        )

        selected_hindu = _collapse_religion_subjects(
            subjects,
            "Hindu Religion and Moral Education",
        )
        self.assertEqual(
            selected_hindu["112"],
            "Hindu Religion and Moral Education",
        )
        self.assertEqual(
            _subject_picker_label("112", selected_hindu["112"], True),
            "✓ Religion",
        )
        self.assertEqual(
            _subject_picker_label(
                "127",
                "Biology",
                False,
                is_fourth_subject=True,
            ),
            "☐ 127 Biology (4th Subject)",
        )

    def test_bangla_paper_columns_are_split_and_combined(self):
        first, second = split_paper_columns(
            "Bangla",
            "1st Paper CQ,1st Paper MCQ,2nd Paper CQ,2nd Paper MCQ",
        )
        self.assertEqual(first, "CQ,MCQ")
        self.assertEqual(second, "CQ,MCQ")
        combined = combine_paper_columns("Bangla", first, second)
        self.assertEqual(
            combined,
            "1st Paper CQ,1st Paper MCQ,2nd Paper CQ,2nd Paper MCQ",
        )

    def test_setup_configuration_uses_mark_distribution(self):
        physics_columns, physics_total = setup_subject_configuration(
            "10",
            "Physics",
        )
        self.assertEqual(physics_columns, "written,mcq,practical")
        self.assertEqual(physics_total, 100.0)

        bangla_columns, bangla_total = setup_subject_configuration(
            "10",
            "Bangla",
        )
        self.assertEqual(
            bangla_columns,
            "1st Paper CQ,1st Paper MCQ,2nd Paper CQ,2nd Paper MCQ",
        )
        self.assertEqual(bangla_total, 200.0)

        career_columns, career_total = setup_subject_configuration(
            "10",
            "Career Education",
        )
        self.assertEqual(career_columns, "CA")
        self.assertEqual(career_total, 50.0)

        physical_education_columns, physical_education_total = (
            setup_subject_configuration(
                "10",
                "Physical Education, Health Science and Sports",
            )
        )
        self.assertEqual(physical_education_columns, "CA")
        self.assertEqual(physical_education_total, 50.0)

    def test_selected_subject_configuration_keeps_equal_list_counts(self):
        subjects = ["Bangla", "Physics", "Mathematics"]
        distributions = [
            setup_subject_configuration("10", subject)
            for subject in subjects
        ]
        mark_columns = [columns for columns, _total in distributions]
        totals = [str(int(total)) for _columns, total in distributions]

        self.assertEqual(len(subjects), len(mark_columns))
        self.assertEqual(len(subjects), len(totals))
        self.assertEqual(len(mark_columns), len("/".join(mark_columns).split("/")))

    def test_english_paper_columns_are_split_and_combined(self):
        first, second = split_paper_columns(
            "English",
            "1st Paper Written,2nd Paper Written",
        )
        self.assertEqual(first, "Written")
        self.assertEqual(second, "Written")
        combined = combine_paper_columns("English", first, second)
        self.assertEqual(
            combined,
            "1st Paper Written,2nd Paper Written",
        )


if __name__ == "__main__":
    unittest.main()
