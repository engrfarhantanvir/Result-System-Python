import unittest

from app import (
    combine_paper_columns,
    load_subject_map,
    setup_subject_configuration,
    split_paper_columns,
)


class AppTests(unittest.TestCase):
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
