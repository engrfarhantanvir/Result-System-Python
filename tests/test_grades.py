import unittest

from grades import (
    calculate_gpa,
    grade_name,
    grade_point,
    optional_subject_mark,
)


class GradesTests(unittest.TestCase):
    def test_grade_point_boundaries(self):
        self.assertEqual(grade_point([80], 100), 5.0)
        self.assertEqual(grade_point([70], 100), 4.0)
        self.assertEqual(grade_point([60], 100), 3.5)
        self.assertEqual(grade_point([50], 100), 3.0)
        self.assertEqual(grade_point([40], 100), 2.0)
        self.assertEqual(grade_point([33], 100), 1.0)
        self.assertEqual(grade_point([32], 100), 0.0)

    def test_grade_names(self):
        self.assertEqual(grade_name(5.0), "A+")
        self.assertEqual(grade_name(4.0), "A")
        self.assertEqual(grade_name(0.0), "F")

    def test_regular_subject_gpa_fails_if_any_subject_fails(self):
        self.assertEqual(calculate_gpa([5.0, 0.0, 4.0]), 0.0)

    def test_optional_subject_uses_bonus_and_excludes_subject_from_divisor(self):
        self.assertEqual(calculate_gpa([5.0, 4.0, 5.0], 2), 5.0)
        self.assertEqual(calculate_gpa([5.0, 4.0, 1.0], 2), 4.5)

    def test_required_subject_failure_makes_gpa_zero(self):
        self.assertEqual(calculate_gpa([5.0, 0.0, 5.0], 2), 0.0)

    def test_optional_mark_above_40_uses_bonus_amount_only(self):
        self.assertEqual(optional_subject_mark(92), 52.0)
        self.assertEqual(optional_subject_mark(40), 0.0)
        self.assertEqual(optional_subject_mark(30), 0.0)


if __name__ == "__main__":
    unittest.main()
