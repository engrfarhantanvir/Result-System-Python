import unittest

from ranking import merit_positions


class RankingTests(unittest.TestCase):
    def test_ranking_uses_gpa_then_total_then_roll(self):
        positions = merit_positions([
            (1, 5.0, 700),
            (2, 5.0, 750),
            (3, 4.5, 680),
        ])
        self.assertEqual(positions, {2: 1, 1: 2, 3: 3})

    def test_roll_is_final_tie_breaker(self):
        positions = merit_positions([
            (8, 4.0, 500),
            (3, 4.0, 500),
        ])
        self.assertEqual(positions, {3: 1, 8: 2})


if __name__ == "__main__":
    unittest.main()
