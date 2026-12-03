import unittest

from tinyrepro.ddmin import ddmin


class RowReductionTests(unittest.TestCase):
    def test_ordered_pair_is_preserved(self):
        rows = tuple(range(12))
        self.assertEqual(ddmin(rows, lambda r: 1 in r and 9 in r), (1, 9))

    def test_header_only_can_be_a_witness(self):
        self.assertEqual(ddmin((0,), lambda _: True), ())

    def test_all_rows_required(self):
        self.assertEqual(ddmin((0, 1), lambda r: len(r) == 2), (0, 1))
