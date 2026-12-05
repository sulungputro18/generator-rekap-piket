import unittest
from datetime import date
from generator_rekap_universal import parse_date, classify

class TestGenerator(unittest.TestCase):
    def test_year_boundary_for_january_report(self):
        self.assertEqual(parse_date('26 Des', 2026, 1), date(2025, 12, 26))

    def test_indonesian_date_with_year(self):
        self.assertEqual(parse_date('Senin, 26 Nov 2026', 2026, 11), date(2026, 11, 26))

    def test_statuses(self):
        self.assertEqual(classify('SAKIT'), 'SAKIT')
        self.assertEqual(classify('CUTI'), 'CUTI')
        self.assertEqual(classify('Cuti Haid'), 'CUTI HAID')
        self.assertEqual(classify('Training'), 'TRAINING')
        self.assertEqual(classify('Kuliah'), 'KULIAH')
        self.assertEqual(classify('Asmiota'), 'ASMIOTA')

if __name__ == '__main__':
    unittest.main()
