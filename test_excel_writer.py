import unittest
from excel_writer import format_date, format_sexo
import pandas as pd

class TestExcelWriter(unittest.TestCase):

    def test_format_date(self):
        self.assertEqual(format_date('2023-01-01'), '01/01/2023')
        self.assertEqual(format_date('01/01/2023'), '01/01/2023')
        self.assertEqual(format_date(pd.to_datetime('2023-01-01')), '01/01/2023')
        self.assertEqual(format_date(None), None)
        self.assertEqual(format_date('invalid-date'), 'invalid-date')

    def test_format_sexo(self):
        self.assertEqual(format_sexo('MASCULINO'), 'M')
        self.assertEqual(format_sexo('FEMENINO'), 'F')
        self.assertEqual(format_sexo('M'), 'M')
        self.assertEqual(format_sexo('F'), 'F')
        self.assertEqual(format_sexo('Hombre'), 'M')
        self.assertEqual(format_sexo('Mujer'), 'F')
        self.assertEqual(format_sexo(None), None)
        self.assertEqual(format_sexo(''), '')

if __name__ == '__main__':
    unittest.main()
