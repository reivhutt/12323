import unittest
import pandas as pd
from data_processor import assign_grupo_etareo, clean_data, sort_by_fecha_dia, split_by_ups_destino
import config

class TestDataProcessor(unittest.TestCase):

    def test_assign_grupo_etareo(self):
        self.assertEqual(assign_grupo_etareo(10), 'N')
        self.assertEqual(assign_grupo_etareo(15), 'A')
        self.assertEqual(assign_grupo_etareo(25), 'J')
        self.assertEqual(assign_grupo_etareo(45), 'AD')
        self.assertEqual(assign_grupo_etareo(65), 'AM')
        self.assertEqual(assign_grupo_etareo(None), '')
        self.assertEqual(assign_grupo_etareo(''), '')

    def test_sort_by_fecha_dia(self):
        data = pd.DataFrame({
            config.FECHA_REGISTRO_COLUMN: ['2023-01-02', '2023-01-01', '2023-01-03'],
            'other_data': [2, 1, 3]
        })
        sorted_data = sort_by_fecha_dia(data)
        self.assertEqual(list(sorted_data['other_data']), [1, 2, 3])

    def test_clean_data(self):
        raw_data = pd.DataFrame({
            config.REQUIRED_COLUMNS[0]: ['REF001', 'REF002', 'REF001'],
            config.REQUIRED_COLUMNS[1]: ['ATENDIDO', 'ANULADO', 'ATENDIDO'],
            config.REQUIRED_COLUMNS[2]: ['EMERGENCIA', 'CONSULTA EXTERNA', 'EMERGENCIA'],
            config.EDAD_COLUMN: [25, 30, 25],
            config.FECHA_REGISTRO_COLUMN: ['2023-01-01', '2023-01-02', '2023-01-01']
        })
        cleaned_data = clean_data(raw_data)
        self.assertEqual(len(cleaned_data), 1)
        self.assertEqual(cleaned_data.iloc[0][config.NRO_REFERENCIA_COLUMN], 'REF001')

    def test_split_by_ups_destino(self):
        cleaned_data = pd.DataFrame({
            config.UPS_DESTINO_COLUMN: ['EMERGENCIA', 'CONSULTA EXTERNA', 'EMERGENCIA-PEDIATRIA'],
            'data': [1, 2, 3]
        })
        emergencia_data, consulta_data = split_by_ups_destino(cleaned_data)
        self.assertEqual(len(emergencia_data), 2)
        self.assertEqual(len(consulta_data), 1)

if __name__ == '__main__':
    unittest.main()
